// ==UserScript==
// @name         课件与作业整理助手
// @namespace    https://chaoxing.com/
// @version      1.6.4
// @description  捕获并下载课程平台任务点与“资料”页面的 PPT / Word / PDF 课件；一键导出已出分作业的题干、选项（含图片选项）、正确答案（含图片）、解析为 Word / 网页 / Markdown 复习文档
// @author       Assistant
// @match        *://*.chaoxing.com/*
// @run-at       document-end
// @grant        GM_download
// @grant        GM_xmlhttpRequest
// @connect      chaoxing.com
// @connect      cldisk.com
// @connect      ananas.chaoxing.com
// @connect      *
// ==/UserScript==

/* 本文件由 content.js 自动生成，请勿单独修改；改动请修改 content.js 后重新生成。 */

/**
 * 课件与作业整理助手 - Content Script v1.5.0
 * 核心功能：
 * 1. 课程任务点 PPT、PDF、Word 课件捕捉与强制 HTTPS 安全下载（多候选地址 + 响应体校验）
 * 2. 课程“资料”页面（泛雅 coursedata / stu-datalist）表格行内一键注入原生下载按钮
 * 3. 已出分作业/测验试题、选项（含图片选项）、我的答案、正确答案（含图片）、解析与得分自动捕获
 * 4. 一键导出 Word(.doc，MHTML 单文件，图片内嵌) / 网页(.html 单文件) / Markdown / 纯文本
 * 5. 页面顶部快捷复习横幅 + 屏幕右下角可拖拽全局悬浮控制台 + 结构诊断
 */

(function () {
  'use strict';

  const isTop = window === window.top;
  const processedKeys = new Set();
  const capturedFiles = new Map();
  let capturedHomework = { title: '', questions: [] };

  // 扩展名匹配正则（包含 PPT、DOC 系、PDF、表格、压缩包等）
  const fileExtRegex = /\.(pptx?|docx?|wps|wpt|dotx?|pdf|xlsx?|xls|et|zip|rar|7z|mp4|mp3)($|\?)/i;

  // 运行环境探测：浏览器扩展 / 油猴脚本 / 普通页面
  const HAS_CHROME_EXT = (() => {
    try { return typeof chrome !== 'undefined' && !!(chrome.runtime && chrome.runtime.id); } catch (e) { return false; }
  })();
  const HAS_GM_XHR = (typeof GM_xmlhttpRequest === 'function');

  // ===============================
  // 0. 工具函数
  // ===============================

  function ensureSecureUrl(url) {
    if (!url) return '';
    if (url.startsWith('//')) return 'https:' + url;
    return url.replace(/^http:\/\//i, 'https://');
  }

  function sanitizeFilename(name, defaultExt) {
    if (!name) return '课件' + (defaultExt || '');
    let clean = name.replace(/[\\/:*?"<>|]/g, '_').trim();
    if (defaultExt && !fileExtRegex.test(clean)) {
      clean += defaultExt;
    }
    return clean;
  }

  // 无扩展名的资料：只有真的带 objectId 才认（导航菜单的 dataname 是 ai_workbench/hd/zj 这类内部键）
  function isLikelyMaterialName(name, hasObjectId) {
    const n = String(name || '').trim();
    if (!n) return false;
    if (/^一键安全下载/.test(n)) return false; // 我们自己注入的按钮标题
    if (fileExtRegex.test(n)) return true;
    if (!hasObjectId) return false;
    if (n.length > 80) return false;
    return !/^(资料|文件夹|课程|作业|考试|讨论|公告|更多|收起|任务|章节|错题集|学习记录|课程图谱|课程门户|AI助教)$/.test(n);
  }

  // 新版权课页左侧导航（<li dataname="ai_workbench" pageheader="21" data="124404">）
  // 用的是同一套 dataname 属性，必须排除，否则会把「任务/章节/资料」当成课件去下载
  function isNavLike(el) {
    if (!el || !el.attributes) return false;
    if (el.hasAttribute('pageheader') || el.hasAttribute('shownewmark') || el.hasAttribute('needredirect')) return true;
    if (/^nav_/i.test(el.id || '')) return true;
    if (el.querySelector('a[data-url*="course-ans"], a[href*="getStuAiWorkBench"]')) return true;
    let p = el.parentElement;
    for (let i = 0; i < 3 && p; i++, p = p.parentElement) {
      const mark = ((p.className || '') + ' ' + (p.id || '')).toLowerCase();
      if (/nav|menu|sidebar|tabbar/.test(mark) && !/data|file|resource|list/.test(mark)) return true;
    }
    return false;
  }

  function formatFileSize(bytes) {
    if (!bytes || isNaN(bytes)) return '';
    const num = Number(bytes);
    if (num < 1024) return num + ' B';
    if (num < 1024 * 1024) return (num / 1024).toFixed(1) + ' KB';
    return (num / (1024 * 1024)).toFixed(1) + ' MB';
  }

  function getFileCategory(filename) {
    const m = (filename || '').match(/\.([a-zA-Z0-9]+)($|\?)/);
    const ext = m ? m[1].toUpperCase() : 'FILE';
    if (['PPT', 'PPTX', 'DPS', 'POT'].includes(ext)) return { label: ext, colorClass: 'cx-tag-ppt' };
    if (['DOC', 'DOCX', 'WPS', 'DOT'].includes(ext)) return { label: ext, colorClass: 'cx-tag-doc' };
    if (['PDF'].includes(ext)) return { label: 'PDF', colorClass: 'cx-tag-pdf' };
    if (['XLS', 'XLSX', 'ET', 'CSV'].includes(ext)) return { label: ext, colorClass: 'cx-tag-xls' };
    return { label: ext, colorClass: 'cx-tag-other' };
  }

  function escapeHtml(str) {
    if (!str) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function getCourseParams() {
    const sources = [window.location.search, window.location.href];
    try {
      if (!isTop && window.top.location.search) {
        sources.push(window.top.location.search);
        sources.push(window.top.location.href);
      }
    } catch (e) {}

    let courseId = '';
    let classId = '';
    let cpi = '';
    let enc = '';

    for (const src of sources) {
      if (!src) continue;
      try {
        const url = new URL(src, window.location.href);
        const sp = url.searchParams;
        if (!courseId) courseId = sp.get('courseId') || sp.get('courseid') || '';
        if (!classId) classId = sp.get('clazzid') || sp.get('classId') || sp.get('classid') || '';
        if (!cpi) cpi = sp.get('cpi') || '';
        if (!enc) enc = sp.get('enc') || sp.get('stuenc') || '';
      } catch (e) {}
    }

    if (!courseId) {
      const el = document.querySelector('input#courseId, input#courseid, input[name="courseId"], input[name="courseid"]');
      if (el) courseId = el.value;
    }
    if (!classId) {
      const el = document.querySelector('input#clazzId, input#clazzid, input#classId, input[name="clazzId"]');
      if (el) classId = el.value;
    }
    if (!cpi) {
      const el = document.querySelector('input#cpi, input[name="cpi"]');
      if (el) cpi = el.value;
    }
    if (!enc) {
      const el = document.querySelector('input#enc, input#stuenc, input[name="enc"], input[name="stuenc"]');
      if (el) enc = el.value;
    }

    return { courseId, classId, cpi, enc };
  }

  // 资料下载的域名由页面自己指定（<input id="downloadDomain">）
  function getDownloadDomain() {
    let v = '';
    try {
      const el = document.querySelector('input#downloadDomain, #downloadDomain');
      v = el && (el.value || el.getAttribute('value') || '');
    } catch (e) {}
    v = String(v || '').trim().replace(/\/+$/, '');
    return /^https?:\/\//i.test(v) ? v.replace(/^http:\/\//i, 'https://') : 'https://mooc1.chaoxing.com';
  }

  // ===============================
  // 1. 课件与资料扫描模块
  // ===============================

  function runFullScan() {
    scanTaskIframes();
    scanMaterialsPage();
    scanScriptTags();
    scanHomeworkReview();
  }

  function scanTaskIframes() {
    const iframes = document.querySelectorAll('iframe');
    iframes.forEach((iframe) => {
      const dataStr = iframe.getAttribute('data');
      if (dataStr) {
        try {
          const parsed = JSON.parse(dataStr);
          if (parsed.objectId) {
            handleFoundObjectId(parsed.objectId, parsed.name);
          }
        } catch (e) {}
      }

      const src = iframe.getAttribute('src');
      if (src) {
        try {
          const url = new URL(src, window.location.href);
          const objId = url.searchParams.get('objectId') || url.searchParams.get('objectid');
          if (objId) handleFoundObjectId(objId, null);
        } catch (e) {}
      }
    });

    const attachments = document.querySelectorAll('.ans-attach-ct, [data*="objectId"]');
    attachments.forEach((el) => {
      const dataStr = el.getAttribute('data');
      if (dataStr) {
        try {
          const parsed = JSON.parse(dataStr);
          if (parsed.objectId) handleFoundObjectId(parsed.objectId, parsed.name);
        } catch (e) {}
      }
    });
  }

  function scanMaterialsPage() {
    const datanameElements = document.querySelectorAll('[dataname], [objectid]');
    datanameElements.forEach((el) => {
      if (isNavLike(el)) return;
      if (el.closest('#cx-helper-widget') || el.closest('#cx-homework-banner')) return;

      const dataname = el.getAttribute('dataname');
      const objId = el.getAttribute('objectid');
      const rawId = el.getAttribute('id') || el.getAttribute('order') || el.getAttribute('data-id');
      const type = el.getAttribute('type') || '';

      if (type === 'afolder' || type === 'folder') return;

      const fileName = dataname || (el.innerText ? el.innerText.split('\n')[0] : '');
      if (!isLikelyMaterialName(fileName, !!objId)) return;

      let size = '';
      const sizeMatch = el.innerText.match(/(\d+(?:\.\d+)?\s*(?:MB|KB|GB|B))\b/i);
      if (sizeMatch) size = sizeMatch[1];

      registerMaterialItem({
        element: el,
        fileName: fileName,
        objectId: objId || '',
        dataId: cleanDataId(rawId),
        fileSize: size
      });
    });

    const rows = document.querySelectorAll('tr, li, .file-item, .data-item, .list-item');
    rows.forEach((row) => {
      if (row.closest('#cx-helper-widget') || row.closest('#cx-tm-widget') || row.closest('#cx-homework-banner')) return;
      if (row.closest('[chaoxing-injected]') || row.querySelector('[chaoxing-injected], .cx-injected-btn')) return;
      if (isNavLike(row)) return;

      let fileName = row.getAttribute('dataname') || '';
      if (!fileName) {
        const titleEl = row.querySelector('[title]');
        if (titleEl && fileExtRegex.test(titleEl.getAttribute('title') || '')) {
          fileName = titleEl.getAttribute('title').trim();
        }
      }
      if (!fileName) {
        const links = row.querySelectorAll('a, span');
        for (const l of links) {
          const txt = (l.innerText || '').trim();
          if (fileExtRegex.test(txt)) {
            fileName = txt;
            break;
          }
        }
      }

      if (!fileName) {
        const firstLine = (row.innerText || '').split('\n')[0].trim();
        if (firstLine && firstLine.length <= 80) fileName = firstLine;
      }

      let objectId = row.getAttribute('objectid') || '';
      let dataId = cleanDataId(row.getAttribute('id') || row.getAttribute('order') || row.getAttribute('data-id'));

      // 无扩展名的资料：只有看起来确实像文件行（有大小、下载链接、objectid）才捕获
      const looksLikeFileRow = /(\d+(?:\.\d+)?\s*(?:MB|KB|GB|B))\b/i.test(row.innerText || '') ||
        !!row.querySelector('a[href*="download"], [objectid]');
      const rowHasId = !!(objectId || (dataId && looksLikeFileRow) || row.querySelector('a[href*="download"], [objectid]'));
      if (!isLikelyMaterialName(fileName, rowHasId)) return;
      if (!fileName) return;

      if (!objectId || !dataId) {
        const allAnchors = row.querySelectorAll('a, button, span');
        for (const a of allAnchors) {
          const onclick = a.getAttribute('onclick') || '';
          const href = a.getAttribute('href') || '';
          const combo = onclick + ' ' + href;
          if (!objectId) {
            const mObj = combo.match(/['"]?([a-f0-9]{32})['"]?/i);
            if (mObj) objectId = mObj[1];
          }
          if (!dataId) {
            const mId = combo.match(/(?:downloadData|downloadFile|dataId|id)[(=, ]+(\d+)/i);
            if (mId) dataId = mId[1];
          }
        }
      }

      // 抓取行内真实下载链接（站内自带的下载/预览地址往往带完整签名参数）
      let nativeUrl = '';
      row.querySelectorAll('a[href]').forEach((a) => {
        const href = a.getAttribute('href') || '';
        if (!href || /^(javascript:|#)/i.test(href)) return;
        if (/download|downLoad|file|resource|pan-yz/i.test(href)) {
          nativeUrl = absoluteUrl(href);
        }
      });

      let size = '';
      const sizeMatch = row.innerText.match(/(\d+(?:\.\d+)?\s*(?:MB|KB|GB|B))\b/i);
      if (sizeMatch) size = sizeMatch[1];

      registerMaterialItem({
        element: row,
        fileName: fileName,
        objectId: objectId,
        dataId: dataId,
        fileSize: size,
        nativeUrl: nativeUrl
      });
    });
  }

  function cleanDataId(str) {
    if (!str) return '';
    const m = String(str).match(/\d+/);
    return m ? m[0] : '';
  }

  function registerMaterialItem(item) {
    const { element, fileName, objectId, dataId, fileSize, nativeUrl } = item;
    const key = (objectId || dataId || fileName).toLowerCase();
    if (processedKeys.has('mat_' + key)) return;

    const { courseId, classId, cpi, enc } = getCourseParams();
    const domain = getDownloadDomain();
    const candidateUrls = [];
    const push = (u) => {
      const s = ensureSecureUrl(u);
      if (s && candidateUrls.indexOf(s) < 0) candidateUrls.push(s);
    };

    // 站内原生下载/预览地址优先（通常自带完整签名，成功率最高）
    if (nativeUrl) push(nativeUrl);

    // 资料下载：页面上的参数尽量都带上（缺参数时服务端会直接回“无效的参数”）
    if (dataId) {
      const full = ['id=' + dataId];
      if (courseId) full.push('courseId=' + courseId);
      if (classId) full.push('clazzid=' + classId);
      if (cpi) full.push('cpi=' + cpi);
      if (enc) full.push('enc=' + encodeURIComponent(enc));
      push(domain + '/coursedata/downloadData?' + full.join('&'));
      if (courseId) push(domain + '/coursedata/downloadData?id=' + dataId + '&courseId=' + courseId);
      push(domain + '/coursedata/downloadData?dataId=' + dataId + (courseId ? '&courseId=' + courseId : ''));
    }
    if (objectId) {
      // 真正带签名的直链由 ananas/status 解析，点击下载时再换取
      push('https://d0.cldisk.com/download/' + objectId);
      push('https://cs-ans.chaoxing.com/download/' + objectId);
    }

    if (!candidateUrls.length) return;
    processedKeys.add('mat_' + key);

    const category = getFileCategory(fileName);
    const fileObj = {
      id: key,
      name: fileName,
      type: category.label,
      colorClass: category.colorClass,
      fileSize: fileSize || '',
      objectId: objectId || '',
      dataId: dataId || '',
      bestUrl: candidateUrls[0],
      candidateUrls: candidateUrls,
      source: 'course_materials'
    };

    registerCapturedFile(fileObj);
    fileRowEls.set(fileObj.id, element);
    if (!debugFirstMaterialHtml && element && element.outerHTML) {
      debugFirstMaterialHtml = String(element.outerHTML).slice(0, 20000);
    }
    injectDownloadButtonToElement(element, fileObj);
  }

  function injectDownloadButtonToElement(el, fileObj) {
    if (!el || el.querySelector('[chaoxing-injected]')) return;

    let targetContainer = el.querySelector('ul.operate, .operate, .opt, .actions, .action, .btn-group');
    if (!targetContainer && (el.tagName === 'TR' || el.classList.contains('data-item') || el.classList.contains('file-item'))) {
      const tds = el.querySelectorAll('td');
      if (tds.length > 0) targetContainer = tds[tds.length - 1];
    }

    const btnWrapper = document.createElement(targetContainer && targetContainer.tagName === 'UL' ? 'li' : 'span');
    btnWrapper.setAttribute('chaoxing-injected', 'true');
    btnWrapper.style.cssText = 'display: inline-block; margin-left: 6px; vertical-align: middle;';

    const btn = document.createElement('a');
    btn.href = 'javascript:void(0);';
    btn.className = 'cx-injected-btn';
    btn.title = `一键安全下载：${fileObj.name}`;
    btn.innerHTML = `<span style="display:inline-flex; align-items:center; gap:3px; background:#ea580c; color:#fff; padding:2px 7px; border-radius:3px; font-size:12px; font-weight:500; text-decoration:none; cursor:pointer;">⬇ 下载</span>`;

    btn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      triggerDownload(fileObj);
    });

    btnWrapper.appendChild(btn);
    if (targetContainer) {
      targetContainer.appendChild(btnWrapper);
    } else {
      el.appendChild(btnWrapper);
    }
  }

  function scanScriptTags() {
    const scripts = document.querySelectorAll('script:not([cx-scanned])');
    scripts.forEach((s) => {
      s.setAttribute('cx-scanned', 'true');
      const text = s.textContent || '';
      if (!text.includes('objectId') && !text.includes('download')) return;

      const objRegex = /"objectId"\s*:\s*"([a-f0-9]{32})"/gi;
      let match;
      while ((match = objRegex.exec(text)) !== null) {
        handleFoundObjectId(match[1], null);
      }
    });
  }

  function handleFoundObjectId(objectId, hintName) {
    if (!objectId || processedKeys.has('obj_' + objectId)) return;
    processedKeys.add('obj_' + objectId);

    queryFileStatus(objectId, hintName);
  }

  function queryFileStatus(objectId, hintName) {
    const statusUrl = `https://mooc1.chaoxing.com/ananas/status/${objectId}?_dc=${Date.now()}`;
    fetch(statusUrl, { credentials: 'include' })
      .then((res) => {
        if (!res.ok) throw new Error('status not ok');
        return res.json();
      })
      .then((data) => {
        let name = data.filename || hintName || (objectId + '.ppt');
        const bestUrl = data.download || data.pdf || data.preview || `https://d0.cldisk.com/download/${objectId}`;
        const category = getFileCategory(name);

        registerCapturedFile({
          id: objectId,
          name: name,
          type: category.label,
          colorClass: category.colorClass,
          fileSize: formatFileSize(data.filesize || data.length),
          objectId: objectId,
          bestUrl: ensureSecureUrl(bestUrl),
          source: 'task_point'
        });
      })
      .catch(() => {
        const fallbackUrl = ensureSecureUrl(`https://d0.cldisk.com/download/${objectId}`);
        const category = getFileCategory(hintName || '.ppt');
        registerCapturedFile({
          id: objectId,
          name: hintName || (objectId + '.ppt'),
          type: category.label,
          colorClass: category.colorClass,
          fileSize: '',
          objectId: objectId,
          bestUrl: fallbackUrl,
          source: 'fallback'
        });
      });
  }

  function registerCapturedFile(file) {
    if (!file || !file.bestUrl) return;
    const secureUrl = ensureSecureUrl(file.bestUrl);
    file.bestUrl = secureUrl;

    capturedFiles.set(file.id || secureUrl, file);

    if (!isTop) {
      window.top.postMessage({ type: 'CX_PPT_CAPTURED', file: file }, '*');
    }

    updateWidgetBadge();
    updateWidgetList();
    syncToStorage();
  }

  function syncToStorage() {
    try {
      if (chrome.storage && chrome.storage.local) {
        chrome.storage.local.set({
          cx_captured_files: Array.from(capturedFiles.values()),
          cx_captured_homework: capturedHomework,
          cx_last_update: Date.now()
        });
      }
    } catch (e) {}
  }

  // ===============================
  // 2. 作业与测验试题捕获（v1.5.0 重写）
  //    修复 1：选择题选项抓不到（原选择器与真实页面 DOM 不符）
  //    修复 2：正确答案 / 我的答案 / 解析里的图片丢失（改为 Range 精确切片，保留 HTML）
  // ===============================

  const ANSWER_ZONE_SEL = '.mark_answer,.Py_answer,.mark_fill,.answerBg,.answerCon,.mark_analysis,.Py_analysis,.analysis,.ai-explain,[class*="AI讲解"]';
  const ANALYSIS_ZONE_SEL = '.mark_analysis,.Py_analysis,.analysis,.ai-explain,[class*="AI讲解"]';

  const OPTION_CONTAINER_SELS = [
    'ul.Zy_ulTk', 'ul.Zy_ulTop', 'ul.Zy_ulTop2', 'ul.Zy_ul',
    '.Zy_ulTk', '.Zy_ulTop', '.stem_answer', '.answer_p', '.optionList', '.option-list',
    '.choiceList', '.choice-list', '.options', 'ul[class*="option"]', 'ul[class*="choice"]',
    'ul[class*="Zy_ul"]', 'ol[class*="option"]'
  ];

  function normalizeText(s) {
    return String(s || '')
      .replace(/\u00a0/g, ' ')
      .replace(/\r/g, '')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  function oneLine(s) {
    return String(s || '').replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim();
  }

  function stripTags(html) {
    if (!html) return '';
    if (!/[<&]/.test(html)) return html;
    const d = document.createElement('div');
    d.innerHTML = html;
    d.querySelectorAll('br').forEach((br) => br.replaceWith('\n'));
    return normalizeText(d.textContent || '');
  }

  function absoluteUrl(u) {
    if (!u) return '';
    let s = String(u).trim();
    if (!s) return '';
    if (/^data:/i.test(s)) return s;
    if (s.startsWith('//')) return 'https:' + s;
    if (/^https?:\/\//i.test(s)) return s.replace(/^http:\/\//i, 'https://');
    try { return new URL(s, window.location.href).href; } catch (e) { return s; }
  }

  // 统一整理克隆出来的节点：图片绝对地址、去掉交互元素与危险属性
  function prepNode(root) {
    if (!root) return;
    root.querySelectorAll('img').forEach((img) => {
      const raw = img.getAttribute('src') || img.getAttribute('data-src') ||
        img.getAttribute('data-original') || img.getAttribute('data-url') || '';
      const src = absoluteUrl(raw);
      if (!src) { img.remove(); return; }
      img.setAttribute('data-cx-src', src);
      img.setAttribute('src', src);
      img.removeAttribute('style');
      img.removeAttribute('width');
      img.removeAttribute('height');
      img.removeAttribute('class');
    });
    root.querySelectorAll('script,style,iframe,video,audio,button,input,textarea,select,canvas,object,embed').forEach((x) => x.remove());
    root.querySelectorAll('*').forEach((el) => {
      el.removeAttribute('class');
      el.removeAttribute('id');
      Array.from(el.attributes || []).forEach((attr) => {
        if (/^on/i.test(attr.name)) el.removeAttribute(attr.name);
      });
      const st = el.getAttribute('style');
      if (st && /position|float|display\s*:\s*none|z-index/i.test(st)) el.removeAttribute('style');
    });
  }

  function cloneClean(el, stripSel) {
    if (!el) return { text: '', html: '' };
    const clone = el.cloneNode(true);
    if (stripSel) {
      try {
        clone.querySelectorAll(stripSel).forEach((x) => x.remove());
      } catch (e) {}
    }
    prepNode(clone);
    return {
      text: normalizeText(clone.textContent || ''),
      html: String(clone.innerHTML || '').trim()
    };
  }

  // 去掉克隆结果开头的题号 / 题型标记文本（最多处理前 3 个非空文本节点）
  function stripLeadingText(root, patterns) {
    let walker;
    try { walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null); } catch (e) { return; }
    let node;
    let guard = 6;
    while ((node = walker.nextNode()) && guard-- > 0) {
      let v = node.nodeValue || '';
      if (!v.trim()) continue;
      let changed = false;
      for (const p of patterns) {
        const nv = v.replace(p, '');
        if (nv !== v) { v = nv; changed = true; }
      }
      node.nodeValue = v;
      if (!changed) break;
    }
  }

  // 用 Range 精确切出「标签之后、下一个标签之前」的内容，图片与 HTML 全保留
  function extractLabeledRange(scope, startRe, stopRes) {
    if (!scope) return null;
    const doc = scope.ownerDocument || document;
    let walker;
    try { walker = doc.createTreeWalker(scope, NodeFilter.SHOW_TEXT, null); } catch (e) { return null; }

    let startNode = null;
    let startOffset = 0;
    let endNode = null;
    let endOffset = 0;
    let node;

    while ((node = walker.nextNode())) {
      const val = node.nodeValue || '';
      if (!val.trim()) continue;

      if (!startNode) {
        const m = val.match(startRe);
        if (!m) continue;
        startNode = node;
        startOffset = (m.index || 0) + m[0].length;
        const rest = val.slice(startOffset);
        for (const re of stopRes) {
          const sm = rest.match(re);
          if (sm && sm.index !== undefined) {
            endNode = node;
            endOffset = startOffset + sm.index;
            break;
          }
        }
        if (endNode) break;
      } else {
        for (const re of stopRes) {
          const sm = val.match(re);
          if (sm && sm.index !== undefined) {
            endNode = node;
            endOffset = sm.index;
            break;
          }
        }
        if (endNode) break;
      }
    }

    if (!startNode) return null;

    let range;
    try {
      range = doc.createRange();
      range.setStart(startNode, startOffset);
      if (endNode) range.setEnd(endNode, endOffset);
      else range.setEnd(scope, scope.childNodes.length);
    } catch (e) { return null; }

    let frag;
    try { frag = range.cloneContents(); } catch (e) { return null; }

    const holder = doc.createElement('div');
    holder.appendChild(frag);
    prepNode(holder);
    return {
      html: String(holder.innerHTML || '').trim(),
      text: blockAwareText(holder)
    };
  }

  // 按块取文本：块级元素之间补换行，答案里的多个空、多段内容不会粘在一起
  function blockAwareText(root) {
    const clone = root.cloneNode(true);
    const doc = root.ownerDocument || document;
    clone.querySelectorAll('br').forEach((br) => br.replaceWith(doc.createTextNode('\n')));
    clone.querySelectorAll('div,p,li,tr,h1,h2,h3,h4,h5,h6,table,blockquote').forEach((el) => el.appendChild(doc.createTextNode('\n')));
    clone.querySelectorAll('td,th').forEach((el) => el.appendChild(doc.createTextNode(' ')));
    return normalizeText(clone.textContent || '');
  }

  function cleanAnswerText(text) {
    return formatAnswerText(
      String(text || '')
        .replace(/\d+(?:\.\d+)?\s*分/g, '')
        .replace(/[✓✔✗✕]/g, '')
        .trim()
    );
  }

  function formatAnswerText(text) {
    if (!text) return '';
    const lines = String(text).split('\n').map((l) => l.trim()).filter((l) => l.length > 0);
    const result = [];
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (/^[\(（]\d+[\)）]$/.test(line) && i + 1 < lines.length && !/^[\(（]\d+[\)）]$/.test(lines[i + 1])) {
        result.push(line + ' ' + lines[i + 1]);
        i++;
      } else {
        result.push(line);
      }
    }
    return result.join('  ');
  }

  function dedupeOptions(list) {
    const seen = new Set();
    const out = [];
    list.forEach((o) => {
      const key = (o.label || '') + '|' + oneLine(o.text).slice(0, 80);
      if (seen.has(key)) return;
      seen.add(key);
      out.push(o);
    });
    return out;
  }

  function optionItemsFromContainer(container) {
    let items = [];
    if (/^(UL|OL)$/i.test(container.tagName)) {
      items = Array.from(container.children).filter((c) => /^LI$/i.test(c.tagName));
    }
    if (!items.length) {
      items = Array.from(container.children).filter((c) => /^(LI|DIV|P|LABEL|A)$/i.test(c.tagName));
    }
    if (!items.length) {
      items = Array.from(container.querySelectorAll(':scope > li, :scope > .answer_p, :scope > .num_option'));
    }
    // 剔除包裹其它候选项的父节点，避免整块被当成一个选项
    items = items.filter((it) => !items.some((o) => o !== it && o.contains(it)));
    return items;
  }

  // ---------- 导出排版整理：把页面片段变成“只有行内内容”的结构 ----------
  // Word/WPS 处理 <li> 里套 <p>、<span>/标题里套 <p> 这类嵌套很差，会出现项目符号、
  // 标号与内容分行、整段变成大标题。导出前统一拆平：块与块之间只留一个 <br>。

  const BLOCK_SEL = 'div,p,ul,ol,li,h1,h2,h3,h4,h5,h6,section,article,blockquote,pre,header,footer';
  const INLINE_WRAPPER_RE = /^(SPAN|A|LABEL|FONT|B|I|U|EM|STRONG|SMALL|BIG|SUB|SUP|S|STRIKE)$/;
  const BUTTON_WORD_RE = /^(AI讲解|AI解析|AI作答|AI批阅|AI总结|收起|展开)$/;

  function unwrapEl(el) {
    const frag = el.ownerDocument.createDocumentFragment();
    while (el.firstChild) frag.appendChild(el.firstChild);
    el.replaceWith(frag);
  }

  // 相邻的可见节点（跳过纯空白文本）
  function nearbyNode(node, dir) {
    let s = node[dir];
    while (s && s.nodeType === 3 && !(s.nodeValue || '').trim()) s = s[dir];
    return s;
  }

  // 行内容器里包着块级元素（<span><p>…</p></span>）：拆掉外层，避免非法嵌套
  function unwrapInlineWrappers(root) {
    Array.from(root.querySelectorAll('*')).forEach((el) => {
      if (el.parentNode && INLINE_WRAPPER_RE.test(el.tagName) && el.querySelector(BLOCK_SEL + ',table,hr')) unwrapEl(el);
    });
  }

  // 块级元素全部拍平成行内，块后补一个 <br>（表格、图片保留）
  function flattenToInline(root) {
    Array.from(root.querySelectorAll(BLOCK_SEL)).forEach((el) => {
      if (!el.parentNode) return;
      if (!(el.textContent || '').trim() && !el.querySelector('img,table,hr')) {
        el.remove();
        return;
      }
      const doc = el.ownerDocument;
      const frag = doc.createDocumentFragment();
      while (el.firstChild) frag.appendChild(el.firstChild);
      frag.appendChild(doc.createElement('br'));
      el.replaceWith(frag);
    });
  }

  // 源码缩进留下的制表符和换行在 Word 里会变成行首多余空格：
  // 行内最多留一个空格，换行符两侧和首尾不留空白
  function tidyWhitespace(root) {
    const nodes = [];
    try {
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
      let n;
      while ((n = walker.nextNode())) nodes.push(n);
    } catch (e) { return; }

    // 第一遍：纯空白节点 —— 两侧都有内容时留一个空格，否则删掉
    nodes.forEach((t) => {
      if (!t.parentNode || (t.nodeValue || '').trim()) return;
      const ps = t.previousSibling;
      const ns = t.nextSibling;
      if (ps && ps.nodeType === 3 && /\s$/.test(ps.nodeValue || '')) { t.remove(); return; }
      if (ns && ns.nodeType === 3 && /^\s/.test(ns.nodeValue || '')) { t.remove(); return; }
      const hasPrev = !!(ps && ps.nodeName !== 'BR');
      const hasNext = !!(ns && ns.nodeName !== 'BR');
      if (hasPrev && hasNext) t.nodeValue = ' ';
      else t.remove();
    });

    // 第二遍：有内容的文本节点 —— 首尾空白按需保留一个空格
    nodes.forEach((t) => {
      if (!t.parentNode) return;
      const v = t.nodeValue || '';
      if (!v.trim()) return;
      const ps = t.previousSibling;
      const ns = t.nextSibling;
      const lead = v.match(/^\s*/)[0];
      const tail = v.match(/\s*$/)[0];
      const core = v.slice(lead.length, v.length - tail.length).replace(/\s+/g, ' ');
      const blankBefore = !!(ps && ps.nodeType === 3 && !(ps.nodeValue || '').trim());
      const keepLead = !!(lead && ps && ps.nodeName !== 'BR' && !blankBefore);
      const keepTail = !!(tail && ns && ns.nodeName !== 'BR');
      t.nodeValue = (keepLead ? ' ' : '') + core + (keepTail ? ' ' : '');
    });

    // 兜底：相邻两个文本节点交界处最多一个空格
    nodes.forEach((t) => {
      const ps = t.previousSibling;
      if (ps && ps.nodeType === 3 && /\s$/.test(ps.nodeValue || '') && /^\s/.test(t.nodeValue || '')) {
        t.nodeValue = t.nodeValue.replace(/^\s+/, '');
      }
    });
  }

  // 首尾的、连续的 <br> 去掉
  function collapseBreaks(root) {
    Array.from(root.querySelectorAll('br')).forEach((br) => {
      if (!br.parentNode) return;
      const p = nearbyNode(br, 'previousSibling');
      const x = nearbyNode(br, 'nextSibling');
      if (!p || !x || p.nodeName === 'BR' || x.nodeName === 'BR') br.remove();
    });
  }

  // 把一段页面 HTML 整理成干净的行内内容（题干、选项、答案、兜底区块通用）
  function simplifyFragmentHtml(html, mergeLabels) {
    const holder = document.createElement('div');
    holder.innerHTML = html;

    holder.querySelectorAll('script,style,iframe,noscript,svg,button,input,textarea,select,canvas,object,embed').forEach((x) => x.remove());
    holder.querySelectorAll('a').forEach(unwrapEl);
    // 只剩“AI讲解 / 收起”这类按钮文字的节点
    Array.from(holder.querySelectorAll('*')).forEach((el) => {
      if (el.children.length || el.querySelector('img')) return;
      if (BUTTON_WORD_RE.test((el.textContent || '').trim())) el.remove();
    });

    unwrapInlineWrappers(holder);
    flattenToInline(holder);
    unwrapInlineWrappers(holder);
    tidyWhitespace(holder);

    if (mergeLabels) {
      // “A.” 单独占一行时接到下一行：A.<br>内容 → A. 内容
      Array.from(holder.querySelectorAll('br')).forEach((br) => {
        if (!br.parentNode) return;
        const p = nearbyNode(br, 'previousSibling');
        const t = p ? (p.nodeType === 3 ? p.nodeValue : (p.children.length ? '' : p.textContent)) : '';
        if (t && /^[A-Ha-h][、.．\)）:：]?$/.test(t.trim())) br.replaceWith(holder.ownerDocument.createTextNode(' '));
      });
    }

    collapseBreaks(holder);

    // 空壳去掉
    Array.from(holder.querySelectorAll('*')).forEach((el) => {
      if (!el.parentNode || /^(BR|IMG|HR|TD|TH|TR)$/.test(el.tagName)) return;
      if (!el.children.length && !(el.textContent || '').trim()) el.remove();
    });

    return String(holder.innerHTML || '').trim();
  }

  // 去掉节点开头已有的选项标号（"A. " / "A、"），只留选项内容
  function stripLeadingLabel(root) {
    try {
      for (let pass = 0; pass < 2; pass++) {
        const before = root.textContent || '';
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
        let node;
        while ((node = walker.nextNode())) {
          const v = node.nodeValue || '';
          if (!v.trim()) continue;
          const nv = pass === 0 ? v.replace(/^\s*[A-Ha-h]\s*/, '') : v.replace(/^[、,，.．\)）:：\s]+/, '');
          if (nv !== v) node.nodeValue = nv;
          break;
        }
        // 第一遍没去掉字母（标号不在开头）就停，避免误删内容开头的标点
        if ((root.textContent || '') === before) break;
      }
    } catch (e) {}
    return String(root.innerHTML || '').trim();
  }

  // 选项里的 div/p 是块级元素，原页面靠 float/inline 排版；
  // 导出时统一拍平成行内，避免“标号一行、内容另一行”的错位
  function flattenInline(root) {
    root.querySelectorAll('div,p,li,h1,h2,h3,h4,h5,h6').forEach((el) => {
      const doc = el.ownerDocument;
      const span = doc.createElement('span');
      while (el.firstChild) span.appendChild(el.firstChild);
      const style = el.getAttribute('style');
      if (style) span.setAttribute('style', style);
      el.replaceWith(span);
    });
  }

  function buildOptionItem(el) {
    const clone = el.cloneNode(true);
    clone.querySelectorAll('input,textarea,select,button,.ai-explain').forEach((x) => x.remove());

    // 页面常把选项标号做成独立标签（<span class="num_option">D</span>Sigmoid 核），
    // 补上顿号，避免出现“DSigmoid 核”这种粘连
    clone.querySelectorAll('.num_option, .option-num, .option_no, .num_option_span, .letter').forEach((labelEl) => {
      const t = (labelEl.textContent || '').trim();
      if (!/^[A-Ha-h]$/.test(t)) return;
      const span = clone.ownerDocument.createElement('span');
      span.textContent = t.toUpperCase() + '、';
      labelEl.replaceWith(span);
    });

    flattenInline(clone);
    prepNode(clone);
    const text = normalizeText(clone.textContent || '');
    if (!text && !/<img/i.test(clone.innerHTML || '')) return null;

    const m = text.match(/^\s*([A-Ha-h])(?=$|[\s、,，.．\)）:：]|[\u4e00-\u9fa5])/);
    let label = '';
    let rest = text;
    if (m) {
      label = m[1].toUpperCase();
      rest = text.slice(m[0].length).replace(/^[、,，.．\)）:：\s]+/, '').trim();
    }
    const displayText = label ? label + '、' + rest : text;
    // html 里去掉开头的标号：导出时统一输出 "A. "，避免标号重复
    return {
      label: label,
      text: displayText,
      body: rest,
      html: label ? stripLeadingLabel(clone) : String(clone.innerHTML || '').trim()
    };
  }

  function looksLikeOptions(list) {
    if (!list || list.length < 2) return false;
    const labels = new Set(list.map((o) => o.label).filter(Boolean));
    if (labels.size >= 2) return true;
    if (list.length > 8) return false;
    return !list.some((o) => /正确答案|我的答案/.test(o.text || ''));
  }

  // 从文本行兜底识别选项（应对完全没有标准类名的页面）
  function optionsFromTextLines(scope) {
    if (!scope) return [];
    const raw = (scope.innerText || scope.textContent || '').replace(/\u00a0/g, ' ');
    const lines = raw.split('\n').map((l) => l.trim()).filter((l) => l.length > 0);
    const out = [];
    let started = false;
    for (const line of lines) {
      // 兼容 “A、xxx” “A.xxx” “A:xxx” 以及只有空格的 “A xxx”
      const m = line.match(/^([A-Ha-h])\s*[、,，.．\)）:：]\s*(.+)$/) || line.match(/^([A-Ha-h])\s+(\S.{0,300})$/);
      if (!m) {
        if (started) {
          // 选项内容可能折行，接到上一个选项后面
          if (out.length && line.length <= 200 && !/正确答案|我的答案|解析|得分/.test(line)) {
            out[out.length - 1].text += ' ' + line;
            out[out.length - 1].body = (out[out.length - 1].body || '') + ' ' + line;
          }
        }
        continue;
      }
      started = true;
      out.push({ label: m[1].toUpperCase(), text: line, html: '', body: m[2] });
    }
    return dedupeOptions(out);
  }

  // 兜底策略二：不依赖任何类名，直接找「以 A/B/C/D 开头的叶子节点」。
  // 应对选项被渲染成表格单元格、行内 span、普通 div 等没有标准容器的页面。
  function optionsFromStructuredScan(scope) {
    if (!scope) return [];
    let nodes = [];
    try {
      nodes = Array.from(scope.querySelectorAll('li,div,p,td,label,span,a'));
    } catch (e) { return []; }

    const found = new Map();
    nodes.forEach((el) => {
      if (el.closest(ANALYSIS_ZONE_SEL)) return;
      if (el.closest('#cx-helper-widget,#cx-homework-banner,#cx-toast')) return;
      if (el.querySelector('li,div,p,td')) return; // 只要叶子节点
      const text = oneLine(el.textContent || '');
      if (!text || text.length > 400) return;
      if (!/^[A-H]\s*[、,，.．\)）:：]\s*\S/.test(text) && !/^[A-H]\s+\S/.test(text)) return;
      const letter = text.charAt(0).toUpperCase();
      if (!found.has(letter)) found.set(letter, el);
    });

    if (found.size < 2) return [];
    const order = 'ABCDEFGH'.split('').filter((l) => found.has(l));
    if (order.length < 2) return [];

    const opts = order.map((letter) => {
      let el = found.get(letter);
      const elText = oneLine(el.textContent || '');
      // 图片可能和标号是兄弟节点，向上找一个同样以该字母开头、且更像是整行的容器
      // （必须文本长度接近，否则像 <tr> 这种会把相邻选项一起吞进来）
      const row = el.closest('li,.answer_p,.option,.option-item');
      if (row && row !== el && !row.closest(ANALYSIS_ZONE_SEL)) {
        const rowText = oneLine(row.textContent || '');
        if (rowText.length < 500 && rowText.toUpperCase().charAt(0) === letter && rowText.length <= elText.length + 4) {
          el = row;
        }
      }
      return buildOptionItem(el);
    }).filter(Boolean);

    return looksLikeOptions(dedupeOptions(opts)) ? dedupeOptions(opts) : [];
  }

  // 类名对不上时的通用策略：直接按 <li> 找。
  // 应对“标号是裸文本、内容另起一块”的写法：<li>A. <p>选项内容</p></li>
  function optionsFromLiItems(scope) {
    if (!scope) return [];
    let lis = [];
    try { lis = Array.from(scope.querySelectorAll('li')); } catch (e) { return []; }

    // 同一父级下的候选 <li> 分组，取数量最多的一组
    const groups = new Map();
    lis.forEach((li) => {
      if (li.closest(ANSWER_ZONE_SEL)) return;
      if (li.closest('#cx-helper-widget,#cx-homework-banner,#cx-toast')) return;
      if (li.querySelector('li')) return; // 含子列表的是外层容器
      const t = oneLine(li.textContent || '');
      // 字母后面必须有内容或图片；只有 “A.” 的留给 optionsFromLabelBlocks 去拼
      const hasContent = /^\s*[A-Ha-h](?:\s*[、,，.．\)）:：]\s*|\s+|(?=[\u4e00-\u9fa5]))\S/.test(t) || /<img/i.test(li.innerHTML || '');
      if (!hasContent) return;
      const p = li.parentElement;
      if (!p) return;
      if (!groups.has(p)) groups.set(p, []);
      groups.get(p).push(li);
    });

    let best = null;
    groups.forEach((arr) => { if (!best || arr.length > best.length) best = arr; });
    if (!best || best.length < 2) return [];

    const opts = dedupeOptions(best.map(buildOptionItem).filter(Boolean));
    return looksLikeOptions(opts) ? opts : [];
  }

  // 有些页面把选项写成「<li>A.</li><li>选项内容</li><li><img></li>」——标号单独一个节点。
  // 这里按同一父级下「孤立字母节点」分组，把它和后面的兄弟节点拼回一条选项。
  function optionsFromLabelBlocks(scope) {
    if (!scope) return [];
    const labels = [];
    try {
      scope.querySelectorAll('li,p,div,span,td').forEach((el) => {
        if (el.closest(ANALYSIS_ZONE_SEL)) return;
        if (el.closest('#cx-helper-widget,#cx-homework-banner')) return;
        if (el.querySelector('img,li,div,p')) return;
        const t = oneLine(el.textContent || '');
        if (!/^[A-H][、.．\)）]?$/.test(t)) return;
        labels.push(el);
      });
    } catch (e) { return []; }
    if (labels.length < 2) return [];

    const groups = new Map();
    labels.forEach((el) => {
      const p = el.parentElement;
      if (!p) return;
      if (!groups.has(p)) groups.set(p, []);
      groups.get(p).push(el);
    });

    let best = null;
    groups.forEach((arr) => {
      const uniq = new Set(arr.map((el) => oneLine(el.textContent || '').charAt(0).toUpperCase()));
      if (uniq.size < 2) return;
      if (!best || arr.length > best.length) best = arr;
    });
    if (!best) return [];

    const result = best.map((labelEl, idx) => {
      const nextLabel = best[idx + 1];
      const holder = document.createElement('div');
      // 标号不放进 html，导出时统一输出 "A. "
      let sib = labelEl.nextElementSibling;
      let guard = 0;
      while (sib && sib !== nextLabel && guard++ < 8) {
        if (!sib.closest || !sib.closest(ANALYSIS_ZONE_SEL)) holder.appendChild(sib.cloneNode(true));
        sib = sib.nextElementSibling;
      }
      prepNode(holder);
      const label = oneLine(labelEl.textContent || '').charAt(0).toUpperCase();
      const body = oneLine(holder.textContent || '').replace(/^[、,，.．\)）:：\s]+/, '').trim();
      return {
        label: label,
        text: label + '、' + body,
        body: body,
        html: String(holder.innerHTML || '').trim()
      };
    });

    return dedupeOptions(result.filter((o) => o.text || /<img/i.test(o.html)));
  }

  function extractOptions(scope) {
    if (!scope) return [];
    for (const sel of OPTION_CONTAINER_SELS) {
      let containers = [];
      try { containers = Array.from(scope.querySelectorAll(sel)); } catch (e) { continue; }
      for (const c of containers) {
        if (c.closest(ANALYSIS_ZONE_SEL)) continue;
        const items = optionItemsFromContainer(c);
        if (items.length < 2) continue;
        const opts = dedupeOptions(items.map(buildOptionItem).filter(Boolean));
        if (looksLikeOptions(opts)) return opts;
      }
    }

    const liOpts = optionsFromLiItems(scope);
    if (liOpts.length >= 2) return liOpts;

    const labelOpts = optionsFromLabelBlocks(scope);
    if (looksLikeOptions(labelOpts)) return labelOpts;

    const scanned = optionsFromStructuredScan(scope);
    if (scanned.length >= 2) return scanned;

    const textOpts = optionsFromTextLines(scope);
    return looksLikeOptions(textOpts) ? textOpts : [];
  }

  function findOptionsWithScope(box, titleEl, allTitles) {
    let scope = box;
    let opts = extractOptions(scope);
    if (opts.length >= 2) return { scope: scope, options: opts };
    for (let i = 0; i < 3; i++) {
      const p = scope.parentElement;
      if (!p || p === document.body || p === document.documentElement) break;
      if (allTitles.some((t) => t !== titleEl && p.contains(t))) break;
      scope = p;
      opts = extractOptions(scope);
      if (opts.length >= 2) return { scope: scope, options: opts };
    }
    return { scope: box, options: opts.length ? opts : [] };
  }

  function extractContentWithImages(element) {
    return cloneClean(element, ANSWER_ZONE_SEL + ',ul,.stem_answer,.answer_p,.Py_tk');
  }

  function findQuestionElements() {
    // 1. 优先获取所有题目标题（精准区分小题标题与大题标题如“一. 单选题”）
    const rawTitles = Array.from(document.querySelectorAll(
      'h3.mark_name, .mark_name, h3[class*="mark"], .Zy_TItle, .questionTit, div[class*="Zy_TItle"], div[class*="mark_name"], .fontLabel'
    ));

    const questionTitles = rawTitles.filter((el) => {
      const text = oneLine(el.innerText || el.textContent || '');
      if (!text) return false;
      // 过滤大题分组标题，如 “一. 单选题 (共2题, 28.5分)”
      if (/^[一二三四五六七八九十]+[、\.\s]/.test(text)) return false;
      // 必须包含题号或题型
      return /^\d+\s*[、\.．\)）]/.test(text) ||
        /[\(（\[【]\s*(?:单选|多选|不定项|填空|判断|简答|计算|论述|名词解释|问答|分析|证明|阅读|翻译|写作)/.test(text);
    });

    if (questionTitles.length > 0) {
      const questionBoxes = [];
      questionTitles.forEach((titleEl) => {
        let box = titleEl.closest('.questionLi, div[id^="question"], .singleQuesId, .TiMu, .divQuestion, .mark_item, .workLi');
        if (box) {
          const insideTitles = questionTitles.filter((t) => t !== titleEl && box.contains(t));
          if (insideTitles.length === 0) {
            questionBoxes.push({ box: box, titleEl: titleEl });
            return;
          }
        }

        let curr = titleEl;
        while (curr && curr.parentElement && curr.parentElement !== document.body) {
          const parent = curr.parentElement;
          const parentHasOther = questionTitles.some((t) => t !== titleEl && parent.contains(t));
          if (parentHasOther) {
            box = curr;
            break;
          }
          curr = parent;
        }
        questionBoxes.push({ box: box || titleEl.parentElement, titleEl: titleEl });
      });
      return questionBoxes;
    }

    // 2. 备用兜底：通过题目容器类名提取（严格剔除包含其他候选容器的外层大包装器）
    const candidateSelectors = ['.questionLi', 'div[id^="question"]', '.singleQuesId', '.divQuestion', '.mark_item', '.TiMu'];
    let candidateEls = [];
    for (const sel of candidateSelectors) {
      const found = Array.from(document.querySelectorAll(sel));
      if (found.length > 0) candidateEls.push(...found);
    }

    const leafContainers = candidateEls.filter((c, idx) => {
      return !candidateEls.some((other, oIdx) => oIdx !== idx && c.contains(other));
    });

    return leafContainers.map((box) => ({
      box: box,
      titleEl: box.querySelector('h3.mark_name, .mark_name, .Zy_TItle, .questionTit, div[class*="Zy_TItle"]') || box
    }));
  }

  function questionAnswerScope(box, titleEl, allTitles) {
    let s = box;
    for (let i = 0; i < 3; i++) {
      const p = s.parentElement;
      if (!p || p === document.body || p === document.documentElement) break;
      if (allTitles.some((t) => t !== titleEl && p.contains(t))) break;
      s = p;
    }
    return s;
  }

  function readQuestionAnswers(scope, box) {
    const scopes = [];
    [scope, box].forEach((s) => {
      if (!s) return;
      if (!scopes.includes(s)) scopes.push(s);
    });

    const answerScopes = [];
    scopes.forEach((s) => {
      let found = [];
      try {
        found = Array.from(s.querySelectorAll('.mark_answer,.Py_answer,.mark_fill,.answerBg,.answerCon,.Py_tk,.myAnswer,.correctAnswer,.mark_analysis,.Py_analysis,.analysis'));
      } catch (e) {}
      found.forEach((el) => { if (!answerScopes.includes(el)) answerScopes.push(el); });
    });
    if (!answerScopes.length) answerScopes.push(box || scope);

    // 单独成段的「解析：」也算答案的结束位置，避免把解析并进答案
    const correctStops = [/我的答案/, /你的答案/, /(?:答案|题目|试题)解析/, /^\s*解析\s*[:：]/, /得分\s*[:：]/, /\d+(?:\.\d+)?\s*分/];
    const myStops = [/(?:正确答案|参考答案)/, /(?:答案|题目|试题)解析/, /^\s*解析\s*[:：]/, /得分\s*[:：]/, /\d+(?:\.\d+)?\s*分/];

    let correct = null;
    let mine = null;
    let analysis = null;
    let mineLabelled = false;

    for (const s of answerScopes) {
      if (!correct) {
        const r = extractLabeledRange(s, /(?:正确答案|参考答案)\s*[:：]?/, correctStops);
        if (r && (r.text || /<img/i.test(r.html))) correct = r;
      }
      if (!mine) {
        const r = extractLabeledRange(s, /(?:我的答案|你的答案)\s*[:：]?/, myStops);
        if (r && (r.text || /<img/i.test(r.html))) mine = r;
        else if (r) mineLabelled = true;
      }
      if (!analysis) {
        const r = extractLabeledRange(s, /(?:答案解析|题目解析|试题解析|解析)\s*[:：]?/, [/得分\s*[:：]/, /^\s*\d+(?:\.\d+)?\s*分/, /\n\s*\d+\s*[、\.．]/]);
        if (r && r.text) analysis = r;
      }
      if (correct && mine) break;
    }

    // 兜底：绿色字体的答案（部分页面答案不在 mark_answer 里）
    if (!correct) {
      const greenEls = Array.from(scope.querySelectorAll('.colorGreen,.fontGreen,.rightAnswer'));
      const texts = [];
      let html = '';
      greenEls.forEach((el) => {
        // 选项本身被标绿的情况要排除，避免把整条选项当成答案
        if (el.closest('ul.Zy_ulTk,ul.Zy_ulTop,.stem_answer,.answer_p')) return;
        const t = oneLine(el.innerText || '');
        if (!t || /正确答案/.test(t) || /\d+(?:\.\d+)?\s*分/.test(t)) return;
        texts.push(t);
        if (/<img/i.test(el.innerHTML || '')) html += el.innerHTML;
      });
      if (texts.length || html) {
        correct = { text: normalizeText(texts.join('\n')), html: html };
      }
    }

    // 兜底：直接对整个区域做文本正则
    const fullText = (box && (box.innerText || '')) || '';
    if (!correct && /正确答案/.test(fullText)) {
      const m = fullText.match(/正确答案\s*[:：]?\s*([\s\S]*?)(?:我的答案|答案解析|题目解析|$)/);
      if (m) correct = { text: normalizeText(m[1]), html: '' };
    }

    if (!correct) correct = { text: '', html: '' };
    if (!mine) mine = { text: '', html: '' };
    if (!analysis) analysis = { text: '', html: '' };

    // mineLabelled：页面有没有「我的答案」这个栏目（没有的话就不必提示“未作答”）
    return { correct: correct, mine: mine, analysis: analysis, mineLabelled: mineLabelled };
  }

  // 整块兜底渲染前的整理：去项目符号、合并只有“A.”的孤立行、清掉空节点
  function normalizeFallbackBlock(html) {
    return simplifyFragmentHtml(html, true);
  }

  function parseQuestion(box, titleEl, allTitles, index) {
    const titleClean = cloneClean(titleEl, ANSWER_ZONE_SEL + ',ul,.stem_answer,.answer_p,.Py_tk');
    let titleText = oneLine(titleClean.text);

    let qNum = String(index + 1);
    const numM = titleText.match(/^\s*(\d+)\s*[、\.．\)）]/);
    if (numM) qNum = numM[1];

    let qType = '';
    const typeM = titleText.match(/[\(（\[【]\s*([^\)）\]】]{0,24}?(?:单选|多选|不定项|填空|判断|简答|计算|论述|名词解释|问答|分析|证明|阅读|翻译|写作|连线|程序|完形)[^\)）\]】]{0,10})\s*[\)）\]】]/);
    if (typeM) qType = typeM[1].replace(/[,，]?\s*\d+(?:\.\d+)?\s*分/, '').trim();
    if (!qType) qType = /判断题/.test(titleText) ? '判断题' : '题目';

    let stemText = titleText
      .replace(/^\s*\d+\s*[、\.．\)）]\s*/, '')
      .replace(/^\s*\d+\s*(?=[\[\(（【])/, '')
      .replace(/^[\(（\[【][^\)）\]】]{0,30}[\)）\]】]\s*/, '')
      .trim();
    if (!stemText) stemText = titleText;

    // 题干 HTML（含图片）时，去掉开头的题号与题型标记
    let stemHtml = '';
    if (titleClean.html && /<img/i.test(titleClean.html)) {
      const holder = document.createElement('div');
      holder.innerHTML = titleClean.html;
      stripLeadingText(holder, [/^\s*\d+\s*[、\.．\)）]\s*/, /^[\(（\[【][^\)）\]】]{0,30}[\)）\]】]\s*/]);
      stemHtml = holder.innerHTML;
    }

    const isChoice = /单选|多选|不定项|选择/.test(qType);
    const found = findOptionsWithScope(box, titleEl, allTitles);
    const options = found.options || [];
    const scope = found.scope || box;

    // 答案区、得分栏可能在 box 外（如 box 是 .TiMu，而 mark_answer 是它的兄弟节点），
    // 向上找到“不包含其它题目”的最近祖先，专门用来读答案和得分
    const outer = questionAnswerScope(box, titleEl, allTitles);
    const answers = readQuestionAnswers(scope, outer);

    let score = '';
    const scoreEl = outer.querySelector('.score,.Py_score,.mark_score');
    if (scoreEl) score = oneLine(scoreEl.innerText || '').replace(/^得分\s*[:：]?/, '');
    if (!score) {
      const scoreMatch = (outer.innerText || '').match(/得分\s*[:：]?\s*(\d+(?:\.\d+)?)\s*分/);
      if (scoreMatch) score = scoreMatch[1] + ' 分';
      else {
        const anyScore = (outer.innerText || '').match(/(?:^|\s)(\d+(?:\.\d+)?)\s*分(?:$|\s)/);
        if (anyScore) score = anyScore[1] + ' 分';
      }
    }
    score = score.replace(/\s+/g, '');

    let isCorrect = null;
    if (scope.querySelector('.dui,i.icon-dui,.icon_right,.check_right,.colorGreen.dui')) isCorrect = true;
    else if (scope.querySelector('.cuo,i.icon-cuo,.icon_error,.check_error,.colorRed.cuo')) isCorrect = false;

    const correctText = cleanAnswerText(answers.correct.text);
    const myText = cleanAnswerText(answers.mine.text);

    // 选项一个都没抓到时的兜底：把整个题目区块（去掉答案区）原样保留，
    // 导出时直接渲染，保证题干和选项都不会丢
    let fallbackHtml = '';
    if (isChoice && options.length === 0) {
      const blockClean = cloneClean(box, ANSWER_ZONE_SEL + ',.score,.Py_score,button,.ai-explain');
      if (blockClean.html && blockClean.html.length < 40000 && blockClean.text.length > 10) {
        fallbackHtml = normalizeFallbackBlock(blockClean.html);
      }
    }

    return {
      index: qNum,
      type: qType,
      stem: stemText,
      stemHtml: stemHtml,
      fallbackHtml: fallbackHtml,
      options: options,
      myAnswer: myText,
      myAnswerHtml: answers.mine.html || '',
      correctAnswer: correctText,
      correctAnswerHtml: answers.correct.html || '',
      score: score,
      isCorrect: isCorrect,
      analysis: cleanAnswerText(answers.analysis.text),
      analysisHtml: answers.analysis.html || '',
      _isChoice: isChoice,
      _mineLabelled: answers.mineLabelled
    };
  }

  let debugFirstBoxHtml = '';
  let debugFirstMaterialHtml = '';
  let lastHomeworkSig = '';

  function homeworkSignature(title, questions) {
    const parts = [title, questions.length];
    questions.forEach((q) => {
      parts.push([q.index, (q.stem || '').length, (q.options || []).length, (q.correctAnswer || '').length, (q.correctAnswerHtml || '').length].join(':'));
    });
    return parts.join('|');
  }

  function scanHomeworkReview() {
    const questionItems = findQuestionElements();
    if (!questionItems || questionItems.length === 0) return;

    // 检查是否有答案或得分区域（确保是在批阅/出分页面，避免误触答题页面）
    const hasAnswers = questionItems.some((item) => {
      const text = item.box.innerText || '';
      return text.includes('我的答案') || text.includes('正确答案') || text.includes('得分') || text.includes('分');
    });
    if (!hasAnswers) return;

    // 获取试卷/作业标题
    let examTitle = '';
    const titleEl = document.querySelector('.mainTitle, .Zy_Top h3, h2.title, .work-title, .hetit, .new_work_title');
    if (titleEl) {
      examTitle = oneLine(titleEl.innerText || '');
    } else {
      examTitle = oneLine((document.title || '').replace(/[-_].*$/, '')) || '作业复习汇总';
    }

    const allTitles = questionItems.map((it) => it.titleEl);
    const parsedQuestions = [];
    questionItems.forEach((item, index) => {
      try {
        const q = parseQuestion(item.box, item.titleEl, allTitles, index);
        if (q && (q.stem || q.options.length)) parsedQuestions.push(q);
      } catch (e) {
        console.warn('[课件助手] 题目解析失败：', e);
      }
    });

    if (parsedQuestions.length === 0) return;

    // 页面 DOM 变动会反复触发扫描，内容没变就不再重复写存储/重排 UI
    const sig = homeworkSignature(examTitle, parsedQuestions);
    if (sig === lastHomeworkSig && capturedHomework.questions.length === parsedQuestions.length) return;
    lastHomeworkSig = sig;

    if (!debugFirstBoxHtml && questionItems[0] && questionItems[0].box) {
      debugFirstBoxHtml = String(questionItems[0].box.outerHTML || '').slice(0, 30000);
    }

    capturedHomework = {
      title: examTitle,
      questions: parsedQuestions,
      capturedAt: Date.now()
    };

    // 1. 在当前帧页面顶部注入高亮导出横幅（方便学生直接一键下载）
    injectHomeworkBanner(examTitle, parsedQuestions);

    // 2. 跨帧通知顶层窗口
    if (!isTop) {
      window.top.postMessage({
        type: 'CX_HOMEWORK_CAPTURED',
        homework: capturedHomework
      }, '*');
    }

    // 3. 明显抓不动时自动落诊断（选择题 ≥2 道却一个选项都没抓到）
    const choiceCount = parsedQuestions.filter((q) => q._isChoice).length;
    const withOptions = parsedQuestions.filter((q) => q._isChoice && q.options && q.options.length).length;
    if (choiceCount >= 2 && withOptions === 0) {
      autoDiagnostic('hw-nooptions');
    }

    // 3. 更新顶层悬浮球与存储
    updateWidgetBadge();
    updateWidgetList();
    syncToStorage();
  }

  // 注入页面顶部醒目复习横幅
  function injectHomeworkBanner(title, questions) {
    const existing = document.getElementById('cx-homework-banner');
    if (existing) {
      const countSpan = document.getElementById('cx-hw-count');
      if (countSpan) countSpan.innerText = questions.length;
      const optCount = document.getElementById('cx-hw-opt-count');
      if (optCount) optCount.innerText = questions.filter((q) => q.options && q.options.length).length;
      return;
    }

    const banner = document.createElement('div');
    banner.id = 'cx-homework-banner';
    banner.style.cssText = `
      position: relative;
      z-index: 99999;
      background: linear-gradient(135deg, #0f172a, #1e293b);
      color: #ffffff;
      padding: 12px 18px;
      margin: 12px auto 16px auto;
      border-radius: 8px;
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      justify-content: space-between;
      align-items: center;
      box-shadow: 0 4px 14px rgba(0,0,0,0.2);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "PingFang SC", "Microsoft YaHei", sans-serif;
      box-sizing: border-box;
      max-width: 1200px;
    `;

    banner.innerHTML = `
      <div style="display: flex; align-items: center; gap: 10px;">
        <span style="font-size: 22px;">📝</span>
        <div>
          <div style="font-weight: 600; font-size: 14px; line-height: 1.4;">
            已检测到本作业出分试题 <span id="cx-hw-count" style="color: #38bdf8; font-size: 16px; font-weight: bold;">${questions.length}</span> 道（含选项 <span id="cx-hw-opt-count" style="color: #4ade80; font-weight: bold;">${questions.filter((q) => q.options && q.options.length).length}</span> 道，答案图片一并保留）
          </div>
          <div style="font-size: 11px; color: #94a3b8; margin-top: 2px;">
            一键导出复习文档：Word(.doc) / 网页(.html) 均为单文件，图片已内嵌
          </div>
        </div>
      </div>
      <div style="display: flex; gap: 8px; align-items: center; flex-wrap: wrap;">
        <button id="cx-hw-btn-doc" style="background: #0284c7; color: #ffffff; border: none; padding: 6px 12px; border-radius: 4px; font-size: 12px; font-weight: 500; cursor: pointer;">
          📄 导出 Word (.doc)
        </button>
        <button id="cx-hw-btn-html" style="background: #0d9488; color: #ffffff; border: none; padding: 6px 12px; border-radius: 4px; font-size: 12px; font-weight: 500; cursor: pointer;">
          🌐 导出网页 (.html)
        </button>
        <button id="cx-hw-btn-md" style="background: #334155; color: #ffffff; border: 1px solid #64748b; padding: 6px 10px; border-radius: 4px; font-size: 12px; cursor: pointer;">
          📋 导出 Markdown
        </button>
        <button id="cx-hw-btn-copy" style="background: #334155; color: #ffffff; border: 1px solid #64748b; padding: 6px 10px; border-radius: 4px; font-size: 12px; cursor: pointer;">
          📑 复制试题文本
        </button>
        <button id="cx-hw-btn-diag" title="导出一份结构诊断文件到下载目录，便于反馈" style="background: transparent; color: #94a3b8; border: 1px solid #475569; padding: 6px 8px; border-radius: 4px; font-size: 12px; cursor: pointer;">
          🔍 诊断
        </button>
      </div>
    `;

    const bind = (id, fn) => {
      const el = banner.querySelector(id);
      if (el) el.addEventListener('click', fn);
    };

    bind('#cx-hw-btn-doc', function () { runExportWithFeedback('doc', this); });
    bind('#cx-hw-btn-html', function () { runExportWithFeedback('html', this); });
    bind('#cx-hw-btn-md', function () { runExportWithFeedback('md', this); });
    bind('#cx-hw-btn-copy', function () { copyPlainText(capturedHomework.title, capturedHomework.questions, this); });
    bind('#cx-hw-btn-diag', function () { diagnoseHomework(); });

    const target = document.querySelector('.padBom50, #workLibrary, .mainTitle, .Zy_Top') || document.body.firstElementChild || document.body;
    if (target && target.parentElement) {
      target.parentElement.insertBefore(banner, target);
    } else {
      document.body.prepend(banner);
    }
  }

  async function runExportWithFeedback(format, btnEl) {
    const orig = btnEl ? btnEl.innerText : '';
    if (btnEl) btnEl.innerText = '准备中…';
    try {
      const res = await exportHomework(format, (d, t) => {
        if (btnEl) btnEl.innerText = '取图 ' + d + '/' + t;
      });
      if (btnEl) {
        btnEl.innerText = res && res.ok ? '✔ 已导出' : (res && res.error ? '✖ ' + res.error : '✖ 导出失败');
      }
    } catch (e) {
      console.warn('[课件助手] 导出失败', e);
      if (btnEl) btnEl.innerText = '✖ 导出失败';
    }
    setTimeout(() => { if (btnEl) btnEl.innerText = orig; }, 2600);
  }

  // ===============================
  // 3. 复习文档生成与导出（v1.5.0：图片内联，Word 用 MHTML 单文件，保图不失真）
  // ===============================

  const IMG_MAX_WIDTH = 520;

  function safeFileName(title) {
    const clean = String(title || '作业复习汇总')
      .replace(/[\\/:*?"<>|\r\n\t]/g, '_')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 80);
    return clean || '作业复习汇总';
  }

  function extractCorrectLabels(text) {
    const raw = String(text || '').trim();
    if (!raw) return new Set();
    const compact = raw.replace(/[，,、；;．.\s]/g, '').toUpperCase();
    if (/^[A-H]{1,8}$/.test(compact)) return new Set(compact.split(''));
    // 形如 “B:P 归入 A1…” / “B、选项内容” 的答案，取开头那个字母
    const m = raw.match(/^\s*([A-Ha-h])\s*[:：、.．\)）]\s*/);
    if (m) return new Set([m[1].toUpperCase()]);
    return new Set();
  }

  function parseDataUrl(dataUrl) {
    const m = /^data:([^;,]*)(;base64)?,([\s\S]*)$/.exec(dataUrl || '');
    if (!m) return null;
    return { mime: m[1] || 'image/png', base64: m[3] || '', isBase64: !!m[2] };
  }

  function mimeToExt(mime) {
    const m = String(mime || '').toLowerCase();
    if (m.indexOf('jpeg') >= 0 || m.indexOf('jpg') >= 0) return 'jpg';
    if (m.indexOf('gif') >= 0) return 'gif';
    if (m.indexOf('webp') >= 0) return 'webp';
    if (m.indexOf('bmp') >= 0) return 'bmp';
    if (m.indexOf('svg') >= 0) return 'svg';
    if (m.indexOf('png') >= 0) return 'png';
    return 'png';
  }

  function bytesToBase64(bytes) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function b64EncodeUtf8(str) {
    const bytes = new TextEncoder().encode(str);
    return bytesToBase64(bytes);
  }

  function wrapBase64(b64, width) {
    const w = width || 76;
    const out = [];
    for (let i = 0; i < b64.length; i += w) out.push(b64.slice(i, i + w));
    return out.join('\r\n');
  }

  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(fr.result);
      fr.onerror = reject;
      fr.readAsDataURL(blob);
    });
  }

  function fetchImageAsDataUrl(url) {
    return new Promise((resolve) => {
      if (!url) { resolve({ ok: false }); return; }
      if (/^data:/i.test(url)) { resolve({ ok: true, dataUrl: url }); return; }

      if (HAS_CHROME_EXT) {
        try {
          chrome.runtime.sendMessage({ action: 'FETCH_IMAGE', url: url }, (res) => {
            if (chrome.runtime.lastError || !res || !res.ok || !res.dataUrl) resolve({ ok: false });
            else resolve({ ok: true, dataUrl: res.dataUrl });
          });
          return;
        } catch (e) {}
      }

      if (typeof GM_xmlhttpRequest === 'function') {
        try {
          GM_xmlhttpRequest({
            method: 'GET',
            url: url,
            responseType: 'blob',
            onload: function (r) {
              if (!r || !r.response) { resolve({ ok: false }); return; }
              blobToDataUrl(r.response).then((d) => resolve({ ok: true, dataUrl: d })).catch(() => resolve({ ok: false }));
            },
            onerror: function () { resolve({ ok: false }); }
          });
          return;
        } catch (e) {}
      }

      fetch(url, { credentials: 'include' })
        .then((r) => r.blob())
        .then((blob) => blobToDataUrl(blob))
        .then((d) => resolve({ ok: true, dataUrl: d }))
        .catch(() => resolve({ ok: false }));
    });
  }

  function measureImage(dataUrl) {
    return new Promise((resolve) => {
      const img = new Image();
      let done = false;
      const finish = (w, h) => { if (!done) { done = true; resolve({ w: w || 0, h: h || 0 }); } };
      img.onload = () => finish(img.naturalWidth, img.naturalHeight);
      img.onerror = () => finish(0, 0);
      setTimeout(() => finish(0, 0), 6000);
      img.src = dataUrl;
    });
  }

  function collectImageUrls(questions) {
    const set = new Set();
    const scan = (html) => {
      if (!html || typeof html !== 'string') return;
      const re = /<img\b[^>]*>/gi;
      let m;
      while ((m = re.exec(html))) {
        const tag = m[0];
        const u = tag.match(/\bdata-cx-src="([^"]*)"/i) || tag.match(/\bsrc="([^"]*)"/i);
        if (!u) continue;
        const url = u[1].replace(/&amp;/g, '&');
        if (url && !/^data:/i.test(url)) set.add(url);
      }
    };
    questions.forEach((q) => {
      scan(q.stemHtml);
      scan(q.correctAnswerHtml);
      scan(q.myAnswerHtml);
      scan(q.analysisHtml);
      (q.options || []).forEach((o) => scan(o.html));
    });
    return Array.from(set);
  }

  async function prepareImages(questions, onProgress) {
    const urls = collectImageUrls(questions);
    const map = new Map();
    if (!urls.length) return map;

    let cursor = 0;
    let finished = 0;
    const total = urls.length;

    async function worker() {
      while (cursor < total) {
        const url = urls[cursor++];
        const r = await fetchImageAsDataUrl(url);
        if (r && r.ok && r.dataUrl) {
          const size = await measureImage(r.dataUrl);
          map.set(url, { dataUrl: r.dataUrl, w: size.w, h: size.h });
        } else {
          map.set(url, { dataUrl: '', w: 0, h: 0 });
        }
        finished++;
        if (onProgress) {
          try { onProgress(finished, total); } catch (e) {}
        }
      }
    }

    const workers = [];
    const n = Math.min(6, total);
    for (let i = 0; i < n; i++) workers.push(worker());
    await Promise.all(workers);
    return map;
  }

  function rewriteImgTags(html, imageMap, mode, parts) {
    if (!html) return '';
    return String(html).replace(/<img\b[^>]*>/gi, (tag) => {
      const m = tag.match(/\bdata-cx-src="([^"]*)"/i) || tag.match(/\bsrc="([^"]*)"/i);
      const url = m ? m[1].replace(/&amp;/g, '&') : '';
      const info = url ? imageMap.get(url) : null;
      if (!info || !info.dataUrl) {
        return '<span style="color:#b91c1c;font-size:13px;">[图片加载失败，可在课程页面右键另存]</span>';
      }
      let w = info.w || 0;
      let h = info.h || 0;
      if (w > IMG_MAX_WIDTH && h) {
        h = Math.round((h * IMG_MAX_WIDTH) / w);
        w = IMG_MAX_WIDTH;
      }
      let src = info.dataUrl;
      if (mode === 'mhtml') {
        let part = null;
        for (const p of parts) { if (p.dataUrl === info.dataUrl) { part = p; break; } }
        if (!part) {
          const pd = parseDataUrl(info.dataUrl);
          const ext = pd ? mimeToExt(pd.mime) : 'png';
          const idx = String(parts.length + 1);
          part = {
            name: 'image' + ('000' + idx).slice(-3) + '.' + ext,
            mime: pd ? pd.mime : 'image/png',
            base64: pd ? pd.base64 : '',
            dataUrl: info.dataUrl
          };
          parts.push(part);
        }
        src = 'document_files/' + part.name;
      }
      const sizeAttr = w && h ? ' width="' + w + '" height="' + h + '"' : '';
      return '<img src="' + src + '"' + sizeAttr + ' style="max-width:' + IMG_MAX_WIDTH + 'px;height:auto;vertical-align:middle;" />';
    });
  }

  function renderFragment(html, text, imageMap, mode, parts) {
    // 含图片的片段先整理成纯行内内容（去掉列表/标题/非法嵌套），再替换图片地址
    if (html && /<img/i.test(html)) return rewriteImgTags(simplifyFragmentHtml(html, false), imageMap, mode, parts);
    const plain = text || stripTags(html || '');
    return escapeHtml(plain).replace(/\n/g, '<br>');
  }

  // ---------- 简洁版式（v1.6.1）：只用 <p> 段落 + 行内元素 ----------
  // 每行一个 <p>，不嵌套列表 / 标题 / 卡片。实测 Word 只认 <p> 的外边距、不认 <div> 的，
  // 行距要用百分比（固定值会裁掉行内图片），间距统一写 pt，这样 Word / WPS / 浏览器里一致。
  const LINE = 'line-height:140%;';
  const C_OK = '#059669';
  const C_BAD = '#dc2626';
  const C_META = '#64748b';

  function compactAnswer(s) {
    return String(s || '').replace(/[\s，,、；;．.。:：()（）\[\]【】]/g, '').toUpperCase();
  }

  // 把答案文本拆成“选项字母 + 其余内容”，识别 "B"、"BD"、"B、D"、"B:选项内容" 这几种写法
  function parseAnswer(text) {
    const raw = String(text || '').trim();
    const compact = compactAnswer(raw);
    if (/^[A-H]{1,8}$/.test(compact)) return { letters: compact.split(''), rest: '' };
    const m = raw.match(/^\s*([A-Ha-h])\s*[、,，.．\)）:：]\s*([\s\S]*)$/);
    if (m) return { letters: [m[1].toUpperCase()], rest: compactAnswer(m[2]) };
    return { letters: [], rest: compact };
  }

  // 两条答案是否相同：字母一致，且附带内容也一致（或其中一方只写了字母）
  function answersMatch(a, b) {
    const pa = parseAnswer(a);
    const pb = parseAnswer(b);
    if (!pa.letters.length || !pb.letters.length) return !!pa.rest && pa.rest === pb.rest;
    const sameLetters = pa.letters.length === pb.letters.length && pa.letters.every((l) => pb.letters.indexOf(l) >= 0);
    return sameLetters && (!pa.rest || !pb.rest || pa.rest === pb.rest);
  }

  function tidyAnswerText(s) {
    return String(s || '').replace(/^([A-Ha-h])\s*([:：、.．\)）])\s*/, '$1$2').trim();
  }

  // 答案按行输出：解析时用两个空格分隔各行（多个空、多段），这里换成分行显示
  function answerLinesHtml(s) {
    return escapeHtml(tidyAnswerText(s).replace(/[ \t]{2,}/g, '\n')).replace(/\n/g, '<br>');
  }

  // 正确答案的展示文字：选项已抓到、且答案就是对应选项时只显示字母，否则显示原文
  function correctAnswerDisplay(q) {
    const raw = tidyAnswerText(q.correctAnswer);
    if (!raw) return '（系统未公布）';
    const info = parseAnswer(raw);
    const opts = q.options || [];
    if (!/<img/i.test(q.correctAnswerHtml || '') && info.letters.length) {
      const picked = info.letters.map((l) => opts.filter((o) => o.label === l)[0]);
      if (picked.every(Boolean)) {
        if (!info.rest) return info.letters.slice().sort().join('、');
        if (compactAnswer(picked[0].body || '') === info.rest) return info.letters[0];
      }
    }
    return raw;
  }

  // “我的答案”只在未作答或与正确答案不一致时显示
  function shouldShowMyAnswer(q) {
    const mine = q.myAnswer || '';
    const mineHtml = q.myAnswerHtml || '';
    const corr = q.correctAnswer || '';
    const corrHtml = q.correctAnswerHtml || '';
    if (!mine && !/<img/i.test(mineHtml)) return !!corr && q._mineLabelled !== false; // 页面没有“我的答案”栏目时不提示未作答
    if (/<img/i.test(mineHtml) || /<img/i.test(corrHtml)) return mineHtml !== corrHtml;
    return !answersMatch(mine, corr);
  }

  function buildQuestionBlock(q, imageMap, mode, parts) {
    const labels = extractCorrectLabels(q.correctAnswer);
    const opts = (q.options && q.options.length) ? q.options : null;
    let lines = '';

    if (!opts && q.fallbackHtml) {
      // 结构没解析出来：输出整理过的题目区块（题干 + 选项 + 图片都在）
      lines += '<p style="margin:12pt 0 0 0;' + LINE + '">' + rewriteImgTags(q.fallbackHtml, imageMap, mode, parts) + '</p>';
    } else {
      // 题干：1.（单选题）题干
      const typeHtml = (q.type && q.type !== '题目')
        ? '<span style="color:' + C_META + ';font-size:9pt;">（' + escapeHtml(q.type) + '）</span>'
        : '';
      lines += '<p style="margin:12pt 0 0 0;' + LINE + '"><b>' + escapeHtml(q.index) + '.</b> ' + typeHtml +
        renderFragment(q.stemHtml, q.stem || '', imageMap, mode, parts) + '</p>';

      // 选项：A. 内容，一行一个；正确项加粗绿色
      if (opts) {
        opts.forEach((o) => {
          const hit = !!(o.label && labels.has(o.label));
          const body = /<img/i.test(o.html || '')
            ? renderFragment(o.html, o.body || o.text || '', imageMap, mode, parts)
            : escapeHtml(oneLine(o.body || o.text || ''));
          lines += '<p style="margin:1pt 0 1pt 10.5pt;' + LINE + (hit ? 'color:' + C_OK + ';font-weight:bold;' : '') + '">' +
            (o.label ? '<b>' + o.label + '.</b> ' : '') + body + '</p>';
        });
      } else if (q._isChoice) {
        lines += '<p style="margin:1pt 0 1pt 10.5pt;font-size:9pt;color:' + C_META + '">[未抓到选项，可在课程页面点「诊断」反馈]</p>';
      }
    }

    // 答案
    const correctHtml = /<img/i.test(q.correctAnswerHtml || '')
      ? renderFragment(q.correctAnswerHtml, q.correctAnswer, imageMap, mode, parts)
      : answerLinesHtml(correctAnswerDisplay(q));
    // 答案行用悬挂缩进：多行答案的第二行对齐到“正确答案：”后面；得分跟在答案后面
    lines += '<p style="margin:4pt 0 0 52.5pt;text-indent:-52.5pt;' + LINE + '">正确答案：<b style="color:' + C_OK + ';">' + correctHtml + '</b>' +
      (q.score ? '<span style="color:' + C_META + ';font-size:9pt;">（' + escapeHtml(q.score) + '）</span>' : '') + '</p>';

    if (shouldShowMyAnswer(q)) {
      const mineHtml = /<img/i.test(q.myAnswerHtml || '')
        ? renderFragment(q.myAnswerHtml, q.myAnswer, imageMap, mode, parts)
        : answerLinesHtml(q.myAnswer || '未作答');
      lines += '<p style="margin:1pt 0 0 52.5pt;text-indent:-52.5pt;' + LINE + '">我的答案：<span style="color:' + C_BAD + ';">' + mineHtml + '</span></p>';
    }

    if (q.analysis || q.analysisHtml) {
      lines += '<p style="margin:1pt 0 0 30pt;text-indent:-30pt;' + LINE + 'color:#475569;font-size:10pt;">解析：' +
        renderFragment(q.analysisHtml, q.analysis, imageMap, mode, parts) + '</p>';
    }

    return lines;
  }

  function buildDocHtml(title, questions, imageMap, mode, parts) {
    const dateStr = new Date().toLocaleString('zh-CN');
    const blocks = questions.map((q) => buildQuestionBlock(q, imageMap, mode, parts)).join('');

    return '<!DOCTYPE html>\n' +
      '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">\n' +
      '<head>\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">\n<meta charset="utf-8">\n<title>' + escapeHtml(title) + ' - 作业复习汇总</title>\n' +
      '<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom><w:DoNotOptimizeForBrowser/></w:WordDocument></xml><![endif]-->\n' +
      '<style>body{margin:24px;font-family:"Microsoft YaHei","PingFang SC","SimSun",sans-serif;font-size:14px;color:#1e293b;}' +
      'img{max-width:520px;height:auto;vertical-align:middle;}td,th{font-size:13px;}</style>\n</head>\n<body>\n' +
      '<p style="margin:0 0 3pt 0;text-align:center;font-size:15pt;font-weight:bold;">' + escapeHtml(title) + ' - 作业复习汇总</p>\n' +
      '<p style="margin:0 0 12pt 0;text-align:center;font-size:9pt;color:#64748b;">共 ' + questions.length + ' 题 ｜ 导出时间：' + escapeHtml(dateStr) + '</p>\n' +
      blocks +
      '\n<p style="margin:12pt 0 0 0;text-align:center;font-size:8pt;color:#94a3b8;">由「课件与作业整理助手」导出，仅供个人复习使用</p>\n' +
      '</body>\n</html>';
  }

  function buildMhtmlDocument(title, html, parts) {
    const boundary = '----=_NextPart_CX_REVIEW_0001';
    const rootLocation = 'file:///C:/cxreview/document.htm';

    const lines = [];
    lines.push('MIME-Version: 1.0');
    lines.push('Content-Type: multipart/related; type="text/html"; boundary="' + boundary + '"');
    lines.push('');
    lines.push('--' + boundary);
    lines.push('Content-Type: text/html; charset="utf-8"');
    lines.push('Content-Transfer-Encoding: base64');
    lines.push('Content-Location: ' + rootLocation);
    lines.push('');
    lines.push(wrapBase64(b64EncodeUtf8(html), 76));
    lines.push('');

    parts.forEach((p) => {
      lines.push('--' + boundary);
      lines.push('Content-Type: ' + p.mime);
      lines.push('Content-Transfer-Encoding: base64');
      lines.push('Content-Location: file:///C:/cxreview/document_files/' + p.name);
      lines.push('');
      lines.push(wrapBase64(p.base64, 76));
      lines.push('');
    });

    lines.push('--' + boundary + '--');
    lines.push('');
    return lines.join('\r\n');
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      try { document.body.removeChild(a); } catch (e) {}
      try { URL.revokeObjectURL(url); } catch (e) {}
    }, 20000);
  }

  function toast(msg, isError) {
    let el = document.getElementById('cx-toast');
    if (!el) {
      el = document.createElement('div');
      el.id = 'cx-toast';
      el.style.cssText = 'position:fixed;left:50%;bottom:60px;transform:translateX(-50%);z-index:2147483647;padding:10px 16px;border-radius:6px;font-size:13px;font-family:-apple-system,"Microsoft YaHei",sans-serif;box-shadow:0 6px 20px rgba(0,0,0,.25);transition:opacity .25s;';
      document.body.appendChild(el);
    }
    el.style.background = isError ? '#b91c1c' : '#0f172a';
    el.style.color = '#fff';
    el.innerText = msg;
    el.style.opacity = '1';
    clearTimeout(el._t);
    el._t = setTimeout(() => { el.style.opacity = '0'; }, 3200);
  }

  async function exportHomework(format, onProgress) {
    const hw = capturedHomework;
    if (!hw || !hw.questions || !hw.questions.length) {
      toast('还没有捕获到试题，请先打开已出分的作业/测验页面', true);
      return { ok: false, error: '无试题' };
    }

    const imageMap = await prepareImages(hw.questions, onProgress);
    const title = hw.title || '作业复习汇总';
    const base = safeFileName(title);

    if (format === 'doc') {
      const parts = [];
      const html = buildDocHtml(title, hw.questions, imageMap, 'mhtml', parts);
      const mhtml = buildMhtmlDocument(title, html, parts);
      const blob = new Blob([mhtml], { type: 'application/msword' });
      downloadBlob(blob, base + '_复习汇总.doc');
      toast('已导出 Word 文档（含 ' + parts.length + ' 张图片）');
      return { ok: true };
    }

    if (format === 'html') {
      const parts = [];
      const html = buildDocHtml(title, hw.questions, imageMap, 'inline', parts);
      const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
      downloadBlob(blob, base + '_复习汇总.html');
      toast('已导出网页文件（图片已内嵌）');
      return { ok: true };
    }

    if (format === 'md') {
      const md = buildMarkdown(title, hw.questions, imageMap);
      const blob = new Blob(['\ufeff' + md], { type: 'text/markdown;charset=utf-8' });
      downloadBlob(blob, base + '_复习汇总.md');
      toast('已导出 Markdown');
      return { ok: true };
    }

    if (format === 'txt') {
      const txt = generatePlainText(title, hw.questions);
      const ok = await copyText(txt);
      toast(ok ? '已复制全部试题文本' : '复制失败，请手动选择复制', !ok);
      return { ok: ok };
    }

    return { ok: false, error: '未知格式' };
  }

  function imagesOfHtml(html, imageMap) {
    const out = [];
    if (!html) return out;
    const re = /<img\b[^>]*>/gi;
    let m;
    while ((m = re.exec(html))) {
      const u = m[0].match(/\bdata-cx-src="([^"]*)"/i) || m[0].match(/\bsrc="([^"]*)"/i);
      if (!u) continue;
      const url = u[1].replace(/&amp;/g, '&');
      const info = imageMap.get(url);
      if (info && info.dataUrl) out.push(info.dataUrl);
    }
    return out;
  }

  function blockToMarkdown(html, text, imageMap, indent) {
    const pad = indent || '';
    let out = '';
    const imgs = imagesOfHtml(html, imageMap);
    if (text) out += pad + text + '\n';
    imgs.forEach((d) => { out += '\n' + pad + '![](' + d + ')\n\n'; });
    if (!text && !imgs.length && html) out += pad + stripTags(html) + '\n';
    return out;
  }

  function buildMarkdown(title, questions, imageMap) {
    const dateStr = new Date().toLocaleString('zh-CN');
    let md = '# ' + title + ' - 作业复习汇总\n\n';
    md += '> 导出时间：' + dateStr + ' ｜ 共 ' + questions.length + ' 题\n\n---\n\n';

    questions.forEach((q) => {
      const labels = extractCorrectLabels(q.correctAnswer);
      md += '## ' + q.index + '. 【' + q.type + '】\n\n';
      if (q.fallbackHtml && !(q.options && q.options.length)) {
        md += blockToMarkdown(q.fallbackHtml, stripTags(q.fallbackHtml), imageMap, '') + '\n';
      } else {
        md += blockToMarkdown(q.stemHtml, q.stem || '', imageMap, '') + '\n';
      }

      if (q.options && q.options.length) {
        q.options.forEach((o) => {
          const hit = o.label && labels.has(o.label);
          md += '- ' + (hit ? '**✔ ' : '') + oneLine(o.text) + (hit ? '**' : '') + '\n';
          imagesOfHtml(o.html, imageMap).forEach((d) => { md += '\n  ![](' + d + ')\n\n'; });
        });
        md += '\n';
      }

      md += '- **我的答案**：' + (oneLine(q.myAnswer) || '未作答') + '\n';
      imagesOfHtml(q.myAnswerHtml, imageMap).forEach((d) => { md += '\n  ![](' + d + ')\n\n'; });
      md += '- **正确答案**：' + (oneLine(q.correctAnswer) || '（系统未公布）') + '\n';
      imagesOfHtml(q.correctAnswerHtml, imageMap).forEach((d) => { md += '\n  ![](' + d + ')\n\n'; });
      if (q.score) md += '- **得分**：' + q.score + '\n';
      if (q.analysis) md += '- **解析**：' + oneLine(q.analysis) + '\n';
      imagesOfHtml(q.analysisHtml, imageMap).forEach((d) => { md += '\n  ![](' + d + ')\n\n'; });
      md += '\n---\n\n';
    });

    return md;
  }

  function generatePlainText(title, questions) {
    let txt = '【' + title + ' - 作业复习汇总】\n';
    txt += '共 ' + questions.length + ' 道题\n\n';
    questions.forEach((q) => {
      const stemForText = (q.fallbackHtml && !(q.options && q.options.length)) ? stripTags(q.fallbackHtml) : q.stem;
      txt += q.index + '. [' + q.type + '] ' + oneLine(stemForText) + '\n';
      if (q.options && q.options.length) {
        q.options.forEach((o) => {
          const labels = extractCorrectLabels(q.correctAnswer);
          const hit = o.label && labels.has(o.label);
          txt += '   ' + (hit ? '✔ ' : '') + oneLine(o.text) + '\n';
        });
      }
      txt += '   我的答案: ' + (oneLine(q.myAnswer) || '未作答') + '\n';
      txt += '   正确答案: ' + (oneLine(q.correctAnswer) || '（系统未公布）') + '\n';
      if (q.score) txt += '   得分: ' + q.score + '\n';
      if (q.analysis) txt += '   解析: ' + oneLine(q.analysis) + '\n';
      if (/<img/i.test(q.correctAnswerHtml || '')) txt += '   （正确答案含图片，建议导出 Word 查看）\n';
      txt += '\n';
    });
    return txt;
  }

  function copyText(text) {
    return new Promise((resolve) => {
      try {
        navigator.clipboard.writeText(text).then(() => resolve(true)).catch(() => resolve(fallbackCopy(text)));
      } catch (e) {
        resolve(fallbackCopy(text));
      }
    });
  }

  function fallbackCopy(text) {
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.cssText = 'position:fixed;left:-9999px;top:0;';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      return ok;
    } catch (e) { return false; }
  }

  function copyPlainText(title, questions, btnEl) {
    if (!questions || !questions.length) {
      toast('还没有捕获到试题', true);
      return;
    }
    const text = generatePlainText(title || '作业复习汇总', questions);
    copyText(text).then((ok) => {
      if (btnEl) {
        const orig = btnEl.innerText;
        btnEl.innerText = ok ? '✔ 已复制全部试题' : '✖ 复制失败';
        setTimeout(() => { btnEl.innerText = orig; }, 2000);
      }
    });
  }

  // 一键诊断：把首题的原始 DOM 与捕获结果复制出来，便于反馈页面结构差异
  let autoDiagCount = 0;
  let lastAutoDiagAt = 0;

  // 抓取明显失败时自动落一份结构诊断到下载目录，用户不用手动点
  function autoDiagnostic(reason) {
    if (autoDiagCount >= 3) return;
    const now = Date.now();
    if (now - lastAutoDiagAt < 120000) return;
    lastAutoDiagAt = now;
    autoDiagCount++;
    try {
      const info = buildDiagnosticPayload(false);
      info.autoReason = reason;
      const fname = 'cx-auto-' + reason + '-' + (location.host || 'page').replace(/[^\w.-]/g, '_') +
        '-' + new Date().toISOString().replace(/[:.]/g, '-') + '.json';
      downloadBlob(new Blob([JSON.stringify(info, null, 2)], { type: 'application/json;charset=utf-8' }), fname);
      toast('抓取异常，已自动生成诊断文件：' + fname);
    } catch (e) {}
  }

  function buildDiagnosticPayload(isFrame) {
    const hw = capturedHomework;
    const files = Array.from(capturedFiles.values());

    let bodyHtml = '';
    try {
      const clone = document.body.cloneNode(true);
      clone.querySelectorAll('#cx-helper-widget,#cx-homework-banner,#cx-toast,#cx-tm-widget').forEach((x) => x.remove());
      bodyHtml = String(clone.innerHTML || '').slice(0, isFrame ? 200000 : 350000);
    } catch (e) {}

    return {
      frame: !!isFrame,
      url: location.href,
      host: location.host,
      uid: getUid(),
      title: hw.title,
      count: (hw.questions || []).length,
      optionsCaptured: (hw.questions || []).filter((q) => q.options && q.options.length).length,
      questions: (hw.questions || []).slice(0, 5).map((q) => ({
        index: q.index,
        type: q.type,
        stem: q.stem,
        stemHasImg: /<img/i.test(q.stemHtml || ''),
        hasFallbackBlock: !!q.fallbackHtml,
        options: (q.options || []).map((o) => ({ label: o.label, text: o.text, hasImg: /<img/i.test(o.html || '') })),
        myAnswer: q.myAnswer,
        correctAnswer: q.correctAnswer,
        correctHasImg: /<img/i.test(q.correctAnswerHtml || ''),
        score: q.score
      })),
      files: files.slice(0, 10).map((f) => ({
        name: f.name,
        objectId: f.objectId || '',
        dataId: f.dataId || '',
        bestUrl: f.bestUrl,
        candidates: (f.candidateUrls || []).slice(0, 3)
      })),
      lastDownloadLog: lastDownloadLog,
      firstQuestionHtml: debugFirstBoxHtml,
      firstMaterialHtml: debugFirstMaterialHtml,
      pageTextSample: String((document.body && document.body.innerText) || '').slice(0, 4000),
      bodyHtmlSample: bodyHtml
    };
  }

  function collectFrameDiagnostics(timeout) {
    return new Promise((resolve) => {
      let count = 0;
      try { count = window.frames ? window.frames.length : 0; } catch (e) { count = 0; }
      if (!count) { resolve([]); return; }

      const frames = [];
      const handler = (event) => {
        const d = event.data;
        if (d && d.type === 'CX_DIAG_RESPONSE' && d.info) frames.push(d.info);
      };
      window.addEventListener('message', handler);
      for (let i = 0; i < count; i++) {
        try { window.frames[i].postMessage({ type: 'CX_DIAG_REQUEST' }, '*'); } catch (e) {}
      }
      setTimeout(() => {
        window.removeEventListener('message', handler);
        resolve(frames);
      }, timeout || 800);
    });
  }

  async function diagnoseHomework() {
    const info = buildDiagnosticPayload(false);
    try {
      const frames = await collectFrameDiagnostics(800);
      const useful = frames.filter((f) => (f.count && f.count > 0) || (f.bodyHtmlSample && f.bodyHtmlSample.length > 500));
      if (useful.length) info.frames = useful;
    } catch (e) {}

    const text = JSON.stringify(info, null, 2);
    copyText(text);
    try {
      const fname = 'cx-diag-' + (location.host || 'page').replace(/[^\w.-]/g, '_') + '-' +
        new Date().toISOString().replace(/[:.]/g, '-') + '.json';
      downloadBlob(new Blob([text], { type: 'application/json;charset=utf-8' }), fname);
      toast('诊断文件已存到「下载」目录：' + fname);
    } catch (e) {
      toast('诊断信息已复制到剪贴板', false);
    }
    try { console.log('[课件助手] 诊断信息', info); } catch (e) {}
    return info;
  }

  // ===============================
  // 4. 安全下载逻辑（通过 Background 或原生导航）
  // ===============================

  // 用 ananas/status 换带签名的直链必须由 background 发起：
  // content script 在 mooc1-1 / i.chaoxing.com 等页面属于跨域，fetch 会被 CORS 拦掉，
  // 一旦拿不到签名地址就退回 d0.cldisk.com/download/{objectId}，服务端必然 403。
  function getUid() {
    const pick = (v) => {
      if (!v) return '';
      if (typeof v === 'string' || typeof v === 'number') return String(v).trim();
      // 课程页面里 window.uid 经常是 <input id="uid"> 元素，不是字符串
      if (typeof v === 'object' && typeof v.value === 'string') return v.value.trim();
      return '';
    };
    try {
      const fromWin = pick(window.uid) || pick(window._uid) || pick(window.userId);
      if (fromWin && /^\d{3,}$/.test(fromWin)) return fromWin;
    } catch (e) {}
    try {
      const el = document.querySelector('#uid, input[name="uid"], input#uid, #_uid');
      const v = el && (el.value || el.getAttribute('value'));
      if (v && /^\d{3,}$/.test(String(v).trim())) return String(v).trim();
    } catch (e) {}
    const m = (document.cookie || '').match(/(?:^|;\s*)(?:_uid|UID|uid)=([^;]+)/);
    return m ? decodeURIComponent(m[1]) : '';
  }

  let lastDownloadLog = [];

  // 资料/课件行里的“下载”入口是课程平台悬停时才动态生成的，参数也由站点自己拼。
  // 直接点它，比自己猜 downloadData 的参数可靠得多。
  const fileRowEls = new Map();

  function hoverRow(row) {
    ['mouseenter', 'mouseover', 'mousemove'].forEach((type) => {
      try {
        row.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, view: window }));
      } catch (e) {}
    });
  }

  function pickPageDownloadControl(row) {
    if (!row || !row.querySelectorAll) return null;
    let nodes = [];
    try { nodes = Array.from(row.querySelectorAll('a, span, div, li, button')); } catch (e) { return null; }
    const textOf = (el) => ((el.getAttribute('title') || '') + ' ' + (el.textContent || '')).replace(/\s+/g, ' ').trim();
    const hit = nodes.filter((el) => {
      if (el.closest('[chaoxing-injected]') || el.closest('#cx-helper-widget')) return false;
      const t = textOf(el);
      if (!/下载/.test(t) || /一键安全下载/.test(t)) return false;
      // 只要最内层的那个（外层容器文本里也含“下载”）
      return !nodes.some((c) => c !== el && el.contains(c) && /下载/.test(textOf(c)) && !/一键安全下载/.test(textOf(c)));
    });
    return hit.length ? hit[0] : null;
  }

  function tryPageDownload(row, timeoutMs) {
    return new Promise((resolve) => {
      if (!row || !row.isConnected) { resolve(null); return; }
      let done = false;
      const finish = (v) => { if (done) return; done = true; resolve(v); };
      const probe = () => {
        const ctrl = pickPageDownloadControl(row);
        if (ctrl) finish(ctrl);
      };
      hoverRow(row);
      probe();
      setTimeout(probe, 120);
      setTimeout(probe, 300);
      setTimeout(() => finish(null), timeoutMs || 500);
    });
  }

  async function pageDownloadHere(file) {
    const row = fileRowEls.get(String((file && file.id) || ''));
    if (!row) return false;
    const ctrl = await tryPageDownload(row);
    if (!ctrl) return false;
    try { ctrl.click(); } catch (e) { return false; }
    return true;
  }

  // 顶层面板点下载时，资料行在 iframe 里：把请求转给持有该行的子框架
  function askFrameToDownload(file) {
    return new Promise((resolve) => {
      let done = false;
      const finish = (v) => { if (done) return; done = true; window.removeEventListener('message', handler); resolve(v); };
      const handler = (event) => {
        const d = event.data;
        if (d && (d.type === 'CX_DOWNLOAD_RESULT' || d.type === 'CX_DOWNLOAD_TAKEN') && String(d.id) === String(file.id)) {
          finish(!!d.ok || d.type === 'CX_DOWNLOAD_TAKEN');
        }
      };
      window.addEventListener('message', handler);
      let frames = [];
      try { frames = Array.from(document.querySelectorAll('iframe')); } catch (e) {}
      frames.forEach((f) => {
        try { f.contentWindow.postMessage({ type: 'CX_DOWNLOAD_REQUEST', id: file.id, name: file.name }, '*'); } catch (e) {}
      });
      setTimeout(() => finish(false), 1300);
    });
  }

  // 由页面自己发起下载：导航请求会带上本页 Referer（cldisk 校验它），
  // 而 chrome.downloads 发起的下载不带 Referer，会直接 403
  function pageNavigateDownload(url, filename) {
    const a = document.createElement('a');
    a.href = url;
    if (filename) a.setAttribute('download', filename);
    a.target = '_blank';
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { try { a.remove(); } catch (e) {} }, 5000);
  }

  async function resolveSignedUrl(objectId) {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage({ action: 'RESOLVE_SIGNED', objectId: objectId, uid: getUid() }, (res) => {
          if (chrome.runtime.lastError || !res || !res.ok) resolve(null);
          else resolve(res);
        });
      } catch (e) { resolve(null); }
    });
  }

  async function triggerDownload(file) {
    if (!file) return;
    const cleanName = sanitizeFilename(file.name);

    // 1) 资料类：先让课程页面自己下载（用它动态生成的下载入口，地址与参数由站点拼）
    if (file.source === 'course_materials') {
      const viaPage = isTop ? await askFrameToDownload(file) : await pageDownloadHere(file);
      if (viaPage) {
        toast('已调用页面自带的下载：' + (file.name || ''));
        return;
      }
    }

    // 2) 有 objectId：后台解析签名直链，再由页面发起下载（带 Referer，cldisk 才放行）
    if (HAS_CHROME_EXT && file.objectId) {
      const signed = await resolveSignedUrl(file.objectId);
      if (signed && signed.url) {
        const name = signed.filename || cleanName;
        pageNavigateDownload(signed.url, name);
        toast('已开始下载：' + name);
        return;
      }
    }
    const urls = [];
    const push = (u) => {
      const s = ensureSecureUrl(u);
      if (s && urls.indexOf(s) < 0) urls.push(s);
    };

    push(file.resolvedUrl);
    push(file.bestUrl);
    (file.candidateUrls || []).forEach(push);

    const { courseId, classId } = getCourseParams();

    if (HAS_CHROME_EXT) {
      chrome.runtime.sendMessage({
        action: 'DOWNLOAD_FILE',
        url: urls[0],
        urls: urls,
        objectId: file.objectId || '',
        dataId: file.dataId || '',
        courseId: courseId || '',
        clazzId: classId || '',
        uid: getUid(),
        filename: cleanName
      }, (res) => {
        if (chrome.runtime.lastError) {
          directDownloadNavigate(urls[0], cleanName);
          return;
        }
        lastDownloadLog = (res && res.log) || [];
        if (res && res.success) {
          if (res.filename) file.name = res.filename;
          if (res.url && res.via === 'direct') file.resolvedUrl = res.url;
          toast('已开始下载：' + (res.filename || cleanName));
        } else {
          toast('下载失败：' + ((res && res.error) || '未知错误') + '（已自动生成诊断文件）', true);
          autoDiagnostic('dl-fail');
        }
      });
      return;
    }

    // 油猴脚本环境：优先 GM_download，失败再退回原生 a[download]
    if (typeof GM_download === 'function') {
      try {
        GM_download({
          url: urls[0],
          name: cleanName,
          onerror: () => directDownloadNavigate(urls[0], cleanName)
        });
        return;
      } catch (e) {}
    }

    directDownloadNavigate(urls[0], cleanName);
  }

  function directDownloadNavigate(url, filename) {
    const a = document.createElement('a');
    a.href = ensureSecureUrl(url);
    a.download = filename;
    a.target = '_blank';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  }

  function downloadAllFiles() {
    const files = Array.from(capturedFiles.values());
    if (files.length === 0) return;

    files.forEach((file, index) => {
      setTimeout(() => {
        triggerDownload(file);
      }, index * 800);
    });
  }

  // ===============================
  // 5. 顶层全局悬浮窗 UI（支持拖拽定位与分栏）
  // ===============================

  let activeTabName = 'files'; // 'files' or 'homework'

  function createTopWidget() {
    if (!isTop || document.getElementById('cx-helper-widget')) return;

    const widget = document.createElement('div');
    widget.id = 'cx-helper-widget';
    widget.innerHTML = `
      <div id="cx-helper-badge" title="课件与作业整理助手 (按住拖动位置，点击展开)">
        <span id="cx-badge-icon" style="font-size: 16px;">📑</span>
        <span id="cx-helper-count">0</span>
      </div>
      <div id="cx-helper-panel" style="display: none;">
        <div id="cx-helper-header">
          <div style="font-weight: bold; display: flex; align-items: center; gap: 6px;">
            <span>📚</span><span>课件助手控制台</span>
          </div>
          <div style="display: flex; gap: 6px; align-items: center;">
            <button id="cx-helper-rescan-btn" class="cx-hdr-btn" title="重新扫描当前页面">🔄 刷新</button>
            <span id="cx-helper-close" title="收起" style="cursor: pointer; font-size: 18px; line-height: 1; margin-left: 2px;">&times;</span>
          </div>
        </div>

        <!-- 标签页切换栏 -->
        <div id="cx-tabs-bar" style="display: flex; border-bottom: 1px solid #e2e8f0; background: #f8fafc;">
          <button id="cx-tab-files" class="cx-tab-btn active">📑 课件资料 (<span id="cx-tab-files-count">0</span>)</button>
          <button id="cx-tab-hw" class="cx-tab-btn">📝 作业复习 (<span id="cx-tab-hw-count">0</span>)</button>
        </div>

        <!-- 课件列表面板 -->
        <div id="cx-panel-files">
          <div style="padding: 8px 12px; background: #f1f5f9; display: flex; justify-content: space-between; align-items: center; font-size: 11px;">
            <span style="color: #64748b;">支持 PPT、PDF、Word 等全格式</span>
            <span style="display: flex; gap: 6px;">
              <button id="cx-file-diag-btn" class="cx-panel-action-btn" title="复制下载尝试记录，便于反馈失败原因">🔍 诊断</button>
              <button id="cx-helper-dlall-btn" class="cx-panel-action-btn" title="批量下载所有已捕获课件">⬇ 全部下载</button>
            </span>
          </div>
          <div id="cx-helper-list">
            <div class="cx-helper-empty">正在检测课件与文档，请进入章节或“资料”页面...</div>
          </div>
        </div>

        <!-- 作业试题复习面板 -->
        <div id="cx-panel-hw" style="display: none;">
          <div id="cx-hw-tools" style="padding: 8px 12px; background: #f1f5f9; border-bottom: 1px solid #e2e8f0; display: flex; gap: 6px; flex-wrap: wrap;">
            <button id="cx-panel-export-doc" class="cx-panel-action-btn cx-btn-blue">📄 导出 Word</button>
            <button id="cx-panel-export-html" class="cx-panel-action-btn">🌐 导出网页</button>
            <button id="cx-panel-export-md" class="cx-panel-action-btn">📋 导出 MD</button>
            <button id="cx-panel-copy-txt" class="cx-panel-action-btn">📑 复制试题</button>
            <button id="cx-panel-diag" class="cx-panel-action-btn" title="复制首题原始结构，便于反馈抓取问题">🔍 诊断</button>
          </div>
          <div id="cx-hw-list" style="max-height: 280px; overflow-y: auto; padding: 8px 12px;">
            <div class="cx-helper-empty">尚未检测到已出分作业试题，请进入作业/测验批阅详情页...</div>
          </div>
        </div>
      </div>
    `;

    const style = document.createElement('style');
    style.textContent = `
      #cx-helper-widget {
        position: fixed;
        right: 24px;
        bottom: 40px;
        z-index: 2147483647;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "PingFang SC", "Microsoft YaHei", sans-serif;
      }
      #cx-helper-badge {
        width: 48px;
        height: 48px;
        border-radius: 50%;
        background: linear-gradient(135deg, #ea580c, #f97316);
        color: #ffffff;
        display: flex;
        align-items: center;
        justify-content: center;
        box-shadow: 0 4px 12px rgba(234, 88, 12, 0.4);
        cursor: grab;
        user-select: none;
        transition: transform 0.2s, box-shadow 0.2s;
        position: relative;
      }
      #cx-helper-badge:hover {
        transform: scale(1.08);
        box-shadow: 0 6px 16px rgba(234, 88, 12, 0.55);
      }
      #cx-helper-count {
        position: absolute;
        top: -2px;
        right: -2px;
        background: #ef4444;
        color: #ffffff;
        font-size: 11px;
        font-weight: bold;
        min-width: 18px;
        height: 18px;
        line-height: 18px;
        text-align: center;
        border-radius: 9px;
        padding: 0 4px;
        border: 2px solid #ffffff;
      }
      #cx-helper-panel {
        width: 360px;
        background: #ffffff;
        border-radius: 10px;
        box-shadow: 0 8px 28px rgba(0, 0, 0, 0.16);
        border: 1px solid #e2e8f0;
        overflow: hidden;
        margin-bottom: 12px;
        animation: cxFadeIn 0.2s ease-out;
      }
      @keyframes cxFadeIn {
        from { opacity: 0; transform: translateY(10px); }
        to { opacity: 1; transform: translateY(0); }
      }
      #cx-helper-header {
        background: linear-gradient(135deg, #ea580c, #f97316);
        color: #ffffff;
        padding: 10px 14px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        font-size: 13px;
      }
      .cx-tab-btn {
        flex: 1;
        padding: 8px 10px;
        border: none;
        background: transparent;
        font-size: 12px;
        font-weight: 500;
        color: #64748b;
        cursor: pointer;
        border-bottom: 2px solid transparent;
        transition: all 0.2s;
      }
      .cx-tab-btn.active {
        color: #ea580c;
        border-bottom-color: #ea580c;
        background: #ffffff;
      }
      .cx-hdr-btn {
        background: rgba(255, 255, 255, 0.2);
        border: 1px solid rgba(255, 255, 255, 0.4);
        color: #ffffff;
        border-radius: 4px;
        padding: 2px 7px;
        font-size: 11px;
        cursor: pointer;
      }
      .cx-panel-action-btn {
        background: #ffffff;
        border: 1px solid #cbd5e1;
        color: #334155;
        border-radius: 4px;
        padding: 3px 8px;
        font-size: 11px;
        font-weight: 500;
        cursor: pointer;
      }
      .cx-panel-action-btn.cx-btn-blue {
        background: #0284c7;
        color: #ffffff;
        border-color: #0284c7;
      }
      #cx-helper-list {
        max-height: 280px;
        overflow-y: auto;
        padding: 8px 12px;
      }
      .cx-helper-empty {
        text-align: center;
        color: #94a3b8;
        font-size: 12px;
        padding: 30px 10px;
      }
      .cx-helper-item {
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 8px 0;
        border-bottom: 1px solid #f1f5f9;
        gap: 8px;
      }
      .cx-helper-info {
        flex: 1;
        min-width: 0;
      }
      .cx-helper-title {
        font-size: 12px;
        font-weight: 500;
        color: #1e293b;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      .cx-helper-meta {
        font-size: 11px;
        color: #64748b;
        margin-top: 3px;
        display: flex;
        gap: 6px;
        align-items: center;
      }
      .cx-tag {
        font-size: 10px;
        padding: 1px 4px;
        border-radius: 3px;
        font-weight: bold;
      }
      .cx-tag-ppt { background: #ffedd5; color: #c2410c; }
      .cx-tag-doc { background: #dbeafe; color: #1d4ed8; }
      .cx-tag-pdf { background: #fee2e2; color: #b91c1c; }
      .cx-tag-xls { background: #dcfce7; color: #15803d; }
      .cx-tag-other { background: #f1f5f9; color: #475569; }
      .cx-helper-actions {
        display: flex;
        gap: 4px;
        flex-shrink: 0;
      }
      .cx-helper-dl-btn, .cx-helper-copy-btn {
        padding: 3px 7px;
        font-size: 11px;
        border-radius: 3px;
        cursor: pointer;
        border: none;
      }
      .cx-helper-dl-btn {
        background: #ea580c;
        color: #ffffff;
      }
      .cx-helper-copy-btn {
        background: #f1f5f9;
        color: #475569;
        border: 1px solid #cbd5e1;
      }
    `;

    document.head.appendChild(style);
    document.body.appendChild(widget);

    const badge = widget.querySelector('#cx-helper-badge');
    const panel = widget.querySelector('#cx-helper-panel');
    const closeBtn = widget.querySelector('#cx-helper-close');
    const rescanBtn = widget.querySelector('#cx-helper-rescan-btn');
    const dlAllBtn = widget.querySelector('#cx-helper-dlall-btn');
    const fileDiagBtn = widget.querySelector('#cx-file-diag-btn');
    if (fileDiagBtn) {
      fileDiagBtn.addEventListener('click', function () {
        diagnoseHomework();
      });
    }

    const tabFiles = widget.querySelector('#cx-tab-files');
    const tabHw = widget.querySelector('#cx-tab-hw');
    const panelFiles = widget.querySelector('#cx-panel-files');
    const panelHw = widget.querySelector('#cx-panel-hw');

    tabFiles.addEventListener('click', () => {
      activeTabName = 'files';
      tabFiles.classList.add('active');
      tabHw.classList.remove('active');
      panelFiles.style.display = 'block';
      panelHw.style.display = 'none';
    });

    tabHw.addEventListener('click', () => {
      activeTabName = 'homework';
      tabHw.classList.add('active');
      tabFiles.classList.remove('active');
      panelHw.style.display = 'block';
      panelFiles.style.display = 'none';
    });

    widget.querySelector('#cx-panel-export-doc').addEventListener('click', function () {
      runExportWithFeedback('doc', this);
    });
    widget.querySelector('#cx-panel-export-html').addEventListener('click', function () {
      runExportWithFeedback('html', this);
    });
    widget.querySelector('#cx-panel-export-md').addEventListener('click', function () {
      runExportWithFeedback('md', this);
    });
    widget.querySelector('#cx-panel-copy-txt').addEventListener('click', function () {
      copyPlainText(capturedHomework.title, capturedHomework.questions, this);
    });
    widget.querySelector('#cx-panel-diag').addEventListener('click', function () {
      diagnoseHomework();
    });

    let isDragging = false;
    let startX, startY, origX, origY;

    badge.addEventListener('mousedown', (e) => {
      isDragging = false;
      startX = e.clientX;
      startY = e.clientY;
      const rect = widget.getBoundingClientRect();
      origX = rect.left;
      origY = rect.top;

      function onMouseMove(ev) {
        const dx = ev.clientX - startX;
        const dy = ev.clientY - startY;
        if (Math.abs(dx) > 3 || Math.abs(dy) > 3) {
          isDragging = true;
          widget.style.right = 'auto';
          widget.style.bottom = 'auto';
          widget.style.left = Math.max(10, Math.min(window.innerWidth - 60, origX + dx)) + 'px';
          widget.style.top = Math.max(10, Math.min(window.innerHeight - 60, origY + dy)) + 'px';
        }
      }

      function onMouseUp() {
        document.removeEventListener('mousemove', onMouseMove);
        document.removeEventListener('mouseup', onMouseUp);
      }

      document.addEventListener('mousemove', onMouseMove);
      document.addEventListener('mouseup', onMouseUp);
    });

    badge.addEventListener('click', () => {
      if (!isDragging) {
        panel.style.display = panel.style.display === 'none' ? 'block' : 'none';
      }
    });

    closeBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      panel.style.display = 'none';
    });

    rescanBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      rescanBtn.innerText = '扫描中';
      triggerFullRescan();
      setTimeout(() => { rescanBtn.innerText = '🔄 刷新'; }, 1000);
    });

    dlAllBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      downloadAllFiles();
    });

    updateWidgetBadge();
    updateWidgetList();
  }

  function updateWidgetBadge() {
    if (!isTop) return;
    const badgeCount = document.getElementById('cx-helper-count');
    const badgeIcon = document.getElementById('cx-badge-icon');
    const tabFilesCount = document.getElementById('cx-tab-files-count');
    const tabHwCount = document.getElementById('cx-tab-hw-count');

    const fileCount = capturedFiles.size;
    const hwCount = capturedHomework.questions.length;

    if (tabFilesCount) tabFilesCount.innerText = fileCount;
    if (tabHwCount) tabHwCount.innerText = hwCount;

    if (badgeCount) {
      if (hwCount > 0 && fileCount === 0) {
        badgeCount.innerText = hwCount;
        if (badgeIcon) badgeIcon.innerText = '📝';
      } else {
        badgeCount.innerText = fileCount;
        if (badgeIcon) badgeIcon.innerText = '📑';
      }
    }
  }

  function updateWidgetList() {
    if (!isTop) return;
    const listEl = document.getElementById('cx-helper-list');
    const hwListEl = document.getElementById('cx-hw-list');

    // 更新课件列表
    if (listEl) {
      if (capturedFiles.size === 0) {
        listEl.innerHTML = '<div class="cx-helper-empty">正在检测课件与文档，请进入章节或“资料”页面...</div>';
      } else {
        listEl.innerHTML = '';
        capturedFiles.forEach((file) => {
          const row = document.createElement('div');
          row.className = 'cx-helper-item';

          row.innerHTML = `
            <div class="cx-helper-info">
              <div class="cx-helper-title" title="${escapeHtml(file.name)}">${escapeHtml(file.name)}</div>
              <div class="cx-helper-meta">
                <span class="cx-tag ${file.colorClass}">${file.type}</span>
                <span>${file.fileSize || ''}</span>
              </div>
            </div>
            <div class="cx-helper-actions">
              <button class="cx-helper-copy-btn" title="复制直链">复制</button>
              <button class="cx-helper-dl-btn" title="下载此文件">下载</button>
            </div>
          `;

          row.querySelector('.cx-helper-copy-btn').addEventListener('click', function () {
            navigator.clipboard.writeText(ensureSecureUrl(file.bestUrl)).then(() => {
              this.innerText = '已复制';
              setTimeout(() => { this.innerText = '复制'; }, 1500);
            });
          });

          row.querySelector('.cx-helper-dl-btn').addEventListener('click', function () {
            this.innerText = '下载中';
            triggerDownload(file);
            setTimeout(() => { this.innerText = '下载'; }, 2000);
          });

          listEl.appendChild(row);
        });
      }
    }

    // 更新作业试题列表
    if (hwListEl) {
      const qCount = capturedHomework.questions.length;
      if (qCount === 0) {
        hwListEl.innerHTML = '<div class="cx-helper-empty">尚未检测到已出分作业试题，请进入作业/测验批阅详情页...</div>';
      } else {
        hwListEl.innerHTML = `
          <div style="font-weight: bold; font-size: 13px; color: #1e293b; margin-bottom: 6px;">
            ${escapeHtml(capturedHomework.title)} (共 ${qCount} 题)
          </div>
        `;
        capturedHomework.questions.forEach(q => {
          const item = document.createElement('div');
          item.style.cssText = 'padding: 6px 0; border-bottom: 1px solid #f1f5f9; font-size: 12px;';
          item.innerHTML = `
            <div style="font-weight: 500; color: #0f172a; margin-bottom: 3px;">
              <span class="cx-tag cx-tag-doc">${escapeHtml(q.type)}</span> ${escapeHtml(q.index)}. ${escapeHtml(q.stem)}
            </div>
            <div style="color: #64748b; font-size: 11px;">
              <span>我的答案: ${escapeHtml(q.myAnswer || '未填')}</span> &nbsp;|&nbsp;
              <span style="color: #059669; font-weight: bold;">正确答案: ${escapeHtml(q.correctAnswer || '无')}</span>
            </div>
          `;
          hwListEl.appendChild(item);
        });
      }
    }
  }

  function triggerFullRescan() {
    runFullScan();
    const iframes = document.querySelectorAll('iframe');
    iframes.forEach((iframe) => {
      try {
        iframe.contentWindow.postMessage({ type: 'CX_TRIGGER_SCAN' }, '*');
      } catch (e) {}
    });
  }

  // ===============================
  // 6. 事件监听与初始化
  // ===============================

  window.addEventListener('message', (event) => {
    if (!event.data) return;

    if (event.data.type === 'CX_PPT_CAPTURED' && isTop) {
      registerCapturedFile(event.data.file);
    } else if (event.data.type === 'CX_HOMEWORK_CAPTURED' && isTop) {
      capturedHomework = event.data.homework;
      updateWidgetBadge();
      updateWidgetList();
      syncToStorage();
    } else if (event.data.type === 'CX_DOWNLOAD_REQUEST' && !isTop) {
      const id = event.data.id;
      if (!fileRowEls.has(String(id))) return;
      pageDownloadHere({ id: id }).then((ok) => {
        try { window.top.postMessage({ type: 'CX_DOWNLOAD_RESULT', id: id, ok: !!ok }, '*'); } catch (e) {}
      });
    } else if (event.data.type === 'CX_TRIGGER_SCAN') {
      runFullScan();
    } else if (event.data.type === 'CX_DIAG_REQUEST') {
      try {
        event.source.postMessage({ type: 'CX_DIAG_RESPONSE', info: buildDiagnosticPayload(true) }, '*');
      } catch (e) {}
    }
  });

  if (typeof chrome !== 'undefined' && chrome.runtime && chrome.runtime.onMessage) {
    chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
      if (request.action === 'GET_FILES') {
        sendResponse({
          files: Array.from(capturedFiles.values()),
          count: capturedFiles.size
        });
      } else if (request.action === 'GET_HOMEWORK') {
        sendResponse({
          homework: capturedHomework,
          count: capturedHomework.questions.length
        });
      } else if (request.action === 'TRIGGER_RESCAN') {
        triggerFullRescan();
        sendResponse({ status: 'ok' });
      } else if (request.action === 'DOWNLOAD_FILE_IN_PAGE') {
        const target = { id: request.fileId, name: request.name };
        (isTop ? askFrameToDownload(target) : pageDownloadHere(target))
          .then((ok) => sendResponse({ ok: !!ok }))
          .catch(() => sendResponse({ ok: false }));
        return true;
      } else if (request.action === 'EXPORT_HOMEWORK') {
        exportHomework(request.format || 'doc')
          .then((res) => sendResponse(res))
          .catch((e) => sendResponse({ ok: false, error: String(e && e.message ? e.message : e) }));
        return true;
      } else if (request.action === 'DIAGNOSE_HOMEWORK') {
        sendResponse({ ok: true, info: diagnoseHomework() });
        return true;
      }
      return true;
    });
  }

  if (isTop) {
    if (document.body) createTopWidget();
    else document.addEventListener('DOMContentLoaded', createTopWidget);
  }

  let observerTimeout = null;
  const observer = new MutationObserver(() => {
    if (observerTimeout) clearTimeout(observerTimeout);
    observerTimeout = setTimeout(() => {
      runFullScan();
    }, 400);
  });

  if (document.body) {
    observer.observe(document.body, { childList: true, subtree: true });
  }

  runFullScan();
  setTimeout(runFullScan, 800);
  setTimeout(runFullScan, 2000);

  // 调试/自测钩子：仅在页面显式设置 __CX_TEST__ 时暴露（扩展隔离环境下页面无法访问）
  if (window.__CX_TEST__) {
    window.__CX_DEBUG__ = {
      getHomework: () => capturedHomework,
      getFiles: () => Array.from(capturedFiles.values()),
      buildDocHtml: buildDocHtml,
      buildMhtmlDocument: buildMhtmlDocument,
      buildMarkdown: buildMarkdown,
      prepareImages: prepareImages,
      exportHomework: exportHomework,
      download: (id) => triggerDownload(capturedFiles.get(id) || { id: id }),
      diagnose: diagnoseHomework,
      scan: runFullScan
    };
  }
})();
