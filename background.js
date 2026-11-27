/**
 * background.js - Chrome Extension Service Worker (v1.5.0)
 * 核心机制：
 * 1. 动态注入 declarativeNetRequest 规则，为 cldisk.com / pan-yz.chaoxing.com 下载请求补 Referer，解决 403
 * 2. 课件下载：多候选地址依次尝试 + 响应体校验（识别“无效的参数”等错误页），不再把错误页存成 .htm/.ppt
 * 3. 作业复习导出：FETCH_IMAGE 代为取图（扩展上下文不受 CORS 限制），供导出文档内嵌图片
 */

const CHX_REFERER = 'https://mooc1.chaoxing.com/';

function setupRefererRules() {
  const rules = [
    {
      id: 1,
      priority: 1,
      action: {
        type: 'modifyHeaders',
        requestHeaders: [
          { header: 'Referer', operation: 'set', value: CHX_REFERER },
          { header: 'Origin', operation: 'set', value: 'https://mooc1.chaoxing.com' }
        ]
      },
      condition: {
        urlFilter: '||cldisk.com',
        resourceTypes: [
          'main_frame', 'sub_frame', 'stylesheet', 'script', 'image', 'font',
          'object', 'xmlhttprequest', 'ping', 'csp_report', 'media', 'websocket', 'other'
        ]
      }
    },
    {
      id: 2,
      priority: 1,
      action: {
        type: 'modifyHeaders',
        requestHeaders: [
          { header: 'Referer', operation: 'set', value: CHX_REFERER },
          { header: 'Origin', operation: 'set', value: 'https://mooc1.chaoxing.com' }
        ]
      },
      condition: {
        urlFilter: '||pan-yz.chaoxing.com',
        resourceTypes: [
          'main_frame', 'sub_frame', 'stylesheet', 'script', 'image', 'font',
          'object', 'xmlhttprequest', 'ping', 'csp_report', 'media', 'websocket', 'other'
        ]
      }
    },
    {
      // ananas/status 与资料下载接口会校验来源，后台 fetch 默认不带 Referer，
      // 少了它可能直接返回“无效的参数”或 403
      id: 3,
      priority: 2,
      action: {
        type: 'modifyHeaders',
        requestHeaders: [
          { header: 'Referer', operation: 'set', value: CHX_REFERER },
          { header: 'Origin', operation: 'set', value: 'https://mooc1.chaoxing.com' }
        ]
      },
      condition: {
        urlFilter: '||chaoxing.com/ananas/status',
        resourceTypes: ['xmlhttprequest', 'other', 'main_frame', 'sub_frame']
      }
    },
    {
      id: 4,
      priority: 2,
      action: {
        type: 'modifyHeaders',
        requestHeaders: [
          { header: 'Referer', operation: 'set', value: CHX_REFERER },
          { header: 'Origin', operation: 'set', value: 'https://mooc1.chaoxing.com' }
        ]
      },
      condition: {
        urlFilter: '||chaoxing.com/coursedata/downloadData',
        resourceTypes: ['xmlhttprequest', 'other', 'main_frame', 'sub_frame']
      }
    }
  ];

  chrome.declarativeNetRequest.updateDynamicRules({
    removeRuleIds: [1, 2, 3, 4],
    addRules: rules
  }, () => {
    if (chrome.runtime.lastError) {
      console.warn('[课件助手] DNR 规则设置警告:', chrome.runtime.lastError.message);
    }
  });
}

chrome.runtime.onInstalled.addListener(() => setupRefererRules());
chrome.runtime.onStartup.addListener(() => setupRefererRules());
setupRefererRules();

// ===============================
// 工具
// ===============================

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

async function blobToDataUrl(blob) {
  const buf = await blob.arrayBuffer();
  return 'data:' + (blob.type || 'application/octet-stream') + ';base64,' + arrayBufferToBase64(buf);
}

// 判断响应体是不是“无效的参数 / 没有权限 / 登录页”之类的错误页
async function detectErrorBody(blob) {
  try {
    const type = (blob && blob.type ? blob.type : '').toLowerCase();
    const isTexty = !type || type.indexOf('text') >= 0 || type.indexOf('json') >= 0 || type.indexOf('xml') >= 0;
    const head = await blob.slice(0, 2048).arrayBuffer();
    const bytes = new Uint8Array(head);
    const text = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
    const keyword = /无效的参数|参数错误|没有权限|无法下载|请先登录|登录超时|未登录|文件不存在|not\s*found|forbidden|403\s/i;

    // 文本型响应里出现明确错误关键字，一律判为错误页
    if (keyword.test(text) && (isTexty || blob.size < 4096)) {
      return text.replace(/\s+/g, ' ').trim().slice(0, 80) || '服务端返回错误';
    }

    // HTML / JSON 响应基本不可能是一份课件
    const firstChar = text.trimStart().charAt(0);
    if (isTexty && (firstChar === '<' || firstChar === '{') && blob.size < 4 * 1024 * 1024) {
      return text.replace(/\s+/g, ' ').trim().slice(0, 80) || '服务端返回网页而不是文件';
    }

    return '';
  } catch (e) {
    return '';
  }
}

function guessExtFromBlob(blob) {
  const type = (blob && blob.type) || '';
  const map = {
    'application/pdf': '.pdf',
    'application/msword': '.doc',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
    'application/vnd.ms-powerpoint': '.ppt',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': '.pptx',
    'application/vnd.ms-excel': '.xls',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
    'application/zip': '.zip',
    'application/x-rar-compressed': '.rar',
    'video/mp4': '.mp4'
  };
  if (map[type]) return map[type];
  return '';
}

async function sniffZipExt(blob) {
  try {
    const head = await blob.slice(0, 200 * 1024).arrayBuffer();
    const bytes = new Uint8Array(head);
    if (!(bytes[0] === 0x50 && bytes[1] === 0x4B)) return '';
    const text = new TextDecoder('latin1').decode(bytes);
    if (text.indexOf('ppt/presentation.xml') >= 0) return '.pptx';
    if (text.indexOf('word/document.xml') >= 0) return '.docx';
    if (text.indexOf('xl/workbook.xml') >= 0) return '.xlsx';
    return '.zip';
  } catch (e) {
    return '';
  }
}

async function ensureFilename(filename, blob) {
  let name = String(filename || '课件').replace(/[\\/:*?"<>|]/g, '_').trim();
  if (!name) name = '课件';
  if (/\.(pptx?|docx?|wps|wpt|dotx?|pdf|xlsx?|xls|et|zip|rar|7z|mp4|mp3)$/i.test(name)) return name;
  const fromZip = await sniffZipExt(blob);
  const ext = fromZip || guessExtFromBlob(blob) || '.bin';
  return name + ext;
}

function downloadOne(options) {
  return new Promise((resolve, reject) => {
    chrome.downloads.download(options, (downloadId) => {
      if (chrome.runtime.lastError) reject(new Error(chrome.runtime.lastError.message));
      else resolve(downloadId);
    });
  });
}

// 等下载结果：签名直链只能请求一次，所以必须由浏览器下载、再回读状态，
// 不能先 fetch 一遍再交给下载器（第二次会 403 / 没有权限）
function waitDownload(id, timeoutMs) {
  return new Promise((resolve) => {
    const started = Date.now();
    const tick = () => {
      chrome.downloads.search({ id }, (items) => {
        const item = items && items[0];
        if (!item) { resolve(null); return; }
        if (item.state === 'complete' || item.state === 'interrupted') { resolve(item); return; }
        if (Date.now() - started > (timeoutMs || 4000)) { resolve(item); return; }
        setTimeout(tick, 300);
      });
    };
    setTimeout(tick, 150);
  });
}

function describeDownloadError(item) {
  const map = {
    SERVER_FORBIDDEN: '没有权限（403），该课程可能未开放下载',
    SERVER_UNAUTHORIZED: '登录状态无效（401）',
    SERVER_BAD_CONTENT: '服务端返回内容异常',
    SERVER_FAILED: '服务端错误',
    NETWORK_FAILED: '网络请求失败',
    NETWORK_TIMEOUT: '网络超时',
    USER_CANCELED: '下载被取消'
  };
  const err = (item && item.error) || '';
  return map[err] || (err ? String(err) : '下载失败');
}

// 名字没有扩展名时，从地址里补
function finalizeName(name, url) {
  let n = String(name || '').replace(/[\\/:*?"<>|]/g, '_').trim() || '课件';
  const re = /\.(pptx?|docx?|wps|wpt|dotx?|pdf|xlsx?|xls|et|zip|rar|7z|mp4|mp3)$/i;
  if (!re.test(n)) {
    const m = String(url || '').match(/\.(pptx?|docx?|wps|wpt|dotx?|pdf|xlsx?|xls|et|zip|rar|7z|mp4|mp3)(?:$|\?)/i);
    if (m) n += '.' + m[1].toLowerCase();
  }
  return n;
}

async function downloadViaBrowser(url, filename) {
  const id = await downloadOne({ url, filename, conflictAction: 'uniquify', saveAs: false });
  const item = await waitDownload(id, 4000);
  if (!item) return { ok: true, downloadId: id, inProgress: true };
  if (item.state === 'interrupted') {
    const error = describeDownloadError(item);
    try { chrome.downloads.erase({ id }); } catch (e) {} // 失败的条目清出下载列表，免得留一堆红叉
    return { ok: false, downloadId: id, error: error };
  }
  if (item.state === 'complete') {
    const mime = String(item.mime || '').toLowerCase();
    const size = item.fileSize || item.bytesReceived || 0;
    // 小体积 html/json 基本就是“无效的参数”之类的错误页
    if ((mime.indexOf('text/html') >= 0 || mime.indexOf('json') >= 0) && size < 300 * 1024) {
      try { chrome.downloads.removeFile(id); } catch (e) {}
      try { chrome.downloads.erase({ id }); } catch (e) {}
      return { ok: false, downloadId: id, error: '服务端返回的是错误页' };
    }
    return { ok: true, downloadId: id, size: size };
  }
  return { ok: true, downloadId: id, inProgress: true };
}

// ===============================
// 课件下载（解析签名直链 + 多候选 + 校验）
// ===============================

function shortUrl(u) {
  const s = String(u || '');
  return s.length > 150 ? s.slice(0, 150) + '…' : s;
}

// ananas/status 会返回带 at_/token 签名的真实下载地址。
// 直接拼 d0.cldisk.com/download/{objectId} 会 403 或“无效的参数”。
async function resolveStatus(objectId, uid) {
  if (!objectId) return null;
  const k = uid ? '&k=' + encodeURIComponent(uid) : '';
  const candidates = [
    'https://mooc1.chaoxing.com/ananas/status/' + objectId + '?flag=normal' + k + '&_dc=' + Date.now(),
    'https://mooc1.chaoxing.com/ananas/status/' + objectId + '?_dc=' + Date.now() + k
  ];

  for (const url of candidates) {
    try {
      const res = await fetch(url, { credentials: 'include' });
      if (!res.ok) continue;
      const text = await res.text();
      const body = (text || '').trim();
      if (!body || body.charAt(0) !== '{') continue;
      let data = null;
      try { data = JSON.parse(body); } catch (e) { continue; }
      if (!data) continue;
      const download = data.download || data.downpath || data.pdf || data.preview || '';
      if (!download) continue;
      return {
        url: String(download).replace(/^http:\/\//i, 'https://'),
        filename: data.filename || data.name || '',
        size: data.filesize || data.length || 0
      };
    } catch (e) {}
  }
  return null;
}

async function handleDownload(request, sendResponse) {
  const log = [];
  const list = [];
  const push = (u) => {
    if (!u) return;
    const s = String(u).replace(/^http:\/\//i, 'https://');
    if (s && list.indexOf(s) < 0) list.push(s);
  };

  (request.urls || []).forEach(push);
  push(request.url);
  push(request.resolvedUrl);

  if (!list.length && !request.objectId && !request.dataId) {
    sendResponse({ success: false, error: '下载地址为空', log: log });
    return;
  }

  let lastError = '';

  // 1) 先用 ananas/status 换签名直链，直接交给浏览器下载（同一条地址只请求一次）
  if (request.objectId) {
    const info = await resolveStatus(request.objectId, request.uid);
    log.push({
      step: 'ananas/status',
      objectId: request.objectId,
      ok: !!info,
      filename: info ? info.filename : '',
      size: info ? info.size : 0
    });
    if (info) {
      if (info.filename) request.filename = info.filename;
      const name = finalizeName(request.filename, info.url);
      try {
        const r = await downloadViaBrowser(info.url, name);
        log.push({ url: shortUrl(info.url), via: 'signed', ok: r.ok, error: r.error || '' });
        if (r.ok) {
          sendResponse({ success: true, downloadId: r.downloadId, via: 'signed', filename: name, url: info.url, log: log });
          return;
        }
        lastError = r.error;
      } catch (e) {
        lastError = (e && e.message) || '下载失败';
        log.push({ url: shortUrl(info.url), via: 'signed', error: lastError });
      }
    }
  }

  // 2) 再依次试页面自带的 / 拼接出来的候选地址
  for (const url of list) {
    const name = finalizeName(request.filename, url);
    try {
      const r = await downloadViaBrowser(url, name);
      log.push({ url: shortUrl(url), via: 'browser', ok: r.ok, error: r.error || '' });
      if (r.ok) {
        sendResponse({ success: true, downloadId: r.downloadId, via: 'browser', filename: name, url: url, log: log });
        return;
      }
      lastError = r.error;
    } catch (e) {
      lastError = (e && e.message) || '网络请求失败';
      log.push({ url: shortUrl(url), error: lastError });
    }
  }

  sendResponse({ success: false, error: lastError || '所有候选下载地址均失败', log: log });
}

// ===============================
// 图片代取（绕开页面 CORS，供导出文档内嵌）
// ===============================

async function handleFetchImage(request) {
  const url = request.url || '';
  if (!url) return { ok: false };
  if (/^data:/i.test(url)) return { ok: true, dataUrl: url };

  const secureUrl = url.replace(/^http:\/\//i, 'https://');
  try {
    const res = await fetch(secureUrl, { credentials: 'include', redirect: 'follow' });
    if (!res.ok) return { ok: false, error: 'HTTP ' + res.status };
    const blob = await res.blob();
    if (!blob.size) return { ok: false, error: 'empty' };
    if (blob.size > 12 * 1024 * 1024) return { ok: false, error: 'too large' };
    const type = blob.type || '';
    if (type && type.indexOf('image/') !== 0 && type.indexOf('octet-stream') < 0) {
      return { ok: false, error: 'not image: ' + type };
    }
    const dataUrl = await blobToDataUrl(blob);
    return { ok: true, dataUrl: dataUrl };
  } catch (e) {
    return { ok: false, error: (e && e.message) || 'fetch failed' };
  }
}

chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (!request || !request.action) return;

  if (request.action === 'DOWNLOAD_FILE') {
    handleDownload(request, sendResponse);
    return true;
  }

  // 只解析签名直链，实际下载交给页面发起（浏览器下载请求不带 Referer，cldisk 会 403）
  if (request.action === 'RESOLVE_SIGNED') {
    resolveStatus(request.objectId, request.uid)
      .then((info) => {
        if (!info) sendResponse({ ok: false });
        else sendResponse({ ok: true, url: info.url, filename: info.filename, size: info.size });
      })
      .catch(() => sendResponse({ ok: false }));
    return true;
  }

  if (request.action === 'FETCH_IMAGE') {
    handleFetchImage(request).then(sendResponse).catch(() => sendResponse({ ok: false }));
    return true;
  }
});
