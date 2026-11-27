document.addEventListener('DOMContentLoaded', () => {
  const fileListEl = document.getElementById('file-list');
  const hwListEl = document.getElementById('hw-list');
  const countEl = document.getElementById('item-count');
  const tabCountFiles = document.getElementById('tab-count-files');
  const tabCountHw = document.getElementById('tab-count-hw');
  const rescanBtn = document.getElementById('rescan-btn');
  const dlAllBtn = document.getElementById('dl-all-btn');

  const tabBtnFiles = document.getElementById('tab-btn-files');
  const tabBtnHw = document.getElementById('tab-btn-hw');
  const viewFiles = document.getElementById('view-files');
  const viewHw = document.getElementById('view-hw');

  const hwExportDoc = document.getElementById('hw-export-doc');
  const hwExportMd = document.getElementById('hw-export-md');
  const hwCopyAll = document.getElementById('hw-copy-all');
  const hwExportHtml = document.getElementById('hw-export-html');

  let currentTab = null;
  let currentFiles = [];
  let currentHomework = { title: '', questions: [] };

  // 版本号跟着 manifest 走，避免页脚显示的版本过期
  try {
    const verEl = document.getElementById('popup-ver');
    const mv = chrome.runtime.getManifest().version;
    if (verEl && mv) verEl.textContent = 'v' + mv;
  } catch (e) {}

  function ensureSecureUrl(url) {
    if (!url) return '';
    return url.replace(/^http:\/\//i, 'https://');
  }

  function sanitizeFilename(name, defaultExt) {
    if (!name) return '课件' + (defaultExt || '');
    let clean = name.replace(/[\\/:*?"<>|]/g, '_').trim();
    if (defaultExt && !/\.(pptx?|pdf|docx?|xlsx?|zip|rar|mp4)$/i.test(clean)) {
      clean += defaultExt;
    }
    return clean;
  }

  function escapeHtml(str) {
    if (!str) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // 选项卡切换
  tabBtnFiles.addEventListener('click', () => {
    tabBtnFiles.classList.add('active');
    tabBtnHw.classList.remove('active');
    viewFiles.classList.remove('hidden');
    viewHw.classList.add('hidden');
  });

  tabBtnHw.addEventListener('click', () => {
    tabBtnHw.classList.add('active');
    tabBtnFiles.classList.remove('active');
    viewHw.classList.remove('hidden');
    viewFiles.classList.add('hidden');
  });

  // 获取当前活动标签页
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    if (!tabs || tabs.length === 0) return;
    currentTab = tabs[0];
    fetchDataFromPage();
  });

  function fetchDataFromPage() {
    if (!currentTab) return;

    // 获取课件文件
    chrome.tabs.sendMessage(currentTab.id, { action: 'GET_FILES' }, (res) => {
      if (!chrome.runtime.lastError && res && res.files) {
        currentFiles = res.files;
        renderFileList(res.files);
      } else {
        fallbackFromStorageFiles();
      }
    });

    // 获取作业题目
    chrome.tabs.sendMessage(currentTab.id, { action: 'GET_HOMEWORK' }, (res) => {
      if (!chrome.runtime.lastError && res && res.homework) {
        currentHomework = res.homework;
        renderHomework(res.homework);
      } else {
        fallbackFromStorageHomework();
      }
    });
  }

  function fallbackFromStorageFiles() {
    chrome.storage.local.get(['cx_captured_files'], (data) => {
      if (data && data.cx_captured_files && data.cx_captured_files.length > 0) {
        currentFiles = data.cx_captured_files;
        renderFileList(data.cx_captured_files);
      }
    });
  }

  function fallbackFromStorageHomework() {
    chrome.storage.local.get(['cx_captured_homework'], (data) => {
      if (data && data.cx_captured_homework && data.cx_captured_homework.questions) {
        currentHomework = data.cx_captured_homework;
        renderHomework(data.cx_captured_homework);
      }
    });
  }

  // 先让页面自己下载（资料行的下载入口由站点动态生成，参数最准），不行再走后台抓取
  function downloadFile(file, onDone) {
    const fallback = () => {
      chrome.runtime.sendMessage({
        action: 'DOWNLOAD_FILE',
        url: ensureSecureUrl(file.bestUrl),
        urls: [ensureSecureUrl(file.bestUrl)].concat(file.candidateUrls || []),
        objectId: file.objectId || '',
        dataId: file.dataId || '',
        filename: sanitizeFilename(file.name)
      }, (res) => { if (onDone) onDone(res); });
    };
    if (!currentTab) { fallback(); return; }
    chrome.tabs.sendMessage(currentTab.id, { action: 'DOWNLOAD_FILE_IN_PAGE', fileId: file.id, name: file.name }, (res) => {
      if (chrome.runtime.lastError || !res || !res.ok) fallback();
      else if (onDone) onDone({ success: true, via: 'page' });
    });
  }

  function renderFileList(files) {
    const count = files ? files.length : 0;
    countEl.textContent = count;
    tabCountFiles.textContent = count;

    if (!files || files.length === 0) {
      fileListEl.innerHTML = `
        <li class="empty-state">
          <div class="empty-icon">🔍</div>
          <div class="empty-tip">尚未检测到课件。<br>请进入章节或“资料”页面后点击刷新。</div>
        </li>
      `;
      return;
    }

    fileListEl.innerHTML = '';
    files.forEach((file) => {
      const li = document.createElement('li');
      li.className = 'file-item';

      let tagClass = 'tag-other';
      const t = (file.type || '').toUpperCase();
      if (t.includes('PPT')) tagClass = 'tag-ppt';
      else if (t.includes('DOC') || t.includes('WPS')) tagClass = 'tag-doc';
      else if (t.includes('PDF')) tagClass = 'tag-pdf';
      else if (t.includes('XLS')) tagClass = 'tag-xls';

      li.innerHTML = `
        <div class="file-details">
          <div class="file-name" title="${escapeHtml(file.name)}">${escapeHtml(file.name)}</div>
          <div class="file-meta">
            <span class="tag ${tagClass}">${file.type}</span>
            <span>${file.fileSize || ''}</span>
          </div>
        </div>
        <div class="btn-group">
          <button class="btn btn-copy" title="复制链接">复制</button>
          <button class="btn btn-download" title="安全下载">下载</button>
        </div>
      `;

      li.querySelector('.btn-copy').addEventListener('click', function () {
        navigator.clipboard.writeText(ensureSecureUrl(file.bestUrl)).then(() => {
          this.textContent = '已复制';
          setTimeout(() => { this.textContent = '复制'; }, 1500);
        });
      });

      li.querySelector('.btn-download').addEventListener('click', function () {
        this.textContent = '下载中';
        downloadFile(file, (res) => {
          if (res && res.success === false) alert('下载失败：' + (res.error || '未知错误'));
        });
        setTimeout(() => { this.textContent = '下载'; }, 2000);
      });

      fileListEl.appendChild(li);
    });
  }

  function renderHomework(hw) {
    const questions = hw ? (hw.questions || []) : [];
    tabCountHw.textContent = questions.length;

    // 如果捕获到作业题目且没有课件，自动切换到作业选项卡
    if (questions.length > 0 && currentFiles.length === 0) {
      tabBtnHw.click();
    }

    if (questions.length === 0) {
      hwListEl.innerHTML = `
        <li class="empty-state">
          <div class="empty-icon">📝</div>
          <div class="empty-tip">尚未检测到已出分作业试题。<br>请打开已出分的作业批阅详情页。</div>
        </li>
      `;
      return;
    }

    hwListEl.innerHTML = '';
    questions.forEach((q) => {
      const li = document.createElement('li');
      li.className = 'hw-item';
      li.innerHTML = `
        <div class="hw-item-title">
          <span class="tag tag-doc">${escapeHtml(q.type)}</span>
          <span>${escapeHtml(q.index)}. ${escapeHtml(q.stem)}</span>
        </div>
        <div class="hw-item-ans">
          <span>我的答案: ${escapeHtml(q.myAnswer || '未作答')}</span> &nbsp;|&nbsp;
          <span class="hw-right-ans">正确答案: ${escapeHtml(q.correctAnswer || '（系统未公布）')}</span>
        </div>
      `;
      hwListEl.appendChild(li);
    });
  }

  // 作业导出动作（统一交给页面里的 content script 处理：能拿到完整 DOM 与图片）
  function exportFromPage(format, btn) {
    if (!currentTab) {
      alert('请先打开作业页面');
      return;
    }
    const orig = btn ? btn.textContent : '';
    if (btn) btn.textContent = '导出中…';
    chrome.tabs.sendMessage(currentTab.id, { action: 'EXPORT_HOMEWORK', format: format }, (res) => {
      const failed = !!chrome.runtime.lastError || !res || !res.ok;
      if (btn) {
        btn.textContent = failed ? '✖ 导出失败' : '✔ 已导出';
        setTimeout(() => { btn.textContent = orig; }, 2200);
      }
      if (failed && res && res.error) alert('导出失败：' + res.error);
    });
  }

  hwExportDoc.addEventListener('click', function () { exportFromPage('doc', this); });
  if (hwExportHtml) hwExportHtml.addEventListener('click', function () { exportFromPage('html', this); });
  hwExportMd.addEventListener('click', function () { exportFromPage('md', this); });
  hwCopyAll.addEventListener('click', function () { exportFromPage('txt', this); });

  // 刷新与批量下载
  rescanBtn.addEventListener('click', () => {
    rescanBtn.textContent = '扫描中';
    if (currentTab) {
      chrome.tabs.sendMessage(currentTab.id, { action: 'TRIGGER_RESCAN' }, () => {
        setTimeout(fetchDataFromPage, 800);
      });
    }
    setTimeout(() => { rescanBtn.textContent = '🔄 刷新'; }, 1000);
  });

  dlAllBtn.addEventListener('click', () => {
    if (!currentFiles || currentFiles.length === 0) return;
    currentFiles.forEach((file, index) => {
      setTimeout(() => {
        downloadFile(file);
      }, index * 800);
    });
  });
});
