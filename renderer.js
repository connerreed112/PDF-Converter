/**
 * Renderer – handles the UI logic for drag-and-drop, file queue,
 * settings, progress, and results display.
 */

// ── State ─────────────────────────────────────────────────────
let fileQueue = [];          // Array of { path, name, ext, size }
let settings  = {};
let outputPath = null;
let removeProgressListener = null;

// ── DOM refs ──────────────────────────────────────────────────
const $dropZone       = document.getElementById('drop-zone');
const $fileSection    = document.getElementById('file-queue-section');
const $fileList       = document.getElementById('file-list');
const $progressSec    = document.getElementById('progress-section');
const $resultsSec     = document.getElementById('results-section');
const $progressBar    = document.getElementById('progress-bar');
const $progressStatus = document.getElementById('progress-status');
const $logOutput      = document.getElementById('log-output');
const $settingsModal  = document.getElementById('settings-modal');
const $apiKeyInput    = document.getElementById('input-api-key');
const $modelSelect    = document.getElementById('select-model');
const $batchSelect    = document.getElementById('input-batch-size');
const $thresholdSelect = document.getElementById('input-confidence-threshold');

// ── Init ──────────────────────────────────────────────────────
(async () => {
  settings = await window.api.getSettings();
  if (settings.apiKey) $apiKeyInput.value = settings.apiKey;
  if (settings.model) $modelSelect.value = settings.model;
  if (settings.batchSize) $batchSelect.value = String(settings.batchSize);
  if (settings.confidenceThreshold) $thresholdSelect.value = String(settings.confidenceThreshold);

  // Show warning if no API key
  if (!settings.apiKey) showApiKeyWarning();
})();

function showApiKeyWarning() {
  if (document.getElementById('api-warning')) return;
  const banner = document.createElement('div');
  banner.id = 'api-warning';
  banner.className = 'warning-banner';
  banner.innerHTML = `
    <svg viewBox="0 0 24 24" width="18" height="18" style="flex-shrink:0">
      <path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"
            fill="none" stroke="currentColor" stroke-width="2"/>
      <line x1="12" y1="9" x2="12" y2="13" stroke="currentColor" stroke-width="2"/>
      <line x1="12" y1="17" x2="12.01" y2="17" stroke="currentColor" stroke-width="2"/>
    </svg>
    <span>No API key configured. <a id="link-open-settings">Open Settings</a> to add your Anthropic API key.</span>
  `;
  document.querySelector('main').prepend(banner);
  document.getElementById('link-open-settings').addEventListener('click', openSettings);
}

// ── Drag & Drop ───────────────────────────────────────────────
const validExts = new Set(['pdf', 'docx']);

function getExtension(name) {
  return (name.split('.').pop() || '').toLowerCase();
}

function formatSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / 1048576).toFixed(1) + ' MB';
}

$dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  e.stopPropagation();
  $dropZone.classList.add('drag-over');
});
$dropZone.addEventListener('dragleave', (e) => {
  e.preventDefault();
  $dropZone.classList.remove('drag-over');
});
$dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  e.stopPropagation();
  $dropZone.classList.remove('drag-over');
  const files = Array.from(e.dataTransfer.files);
  addFiles(files);
});
$dropZone.addEventListener('click', browseFiles);

document.getElementById('btn-browse').addEventListener('click', (e) => {
  e.stopPropagation();
  browseFiles();
});

async function browseFiles() {
  const paths = await window.api.selectFiles();
  if (paths.length) {
    const files = paths.map(p => ({
      path: p,
      name: p.split(/[\\/]/).pop(),
      ext: getExtension(p),
      size: 0, // size not available from dialog
    }));
    addFilesFromPaths(files);
  }
}

function addFiles(fileObjects) {
  for (const f of fileObjects) {
    const ext = getExtension(f.name);
    if (!validExts.has(ext)) continue;
    if (fileQueue.some(q => q.path === f.path)) continue;
    fileQueue.push({ path: f.path, name: f.name, ext, size: f.size });
  }
  renderFileList();
}

function addFilesFromPaths(fileObjects) {
  for (const f of fileObjects) {
    if (!validExts.has(f.ext)) continue;
    if (fileQueue.some(q => q.path === f.path)) continue;
    fileQueue.push(f);
  }
  renderFileList();
}

function renderFileList() {
  if (fileQueue.length === 0) {
    $fileSection.classList.add('hidden');
    $dropZone.classList.remove('hidden');
    return;
  }
  $dropZone.classList.add('hidden');
  $fileSection.classList.remove('hidden');

  $fileList.innerHTML = '';
  fileQueue.forEach((f, i) => {
    const li = document.createElement('li');
    li.className = 'file-item';
    li.innerHTML = `
      <div class="file-item-name">
        <span class="file-badge ${f.ext}">${f.ext}</span>
        <span title="${f.path}">${f.name}</span>
      </div>
      <div style="display:flex;align-items:center;">
        ${f.size ? `<span class="file-item-size">${formatSize(f.size)}</span>` : ''}
        <button class="icon-btn btn-remove-file" data-index="${i}" title="Remove">
          <svg viewBox="0 0 24 24" width="16" height="16">
            <line x1="18" y1="6" x2="6" y2="18" stroke="currentColor" stroke-width="2" stroke-linecap="round"/>
            <line x1="6" y1="6" x2="18" y2="18" stroke="currentColor" stroke-width="2" stroke-linecap="round"/>
          </svg>
        </button>
      </div>
    `;
    $fileList.appendChild(li);
  });

  // Attach remove handlers
  document.querySelectorAll('.btn-remove-file').forEach(btn => {
    btn.addEventListener('click', (e) => {
      const idx = parseInt(e.currentTarget.dataset.index);
      fileQueue.splice(idx, 1);
      renderFileList();
    });
  });
}

// ── Queue actions ─────────────────────────────────────────────
document.getElementById('btn-clear-queue').addEventListener('click', () => {
  fileQueue = [];
  renderFileList();
});

document.getElementById('btn-add-more').addEventListener('click', browseFiles);

// ── Convert ───────────────────────────────────────────────────
document.getElementById('btn-convert').addEventListener('click', startConversion);

async function startConversion() {
  // Validate API key
  settings = await window.api.getSettings();
  if (!settings.apiKey) {
    openSettings();
    return;
  }

  // Get output path
  outputPath = await window.api.selectOutputPath();
  if (!outputPath) return;

  // Show progress
  $fileSection.classList.add('hidden');
  $resultsSec.classList.add('hidden');
  $progressSec.classList.remove('hidden');
  $progressBar.style.width = '0%';
  $progressStatus.textContent = 'Starting conversion...';
  $logOutput.textContent = '';

  appendLog('info', `Starting conversion of ${fileQueue.length} file(s)...`);
  appendLog('info', `Model: ${settings.model || 'claude-sonnet-4-20250514'}`);
  appendLog('info', `Batch size: ${settings.batchSize || 5} pages per API call`);

  // Listen for progress
  removeProgressListener = window.api.onProgress((data) => {
    if (data.percent !== undefined) {
      $progressBar.style.width = data.percent + '%';
    }
    if (data.status) {
      $progressStatus.textContent = data.status;
    }
    if (data.log) {
      appendLog(data.logType || 'info', data.log);
    }
  });

  // Process
  const result = await window.api.processFiles({
    filePaths: fileQueue.map(f => f.path),
    outputPath,
    apiKey: settings.apiKey,
    options: {
      model: settings.model || 'claude-sonnet-4-20250514',
      batchSize: parseInt(settings.batchSize || '5'),
      confidenceThreshold: parseFloat(settings.confidenceThreshold || '0.8'),
    },
  });

  // Cleanup listener
  if (removeProgressListener) removeProgressListener();

  if (result.success) {
    showResults(result);
  } else {
    appendLog('error', `Error: ${result.error}`);
    $progressStatus.textContent = 'Conversion failed.';
  }
}

function appendLog(type, text) {
  const span = document.createElement('span');
  span.className = `log-line-${type}`;
  span.textContent = text + '\n';
  $logOutput.appendChild(span);
  // Auto-scroll
  $logOutput.parentElement.scrollTop = $logOutput.parentElement.scrollHeight;
}

// ── Results ───────────────────────────────────────────────────
function showResults(result) {
  $progressSec.classList.add('hidden');
  $resultsSec.classList.remove('hidden');

  const summary = document.getElementById('results-summary');
  const parts = [];
  if (result.totalRecords) parts.push(`${result.totalRecords} records extracted`);
  if (result.flaggedRecords) parts.push(`${result.flaggedRecords} flagged for review`);
  if (result.cleanRecords) parts.push(`${result.cleanRecords} clean`);
  summary.textContent = parts.join(' · ') || 'Conversion finished.';

  document.getElementById('btn-open-file').onclick = () => window.api.openFile(outputPath);
  document.getElementById('btn-show-folder').onclick = () => window.api.showInFolder(outputPath);
  document.getElementById('btn-convert-more').onclick = () => {
    $resultsSec.classList.add('hidden');
    fileQueue = [];
    renderFileList();
    $dropZone.classList.remove('hidden');
  };
}

// ── Cancel ────────────────────────────────────────────────────
document.getElementById('btn-cancel').addEventListener('click', async () => {
  await window.api.cancelProcessing();
  appendLog('warn', 'Cancellation requested...');
});

// ── Settings Modal ────────────────────────────────────────────
function openSettings() {
  $settingsModal.classList.remove('hidden');
}
document.getElementById('btn-settings').addEventListener('click', openSettings);
document.getElementById('btn-close-settings').addEventListener('click', () => $settingsModal.classList.add('hidden'));
document.querySelector('.modal-backdrop').addEventListener('click', () => $settingsModal.classList.add('hidden'));

document.getElementById('btn-save-settings').addEventListener('click', async () => {
  const s = {
    apiKey: $apiKeyInput.value.trim(),
    model: $modelSelect.value,
    batchSize: $batchSelect.value,
    confidenceThreshold: $thresholdSelect.value,
  };
  await window.api.saveSettings(s);
  settings = s;
  $settingsModal.classList.add('hidden');

  // Remove warning if key is now set
  const warn = document.getElementById('api-warning');
  if (warn && s.apiKey) warn.remove();
});
