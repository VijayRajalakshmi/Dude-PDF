import mammoth from 'mammoth';
import html2pdf from 'html2pdf.js';
import './style.css';

const $ = (id) => document.getElementById(id);
const dropzone = $('dropzone');
const fileInput = $('file-input');
const fileList = $('file-list');
const bulkActions = $('bulk-actions');
const previewWrap = $('preview-wrap');
const previewEl = $('preview');
const previewTitle = $('preview-title');
const previewWarnings = $('preview-warnings');
const renderHost = $('render-host');

/** @type {{id:string,file:File,status:string,html?:string,warnings?:string[],pdfUrl?:string,error?:string}[]} */
let items = [];

const PAGE_WIDTHS_MM = { a4: [210, 297], letter: [215.9, 279.4], legal: [215.9, 355.6] };

function getSettings() {
  return {
    format: $('page-size').value,
    orientation: $('orientation').value,
    margin: Number($('margin').value),
  };
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

function escapeHtml(s) {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// ---------- File intake ----------
function addFiles(fileArr) {
  for (const file of fileArr) {
    const isDocx = file.name.toLowerCase().endsWith('.docx');
    items.push({
      id: crypto.randomUUID(),
      file,
      status: isDocx ? 'ready' : 'error',
      error: isDocx ? undefined : file.name.toLowerCase().endsWith('.doc')
        ? 'Old .doc format isn’t supported. Save it as .docx in Word first.'
        : 'Not a Word .docx file.',
    });
  }
  render();
}

fileInput.addEventListener('change', (e) => {
  addFiles(Array.from(e.target.files || []));
  fileInput.value = '';
});

['dragenter', 'dragover'].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.add('dragging');
  })
);
['dragleave', 'drop'].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragging');
  })
);
dropzone.addEventListener('drop', (e) => addFiles(Array.from(e.dataTransfer?.files || [])));

// ---------- Conversion ----------
async function docxToHtml(item) {
  if (item.html) return item.html;
  const arrayBuffer = await item.file.arrayBuffer();
  const result = await mammoth.convertToHtml(
    { arrayBuffer },
    {
      styleMap: [
        "p[style-name='Title'] => h1.doc-title:fresh",
        "p[style-name='Subtitle'] => p.doc-subtitle:fresh",
        "p[style-name='Quote'] => blockquote:fresh",
        "p[style-name='Intense Quote'] => blockquote.intense:fresh",
      ],
    }
  );
  item.html = result.value || '<p><em>(This document appears to be empty.)</em></p>';
  item.warnings = result.messages.filter((m) => m.type === 'warning').map((m) => m.message);
  return item.html;
}

async function convertItem(item) {
  if (item.status === 'error' || item.status === 'converting') return;
  item.status = 'converting';
  render();
  try {
    const html = await docxToHtml(item);
    const { format, orientation, margin } = getSettings();
    const [w, h] = PAGE_WIDTHS_MM[format];
    const pageWidthMm = orientation === 'portrait' ? w : h;

    // Render into an offscreen container sized to the printable width
    const node = document.createElement('article');
    node.className = 'doc-content pdf-render';
    node.style.width = `${pageWidthMm - margin * 2}mm`;
    node.innerHTML = html;
    renderHost.innerHTML = '';
    renderHost.appendChild(node);

    const blob = await html2pdf()
      .set({
        margin,
        filename: item.file.name.replace(/\.docx$/i, '.pdf'),
        image: { type: 'jpeg', quality: 0.96 },
        html2canvas: { scale: 2, useCORS: true, backgroundColor: '#ffffff' },
        jsPDF: { unit: 'mm', format, orientation },
        pagebreak: { mode: ['css', 'legacy'], avoid: ['tr', 'img', 'h1', 'h2', 'h3', 'li'] },
      })
      .from(node)
      .outputPdf('blob');

    renderHost.innerHTML = '';
    if (item.pdfUrl) URL.revokeObjectURL(item.pdfUrl);
    item.pdfUrl = URL.createObjectURL(blob);
    item.pdfSize = blob.size;
    item.status = 'done';
  } catch (err) {
    console.error(err);
    item.status = 'error';
    item.error = 'Could not convert this file. It may be corrupted or password-protected.';
  }
  render();
}

function downloadItem(item) {
  if (!item.pdfUrl) return;
  const a = document.createElement('a');
  a.href = item.pdfUrl;
  a.download = item.file.name.replace(/\.docx$/i, '.pdf');
  document.body.appendChild(a);
  a.click();
  a.remove();
}

async function previewItem(item) {
  try {
    const html = await docxToHtml(item);
    previewTitle.textContent = `Preview — ${item.file.name}`;
    previewEl.innerHTML = html;
    if (item.warnings?.length) {
      previewWarnings.classList.remove('hidden');
      previewWarnings.textContent = `Note: ${item.warnings.length} formatting element(s) may not be fully preserved (e.g. complex shapes or text boxes).`;
    } else {
      previewWarnings.classList.add('hidden');
    }
    previewWrap.classList.remove('hidden');
    previewWrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (err) {
    console.error(err);
    item.status = 'error';
    item.error = 'Could not read this file.';
    render();
  }
}

// Settings change invalidates generated PDFs
['page-size', 'orientation', 'margin'].forEach((id) =>
  $(id).addEventListener('change', () => {
    items.forEach((it) => {
      if (it.status === 'done') {
        it.status = 'ready';
        if (it.pdfUrl) URL.revokeObjectURL(it.pdfUrl);
        it.pdfUrl = undefined;
      }
    });
    render();
  })
);

$('convert-all').addEventListener('click', async () => {
  for (const item of items) {
    if (item.status === 'ready') await convertItem(item);
  }
});

$('clear-all').addEventListener('click', () => {
  items.forEach((it) => it.pdfUrl && URL.revokeObjectURL(it.pdfUrl));
  items = [];
  previewWrap.classList.add('hidden');
  render();
});

$('close-preview').addEventListener('click', () => previewWrap.classList.add('hidden'));

// ---------- Render ----------
function render() {
  bulkActions.classList.toggle('hidden', items.length === 0);
  fileList.innerHTML = items
    .map((it) => {
      let status = '';
      let actions = '';
      if (it.status === 'ready') {
        status = '<span class="badge">Ready</span>';
        actions = `<button class="btn btn-ghost btn-sm" data-act="preview" data-id="${it.id}">Preview</button>
                   <button class="btn btn-primary btn-sm" data-act="convert" data-id="${it.id}">Convert</button>`;
      } else if (it.status === 'converting') {
        status = '<span class="badge badge-busy"><span class="spinner"></span>Converting…</span>';
      } else if (it.status === 'done') {
        status = `<span class="badge badge-ok">PDF ready · ${formatBytes(it.pdfSize)}</span>`;
        actions = `<button class="btn btn-ghost btn-sm" data-act="preview" data-id="${it.id}">Preview</button>
                   <button class="btn btn-success btn-sm" data-act="download" data-id="${it.id}">Download PDF</button>`;
      } else {
        status = `<span class="badge badge-err">${escapeHtml(it.error || 'Error')}</span>`;
      }
      return `<div class="file-row">
        <div class="file-icon">${it.status === 'done' ? 'PDF' : 'DOC'}</div>
        <div class="file-meta">
          <div class="file-name" title="${escapeHtml(it.file.name)}">${escapeHtml(it.file.name)}</div>
          <div class="file-sub">${formatBytes(it.file.size)} ${status}</div>
        </div>
        <div class="file-actions">
          ${actions}
          <button class="icon-btn" data-act="remove" data-id="${it.id}" aria-label="Remove">✕</button>
        </div>
      </div>`;
    })
    .join('');
}

fileList.addEventListener('click', (e) => {
  const btn = e.target.closest('button[data-act]');
  if (!btn) return;
  const item = items.find((it) => it.id === btn.dataset.id);
  if (!item) return;
  const act = btn.dataset.act;
  if (act === 'convert') convertItem(item);
  if (act === 'download') downloadItem(item);
  if (act === 'preview') previewItem(item);
  if (act === 'remove') {
    if (item.pdfUrl) URL.revokeObjectURL(item.pdfUrl);
    items = items.filter((it) => it !== item);
    render();
  }
});
