// Shared helpers used by every converter.

export const baseName = (name) => name.replace(/\.[^.]+$/, '');
export const extOf = (name) => (name.split('.').pop() || '').toLowerCase();

export function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

export function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/** Formats that may contain transparency (kept as PNG instead of JPEG). */
export const hasAlphaFormat = (file) => ['png', 'gif', 'webp'].includes(extOf(file.name));

export function loadImage(file) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      URL.revokeObjectURL(url);
      resolve(img);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('unsupported or corrupted image.'));
    };
    img.src = url;
  });
}

/** Draws an image file onto a canvas (optionally downscaled and with a solid background). */
export async function imageToCanvas(file, { maxSize = Infinity, background = null } = {}) {
  const img = await loadImage(file);
  const scale = Math.min(1, maxSize / Math.max(img.naturalWidth, img.naturalHeight));
  const w = Math.max(1, Math.round(img.naturalWidth * scale));
  const h = Math.max(1, Math.round(img.naturalHeight * scale));
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (background) {
    ctx.fillStyle = background;
    ctx.fillRect(0, 0, w, h);
  }
  ctx.drawImage(img, 0, 0, w, h);
  return canvas;
}

export const canvasToBlob = (canvas, type = 'image/png', quality) =>
  new Promise((resolve, reject) =>
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('image encoding failed.'))), type, quality)
  );

/**
 * Runs `fn` for each file, collecting outputs. A failing file becomes a warning
 * instead of aborting the batch; throws only if nothing succeeded.
 */
export async function eachFile(files, progress, fn) {
  const outputs = [];
  const warnings = [];
  for (const [i, file] of files.entries()) {
    progress?.(`Processing ${file.name} (${i + 1}/${files.length})…`);
    try {
      const result = await fn(file, warnings);
      outputs.push(...(Array.isArray(result) ? result : [result]));
    } catch (err) {
      console.error(err);
      warnings.push(`${file.name}: ${err.message || 'conversion failed.'}`);
    }
  }
  if (!outputs.length) throw new Error(warnings.join(' ') || 'Nothing was converted.');
  return { outputs, warnings };
}

export async function zipOutputs(outputs) {
  const { default: JSZip } = await import('jszip');
  const zip = new JSZip();
  const used = new Set();
  for (const o of outputs) {
    let name = o.name;
    let i = 1;
    while (used.has(name)) name = `${baseName(o.name)} (${i++}).${extOf(o.name)}`;
    used.add(name);
    zip.file(name, o.blob);
  }
  return zip.generateAsync({ type: 'blob' });
}

/** Parses "1-3, 5, 8-" into [[1,3],[5,5],[8,max]] (1-based, inclusive). */
export function parseRanges(input, max) {
  const ranges = [];
  for (const part of String(input).split(',').map((s) => s.trim()).filter(Boolean)) {
    const hasDash = part.includes('-');
    const [a, b] = part.split('-').map((s) => s.trim());
    let start = a ? parseInt(a, 10) : 1;
    let end = hasDash ? (b ? parseInt(b, 10) : max) : start;
    if (Number.isNaN(start) || Number.isNaN(end)) throw new Error(`invalid page range "${part}".`);
    start = Math.max(1, start);
    end = Math.min(max, end);
    if (start > end) throw new Error(`page range "${part}" is outside this PDF (pages 1–${max}).`);
    ranges.push([start, end]);
  }
  if (!ranges.length) throw new Error('enter at least one page range, e.g. 1-3, 5.');
  return ranges;
}

export const textBlob = (text) => new Blob(['\ufeff' + text], { type: 'text/plain;charset=utf-8' });
