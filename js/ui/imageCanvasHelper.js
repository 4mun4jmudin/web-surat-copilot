/**
 * Shared MS Word-style interactive image block builder and floating resize/align toolbar
 * for both Word Pro (smartWordCanvas.js) and Lembar Kerja (wordCanvas.js).
 */

import { clampImageWidthCm, DOC_PRINTABLE_WIDTH_CM, roundNum } from '../letters/imageMedia.js';

function escAttr(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escText(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function normalizeImageAlignment(align = 'center') {
  const a = String(align || '').toLowerCase().trim();
  if (['left', 'center', 'right', 'float-left', 'float-right'].includes(a)) return a;
  return 'center';
}

/**
 * Builds canonical interactive <figure class="doc-img-block"> HTML used in both editors.
 */
export function buildDocImageFigureHtml(block = {}) {
  const src = String(block.src || '').trim();
  if (!src) return '';
  const align = normalizeImageAlignment(block.alignment || block.align || 'center');
  const widthCm = clampImageWidthCm(block.widthCm || 9.0);
  const heightCm = Number(block.heightCm) > 0 ? roundNum(block.heightCm, 2) : 0;
  const caption = String(block.caption || '').trim();
  const hasBorder = Boolean(block.border);

  return `<figure class="doc-img-block align-${escAttr(align)}${hasBorder ? ' has-border' : ''}" contenteditable="false" data-block-type="image" data-align="${escAttr(align)}" data-width-cm="${widthCm}"${heightCm ? ` data-height-cm="${heightCm}"` : ''}${hasBorder ? ' data-border="1"' : ''}${caption ? ` data-caption="${escAttr(caption)}"` : ''}>
  <div class="doc-img-frame" style="width:${widthCm}cm;max-width:100%;">
    <img src="${escAttr(src)}" alt="${escAttr(caption || 'Sisipan gambar dokumen')}" draggable="false" />
    <span class="doc-img-resize-handle" data-doc-img-handle="1" title="Tarik untuk mengubah ukuran gambar"></span>
    <span class="doc-img-size-badge" data-doc-img-badge="1">${widthCm.toFixed(1)} cm</span>
  </div>${caption ? `<figcaption class="doc-img-caption">${escText(caption)}</figcaption>` : ''}
</figure>`;
}

/**
 * Extracts structured image block metadata from a <figure class="doc-img-block"> or bare <img> element.
 */
export function readImageBlockFromElement(el) {
  if (!el) return null;
  const img = el.tagName === 'IMG' ? el : el.querySelector('img');
  if (!img) return null;
  const src = img.getAttribute('src') || '';
  if (!src) return null;

  let widthCm = Number(el.getAttribute('data-width-cm') || 0);
  if (!widthCm) {
    const frame = el.querySelector?.('.doc-img-frame');
    const styleW = frame?.style?.width || img.style?.width || '';
    const cmMatch = /([\d.]+)\s*cm/i.exec(styleW);
    const pctMatch = /([\d.]+)\s*%/i.exec(styleW);
    if (cmMatch) {
      widthCm = Number(cmMatch[1]);
    } else if (pctMatch) {
      widthCm = (Number(pctMatch[1]) / 100) * DOC_PRINTABLE_WIDTH_CM;
    } else if (img.naturalWidth || img.width) {
      widthCm = ((img.naturalWidth || img.width) / 96) * 2.54;
    } else {
      widthCm = 9.0;
    }
  }
  widthCm = clampImageWidthCm(widthCm);

  let heightCm = Number(el.getAttribute('data-height-cm') || 0);
  if ((!heightCm || !Number.isFinite(heightCm)) && img.naturalWidth && img.naturalHeight) {
    heightCm = roundNum(widthCm * (img.naturalHeight / img.naturalWidth), 2);
  }

  const alignAttr = el.getAttribute('data-align') || '';
  let align = alignAttr;
  if (!align) {
    if (el.classList?.contains('align-left')) align = 'left';
    else if (el.classList?.contains('align-right')) align = 'right';
    else if (el.classList?.contains('align-float-left')) align = 'float-left';
    else if (el.classList?.contains('align-float-right')) align = 'float-right';
    else align = 'center';
  }
  align = normalizeImageAlignment(align);

  const capEl = el.querySelector?.('.doc-img-caption');
  const caption = (capEl ? capEl.textContent : el.getAttribute('data-caption') || '').trim();
  const border = el.getAttribute('data-border') === '1' || el.classList?.contains('has-border');

  return {
    type: 'image',
    src,
    widthCm,
    heightCm: heightCm || roundNum(widthCm * 0.65, 2),
    alignment: align,
    caption,
    border,
  };
}

let sharedFloatingToolbarEl = null;
let activeToolbarContext = null;

function ensureFloatingToolbar() {
  if (typeof document === 'undefined') return null;
  if (sharedFloatingToolbarEl && document.body.contains(sharedFloatingToolbarEl)) {
    return sharedFloatingToolbarEl;
  }

  const bar = document.createElement('div');
  bar.id = 'doc-floating-img-toolbar';
  bar.className = 'doc-floating-img-toolbar hidden';
  bar.setAttribute('role', 'toolbar');
  bar.setAttribute('aria-label', 'Pengaturan Gambar Dokumen');
  bar.innerHTML = `
    <div class="dfit-group">
      <button type="button" class="dfit-btn" data-img-act="align:left" title="Rata Kiri">⬅</button>
      <button type="button" class="dfit-btn" data-img-act="align:center" title="Rata Tengah">⬌</button>
      <button type="button" class="dfit-btn" data-img-act="align:right" title="Rata Kanan">➡</button>
      <button type="button" class="dfit-btn" data-img-act="align:float-left" title="Bungkus Kiri (Teks di Kanan)">◧</button>
      <button type="button" class="dfit-btn" data-img-act="align:float-right" title="Bungkus Kanan (Teks di Kiri)">◨</button>
    </div>
    <span class="dfit-sep"></span>
    <div class="dfit-group">
      <button type="button" class="dfit-btn" data-img-act="pct:25" title="Lebar 25%">25%</button>
      <button type="button" class="dfit-btn" data-img-act="pct:50" title="Lebar 50%">50%</button>
      <button type="button" class="dfit-btn" data-img-act="pct:75" title="Lebar 75%">75%</button>
      <button type="button" class="dfit-btn" data-img-act="pct:100" title="Lebar Penuh">100%</button>
      <button type="button" class="dfit-btn" data-img-act="step:-0.6" title="Perkecil">－</button>
      <button type="button" class="dfit-btn" data-img-act="step:0.6" title="Perbesar">＋</button>
    </div>
    <span class="dfit-sep"></span>
    <div class="dfit-group">
      <button type="button" class="dfit-btn" data-img-act="toggle-border" title="Bingkai Gambar">▢ Bingkai</button>
      <button type="button" class="dfit-btn" data-img-act="toggle-caption" title="Tambah / Ubah Keterangan">✎ Ket</button>
      <button type="button" class="dfit-btn dfit-danger" data-img-act="delete" title="Hapus Gambar">🗑</button>
    </div>
    <div class="dfit-caption-row hidden" data-dfit-caption-row="1">
      <input type="text" class="dfit-caption-input" placeholder="Tulis keterangan gambar..." />
      <button type="button" class="dfit-btn dfit-save" data-img-act="save-caption">Simpan</button>
    </div>
  `;
  document.body.appendChild(bar);
  sharedFloatingToolbarEl = bar;

  bar.addEventListener('mousedown', (e) => {
    // Allow focus only inside caption input without blurring editor unnecessarily
    if (e.target.closest('input')) return;
    e.preventDefault();
  });

  bar.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-img-act]');
    if (!btn || !activeToolbarContext) return;
    const action = btn.getAttribute('data-img-act') || '';
    const { figure, onMutate } = activeToolbarContext;
    if (!figure || !document.contains(figure)) {
      hideFloatingImageToolbar();
      return;
    }

    if (action === 'delete') {
      const parent = figure.parentNode;
      figure.remove();
      hideFloatingImageToolbar();
      onMutate?.('delete', figure, parent);
      return;
    }

    if (action.startsWith('align:')) {
      const nextAlign = normalizeImageAlignment(action.split(':')[1]);
      figure.classList.remove('align-left', 'align-center', 'align-right', 'align-float-left', 'align-float-right');
      figure.classList.add(`align-${nextAlign}`);
      figure.setAttribute('data-align', nextAlign);
      syncToolbarActiveStates(figure);
      onMutate?.('align', figure);
      repositionToolbar(figure);
      return;
    }

    if (action.startsWith('pct:') || action.startsWith('step:')) {
      const curW = Number(figure.getAttribute('data-width-cm') || 9);
      let nextW = curW;
      if (action.startsWith('pct:')) {
        const pct = Number(action.split(':')[1]) || 50;
        nextW = clampImageWidthCm((pct / 100) * DOC_PRINTABLE_WIDTH_CM);
      } else {
        const delta = Number(action.split(':')[1]) || 0;
        nextW = clampImageWidthCm(curW + delta);
      }
      applyWidthCmToFigure(figure, nextW);
      syncToolbarActiveStates(figure);
      onMutate?.('resize', figure);
      repositionToolbar(figure);
      return;
    }

    if (action === 'toggle-border') {
      const next = figure.getAttribute('data-border') !== '1';
      figure.setAttribute('data-border', next ? '1' : '0');
      figure.classList.toggle('has-border', next);
      syncToolbarActiveStates(figure);
      onMutate?.('border', figure);
      return;
    }

    if (action === 'toggle-caption') {
      const capRow = bar.querySelector('[data-dfit-caption-row="1"]');
      const input = bar.querySelector('.dfit-caption-input');
      if (capRow && input) {
        const willShow = capRow.classList.contains('hidden');
        capRow.classList.toggle('hidden', !willShow);
        if (willShow) {
          input.value = figure.getAttribute('data-caption') || figure.querySelector('.doc-img-caption')?.textContent || '';
          input.focus();
        }
      }
      return;
    }

    if (action === 'save-caption') {
      const input = bar.querySelector('.dfit-caption-input');
      const capRow = bar.querySelector('[data-dfit-caption-row="1"]');
      const nextCap = (input?.value || '').trim();
      figure.setAttribute('data-caption', nextCap);
      let capEl = figure.querySelector('.doc-img-caption');
      if (nextCap) {
        if (!capEl) {
          capEl = document.createElement('figcaption');
          capEl.className = 'doc-img-caption';
          figure.appendChild(capEl);
        }
        capEl.textContent = nextCap;
      } else if (capEl) {
        capEl.remove();
      }
      capRow?.classList.add('hidden');
      onMutate?.('caption', figure);
      repositionToolbar(figure);
    }
  });

  const captionInput = bar.querySelector('.dfit-caption-input');
  captionInput?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      bar.querySelector('[data-img-act="save-caption"]')?.click();
    } else if (e.key === 'Escape') {
      bar.querySelector('[data-dfit-caption-row="1"]')?.classList.add('hidden');
    }
  });

  return bar;
}

function applyWidthCmToFigure(figure, widthCm) {
  const clamped = clampImageWidthCm(widthCm);
  figure.setAttribute('data-width-cm', String(clamped));
  const frame = figure.querySelector('.doc-img-frame');
  if (frame) {
    frame.style.width = `${clamped}cm`;
  }
  const img = figure.querySelector('img');
  if (img && img.naturalWidth && img.naturalHeight) {
    figure.setAttribute('data-height-cm', String(roundNum(clamped * (img.naturalHeight / img.naturalWidth), 2)));
  }
  const badge = figure.querySelector('[data-doc-img-badge="1"]');
  if (badge) badge.textContent = `${clamped.toFixed(1)} cm`;
}

function syncToolbarActiveStates(figure) {
  if (!sharedFloatingToolbarEl || !figure) return;
  const align = normalizeImageAlignment(figure.getAttribute('data-align') || 'center');
  const hasBorder = figure.getAttribute('data-border') === '1';
  sharedFloatingToolbarEl.querySelectorAll('[data-img-act^="align:"]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.getAttribute('data-img-act') === `align:${align}`);
  });
  const borderBtn = sharedFloatingToolbarEl.querySelector('[data-img-act="toggle-border"]');
  borderBtn?.classList.toggle('is-active', hasBorder);
}

function repositionToolbar(figure) {
  const bar = ensureFloatingToolbar();
  if (!bar || !figure || !document.contains(figure)) return;
  const rect = figure.getBoundingClientRect();
  const barW = Math.min(480, Math.max(300, bar.offsetWidth || 390));
  const left = Math.max(10, Math.min(window.innerWidth - barW - 10, rect.left + rect.width / 2 - barW / 2));
  const top = rect.top > 72 ? rect.top - 48 : Math.min(window.innerHeight - 60, rect.bottom + 8);
  bar.style.left = `${Math.round(left)}px`;
  bar.style.top = `${Math.round(top)}px`;
}

export function hideFloatingImageToolbar() {
  if (typeof document === 'undefined') return;
  document.querySelectorAll('.doc-img-block.is-selected').forEach((el) => el.classList.remove('is-selected'));
  if (sharedFloatingToolbarEl) {
    sharedFloatingToolbarEl.classList.add('hidden');
    sharedFloatingToolbarEl.querySelector('[data-dfit-caption-row="1"]')?.classList.add('hidden');
  }
  activeToolbarContext = null;
}

/**
 * Enables MS Word-style click selection, corner drag resizing, and floating align/size/border/caption
 * controls for all `.doc-img-block` elements inside `container`. Safe to call multiple times (idempotent).
 */
export function attachInteractiveImages(container, options = {}) {
  if (!container || container.dataset.docImgBound === '1') return;
  container.dataset.docImgBound = '1';

  const onMutate = typeof options.onMutate === 'function' ? options.onMutate : null;

  container.addEventListener('mousedown', (e) => {
    const handle = e.target.closest('[data-doc-img-handle="1"]');
    if (handle) {
      const figure = handle.closest('.doc-img-block');
      const frame = figure?.querySelector('.doc-img-frame');
      if (!figure || !frame) return;
      e.preventDefault();
      e.stopPropagation();

      const startX = e.clientX;
      const frameRect = frame.getBoundingClientRect();
      const startPx = Math.max(40, frameRect.width);
      const startCm = Number(figure.getAttribute('data-width-cm') || 9);
      const pxPerCm = startPx / Math.max(1, startCm);

      figure.classList.add('is-selected', 'is-resizing');
      const onMove = (moveEvt) => {
        const deltaPx = moveEvt.clientX - startX;
        const nextCm = clampImageWidthCm((startPx + deltaPx) / pxPerCm);
        applyWidthCmToFigure(figure, nextCm);
        repositionToolbar(figure);
      };
      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        figure.classList.remove('is-resizing');
        onMutate?.('resize', figure);
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
      return;
    }

    const figure = e.target.closest('.doc-img-block');
    if (figure && !e.target.closest('.doc-img-caption')) {
      document.querySelectorAll('.doc-img-block.is-selected').forEach((el) => {
        if (el !== figure) el.classList.remove('is-selected');
      });
      figure.classList.add('is-selected');
      const bar = ensureFloatingToolbar();
      activeToolbarContext = { figure, container, onMutate };
      if (bar) {
        bar.classList.remove('hidden');
        syncToolbarActiveStates(figure);
        repositionToolbar(figure);
      }
      return;
    }

    if (!e.target.closest('#doc-floating-img-toolbar')) {
      hideFloatingImageToolbar();
    }
  });

  // Reposition toolbar smoothly while scrolling inside editor workspace
  container.addEventListener(
    'scroll',
    () => {
      if (activeToolbarContext?.figure && container.contains(activeToolbarContext.figure)) {
        repositionToolbar(activeToolbarContext.figure);
      }
    },
    { passive: true }
  );
}
