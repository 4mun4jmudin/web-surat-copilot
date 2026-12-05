/**
 * Shared MS Word-style interactive image block builder and floating resize/align toolbar
 * for both Word Pro (smartWordCanvas.js) and Lembar Kerja (wordCanvas.js).
 */

import { clampImageWidthCm, DOC_PRINTABLE_WIDTH_CM, roundNum } from '../letters/imageMedia.js';
import {
  collectSheetSnapTargets,
  computeCanvasSnapAdjustment,
  clearCanvasSnapGuides
} from './workspaceShellHelper.js';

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

export function normalizeWrapMode(wrap = 'in_line') {
  const w = String(wrap || '').toLowerCase().trim();
  if (['in_line', 'top_bottom', 'behind', 'front'].includes(w)) return w;
  return 'in_line';
}

/**
 * Builds canonical interactive <figure class="doc-img-block"> HTML used in both editors.
 */
export function buildDocImageFigureHtml(block = {}) {
  const src = String(block.src || '').trim();
  if (!src) return '';
  const align = normalizeImageAlignment(block.alignment || block.align || 'center');
  const wrapMode = normalizeWrapMode(block.wrapMode || 'in_line');
  const oxCm = roundNum(Number(block.offsetXCm) || 0, 2);
  const oyCm = roundNum(Number(block.offsetYCm) || 0, 2);
  const widthCm = clampImageWidthCm(block.widthCm || 9.0);
  const heightCm = Number(block.heightCm) > 0 ? roundNum(block.heightCm, 2) : 0;
  const caption = String(block.caption || '').trim();
  const hasBorder = Boolean(block.border);
  const offsetStyle = (oxCm !== 0 || oyCm !== 0)
    ? ` style="position:relative;left:${oxCm}cm;top:${oyCm}cm;"`
    : '';

  return `<figure class="doc-img-block align-${escAttr(align)} wrap-${escAttr(wrapMode)}${hasBorder ? ' has-border' : ''}" contenteditable="false" data-block-type="image" data-align="${escAttr(align)}" data-wrap-mode="${escAttr(wrapMode)}" data-ox-cm="${oxCm}" data-oy-cm="${oyCm}" data-width-cm="${widthCm}"${heightCm ? ` data-height-cm="${heightCm}"` : ''}${hasBorder ? ' data-border="1"' : ''}${caption ? ` data-caption="${escAttr(caption)}"` : ''}${offsetStyle}>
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
  const wrapMode = normalizeWrapMode(el.getAttribute('data-wrap-mode') || 'in_line');
  const offsetXCm = roundNum(Number(el.getAttribute('data-ox-cm') || 0), 2);
  const offsetYCm = roundNum(Number(el.getAttribute('data-oy-cm') || 0), 2);

  return {
    type: 'image',
    src,
    widthCm,
    heightCm: heightCm || roundNum(widthCm * 0.65, 2),
    alignment: align,
    wrapMode,
    offsetXCm,
    offsetYCm,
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
      <button type="button" class="dfit-btn" data-img-act="wrap:in_line" title="Sejajar Teks (In Line)">Sejajar</button>
      <button type="button" class="dfit-btn" data-img-act="wrap:top_bottom" title="Antara Teks Atas &amp; Bawah (Top and Bottom)">Atas-Bawah</button>
      <button type="button" class="dfit-btn" data-img-act="wrap:behind" title="Di Belakang Teks (Behind Text)">Belakang</button>
      <button type="button" class="dfit-btn" data-img-act="wrap:front" title="Di Depan Teks (In Front of Text)">Depan</button>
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
      <button type="button" class="dfit-btn" data-img-act="reset-pos" title="Reset Posisi Geser">↺ Posisi</button>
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

    if (action.startsWith('wrap:')) {
      const nextWrap = normalizeWrapMode(action.split(':')[1]);
      figure.classList.remove('wrap-in_line', 'wrap-top_bottom', 'wrap-behind', 'wrap-front');
      figure.classList.add(`wrap-${nextWrap}`);
      figure.setAttribute('data-wrap-mode', nextWrap);
      figure.style.zIndex = nextWrap === 'behind' ? '1' : (nextWrap === 'front' ? '25' : '');
      syncToolbarActiveStates(figure);
      onMutate?.('wrap', figure);
      repositionToolbar(figure);
      return;
    }

    if (action === 'reset-pos') {
      figure.setAttribute('data-ox-cm', '0');
      figure.setAttribute('data-oy-cm', '0');
      figure.style.left = '';
      figure.style.top = '';
      figure.style.position = '';
      syncToolbarActiveStates(figure);
      onMutate?.('move', figure);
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
  const wrap = normalizeWrapMode(figure.getAttribute('data-wrap-mode') || 'in_line');
  const hasBorder = figure.getAttribute('data-border') === '1';
  sharedFloatingToolbarEl.querySelectorAll('[data-img-act^="align:"]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.getAttribute('data-img-act') === `align:${align}`);
  });
  sharedFloatingToolbarEl.querySelectorAll('[data-img-act^="wrap:"]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.getAttribute('data-img-act') === `wrap:${wrap}`);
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

      // Free cursor drag for inserted image anywhere across sheet (unbounded X/Y)
      const startX = e.clientX;
      const startY = e.clientY;
      const origOxCm = Number(figure.getAttribute('data-ox-cm') || 0);
      const origOyCm = Number(figure.getAttribute('data-oy-cm') || 0);
      const sheet = figure.closest('.smart-paper-sheet, .word-paper-sheet');
      const pxPerCm = Math.max(20, sheet ? (sheet.getBoundingClientRect().width / 21.0) : 37.8);
      let didDragImg = false;

      const onDragMove = (mEv) => {
        const dx = mEv.clientX - startX;
        const dy = mEv.clientY - startY;
        if (!didDragImg && Math.hypot(dx, dy) < 4) return;
        didDragImg = true;
        if (normalizeWrapMode(figure.getAttribute('data-wrap-mode')) === 'in_line') {
          figure.setAttribute('data-wrap-mode', 'front');
          figure.classList.remove('wrap-in_line');
          figure.classList.add('wrap-front');
          syncToolbarActiveStates(figure);
        }
        let nextOx = roundNum(origOxCm + dx / pxPerCm, 2);
        let nextOy = roundNum(origOyCm + dy / pxPerCm, 2);
        figure.setAttribute('data-ox-cm', String(nextOx));
        figure.setAttribute('data-oy-cm', String(nextOy));
        figure.style.position = 'relative';
        figure.style.left = `${nextOx}cm`;
        figure.style.top = `${nextOy}cm`;

        if (sheet && !mEv.altKey) {
          const sheetRect = sheet.getBoundingClientRect();
          const figRect = figure.getBoundingClientRect();
          const targets = collectSheetSnapTargets(sheet, sheetRect);
          const { snapDx, snapDy } = computeCanvasSnapAdjustment(sheet, sheetRect, figRect, targets, 7);
          if (snapDx !== 0 || snapDy !== 0) {
            nextOx = roundNum(nextOx + snapDx / pxPerCm, 2);
            nextOy = roundNum(nextOy + snapDy / pxPerCm, 2);
            figure.setAttribute('data-ox-cm', String(nextOx));
            figure.setAttribute('data-oy-cm', String(nextOy));
            figure.style.left = `${nextOx}cm`;
            figure.style.top = `${nextOy}cm`;
          }
        } else if (sheet) {
          clearCanvasSnapGuides(sheet);
        }
        repositionToolbar(figure);
      };
      const onDragEnd = () => {
        window.removeEventListener('mousemove', onDragMove);
        window.removeEventListener('mouseup', onDragEnd);
        if (sheet) clearCanvasSnapGuides(sheet);
        if (didDragImg) {
          onMutate?.('move', figure);
        }
      };
      window.addEventListener('mousemove', onDragMove);
      window.addEventListener('mouseup', onDragEnd);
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

let sharedSigToolbarEl = null;
let activeSigContext = null;

function resolveSigSlotWrapper(targetEl) {
  if (!targetEl) return null;
  const roleEl = targetEl.closest('[data-sig-role="admin"], [data-sig-role="kepsek"], [data-sig-role="qr"], .smart-sig-admin-wrap, .smart-sig-kepsek-wrap, .smart-sig-qr-wrap');
  if (!roleEl) return null;
  // Prefer wrapper container div rather than inner <img>
  const wrap = roleEl.closest('.smart-sig-admin-wrap, .smart-sig-kepsek-wrap, .smart-sig-qr-wrap') || roleEl;
  const img = wrap.tagName === 'IMG' ? wrap : wrap.querySelector('img');
  const role = wrap.getAttribute('data-sig-role')
    || img?.getAttribute('data-sig-role')
    || (wrap.classList.contains('smart-sig-admin-wrap') ? 'admin' : wrap.classList.contains('smart-sig-kepsek-wrap') ? 'kepsek' : 'qr');
  return { wrap, img, role };
}

function syncTableSigMetadata(wrap, role) {
  const table = wrap?.closest('table[data-smart-role="signature"], table.smart-sig-table');
  if (!table || !role) return;
  const wrapMode = normalizeWrapMode(wrap.getAttribute('data-wrap-mode') || 'in_line');
  const ox = roundNum(Number(wrap.getAttribute('data-ox-cm') || 0), 2);
  const oy = roundNum(Number(wrap.getAttribute('data-oy-cm') || 0), 2);
  table.setAttribute(`data-${role}-wrap`, wrapMode);
  table.setAttribute(`data-${role}-ox`, String(ox));
  table.setAttribute(`data-${role}-oy`, String(oy));
}

function applySigWrapVisuals(wrap, role, wrapMode, oxCm, oyCm) {
  const normWrap = normalizeWrapMode(wrapMode);
  const ox = roundNum(Number(oxCm) || 0, 2);
  const oy = roundNum(Number(oyCm) || 0, 2);
  wrap.setAttribute('data-wrap-mode', normWrap);
  wrap.setAttribute('data-ox-cm', String(ox));
  wrap.setAttribute('data-oy-cm', String(oy));
  wrap.classList.remove('wrap-in_line', 'wrap-top_bottom', 'wrap-behind', 'wrap-front');
  wrap.classList.add(`wrap-${normWrap}`);
  if (ox !== 0 || oy !== 0 || normWrap !== 'in_line') {
    wrap.style.position = 'relative';
    wrap.style.left = `${ox}cm`;
    wrap.style.top = `${oy}cm`;
  } else {
    wrap.style.position = '';
    wrap.style.left = '';
    wrap.style.top = '';
  }
  wrap.style.zIndex = normWrap === 'behind' ? '0' : (normWrap === 'front' ? '25' : '');
  wrap.style.opacity = normWrap === 'behind' ? '0.88' : '';
  syncTableSigMetadata(wrap, role);
}

function ensureSigWrapToolbar() {
  if (typeof document === 'undefined') return null;
  if (sharedSigToolbarEl && document.body.contains(sharedSigToolbarEl)) {
    return sharedSigToolbarEl;
  }
  const bar = document.createElement('div');
  bar.id = 'sig-floating-wrap-toolbar';
  bar.className = 'doc-floating-img-toolbar hidden';
  bar.setAttribute('role', 'toolbar');
  bar.setAttribute('aria-label', 'Pengaturan Posisi TTD & Barcode');
  bar.innerHTML = `
    <div class="dfit-group">
      <span class="dfit-role-pill" data-sig-role-label>TTD / Barcode</span>
      <button type="button" class="dfit-btn" data-sig-act="wrap:in_line" title="Sejajar dengan Teks (In Line)">Sejajar</button>
      <button type="button" class="dfit-btn" data-sig-act="wrap:top_bottom" title="Antara Teks Atas &amp; Bawah (Top and Bottom)">Atas-Bawah</button>
      <button type="button" class="dfit-btn" data-sig-act="wrap:behind" title="Di Belakang Teks (Behind Text)">Belakang Teks</button>
      <button type="button" class="dfit-btn" data-sig-act="wrap:front" title="Di Depan Teks (In Front of Text)">Depan Teks</button>
    </div>
    <span class="dfit-sep"></span>
    <div class="dfit-group">
      <button type="button" class="dfit-btn" data-sig-act="step:-0.2" title="Perkecil">－</button>
      <button type="button" class="dfit-btn" data-sig-act="step:0.2" title="Perbesar">＋</button>
      <button type="button" class="dfit-btn" data-sig-act="reset-pos" title="Reset Posisi Geser">↺ Reset Posisi</button>
    </div>
  `;
  document.body.appendChild(bar);
  sharedSigToolbarEl = bar;

  bar.addEventListener('mousedown', (e) => e.preventDefault());
  bar.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-sig-act]');
    if (!btn || !activeSigContext) return;
    const { wrap, img, role, onMutate } = activeSigContext;
    if (!wrap || !document.contains(wrap)) {
      hideSignatureWrapToolbar();
      return;
    }
    const act = btn.getAttribute('data-sig-act') || '';
    const table = wrap.closest('table[data-smart-role="signature"], table.smart-sig-table');
    if (act.startsWith('wrap:')) {
      const nextWrap = normalizeWrapMode(act.split(':')[1]);
      const curOx = Number(wrap.getAttribute('data-ox-cm') || 0);
      const curOy = Number(wrap.getAttribute('data-oy-cm') || 0);
      applySigWrapVisuals(wrap, role, nextWrap, curOx, curOy);
      syncSigToolbarActiveState(wrap, role);
      onMutate?.('sig-wrap', { role, wrapMode: nextWrap, oxCm: curOx, oyCm: curOy, table, wrap });
      return;
    }
    if (act === 'reset-pos') {
      applySigWrapVisuals(wrap, role, 'in_line', 0, 0);
      syncSigToolbarActiveState(wrap, role);
      onMutate?.('sig-reset', { role, wrapMode: 'in_line', oxCm: 0, oyCm: 0, table, wrap });
      return;
    }
    if (act.startsWith('step:')) {
      const delta = Number(act.split(':')[1]) || 0;
      const targetImg = img || wrap.querySelector('img');
      if (!targetImg) return;
      const attrName = role === 'qr' ? 'data-qr-cm' : (role === 'kepsek' ? 'data-kepsek-cm' : 'data-admin-cm');
      const curCm = Number(targetImg.getAttribute(attrName) || (role === 'qr' ? 2.4 : 3.1));
      const minCm = role === 'qr' ? 1.6 : 1.8;
      const maxCm = role === 'qr' ? 4.0 : 5.5;
      const nextCm = roundNum(Math.min(maxCm, Math.max(minCm, curCm + delta)), 2);
      targetImg.setAttribute(attrName, String(nextCm));
      targetImg.style.width = `${nextCm}cm`;
      if (role === 'qr') {
        targetImg.style.height = `${nextCm}cm`;
      } else {
        targetImg.style.maxHeight = `${roundNum(nextCm * 0.47, 2)}cm`;
      }
      if (table) table.setAttribute(attrName, String(nextCm));
      onMutate?.('sig-resize', { role, widthCm: nextCm, table, wrap });
    }
  });

  return bar;
}

function syncSigToolbarActiveState(wrap, role) {
  if (!sharedSigToolbarEl || !wrap) return;
  const wrapMode = normalizeWrapMode(wrap.getAttribute('data-wrap-mode') || 'in_line');
  const labelEl = sharedSigToolbarEl.querySelector('[data-sig-role-label]');
  if (labelEl) {
    labelEl.textContent = role === 'admin' ? 'TTD Admin' : (role === 'kepsek' ? 'TTD Kepsek' : 'Barcode QR');
  }
  sharedSigToolbarEl.querySelectorAll('[data-sig-act^="wrap:"]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.getAttribute('data-sig-act') === `wrap:${wrapMode}`);
  });
}

function positionSigToolbar(wrap) {
  const bar = ensureSigWrapToolbar();
  if (!bar || !wrap || !document.contains(wrap)) return;
  const rect = wrap.getBoundingClientRect();
  const barW = Math.min(540, Math.max(320, bar.offsetWidth || 430));
  const left = Math.max(10, Math.min(window.innerWidth - barW - 10, rect.left + rect.width / 2 - barW / 2));
  const top = rect.top > 70 ? rect.top - 44 : Math.min(window.innerHeight - 60, rect.bottom + 8);
  bar.style.left = `${Math.round(left)}px`;
  bar.style.top = `${Math.round(top)}px`;
}

export function hideSignatureWrapToolbar() {
  if (typeof document === 'undefined') return;
  document.querySelectorAll('.sig-el-selected').forEach(el => el.classList.remove('sig-el-selected'));
  if (sharedSigToolbarEl) sharedSigToolbarEl.classList.add('hidden');
  activeSigContext = null;
}

/**
 * Mengaktifkan drag bebas pakai kursor (tanpa batasan kotak) + menu posisi teks (Depan / Belakang / Atas-Bawah / Sejajar)
 * untuk seluruh gambar TTD Admin, TTD Kepsek, & Barcode QR di dalam kanvas editor Word Pro maupun Mail Merge.
 */
export function attachInteractiveSignatureElements(container, options = {}) {
  if (!container || container.dataset.sigInteractiveBound === '1') return;
  container.dataset.sigInteractiveBound = '1';
  const onMutate = typeof options.onMutate === 'function' ? options.onMutate : null;

  const activateSlot = (resolved) => {
    document.querySelectorAll('.sig-el-selected').forEach((el) => {
      if (el !== resolved.wrap) el.classList.remove('sig-el-selected');
    });
    resolved.wrap.classList.add('sig-el-selected');
    const bar = ensureSigWrapToolbar();
    activeSigContext = { ...resolved, onMutate };
    if (bar) {
      bar.classList.remove('hidden');
      syncSigToolbarActiveState(resolved.wrap, resolved.role);
      positionSigToolbar(resolved.wrap);
    }
  };

  container.addEventListener('contextmenu', (e) => {
    const resolved = resolveSigSlotWrapper(e.target);
    if (!resolved) return;
    e.preventDefault();
    e.stopPropagation();
    activateSlot(resolved);
  });

  container.addEventListener('mousedown', (e) => {
    if (e.button !== 0) return;
    const resolved = resolveSigSlotWrapper(e.target);
    if (!resolved) {
      if (!e.target.closest('#sig-floating-wrap-toolbar')) {
        hideSignatureWrapToolbar();
      }
      return;
    }

    e.preventDefault();
    e.stopPropagation();
    activateSlot(resolved);

    const { wrap, role } = resolved;
    const startX = e.clientX;
    const startY = e.clientY;
    const origOx = Number(wrap.getAttribute('data-ox-cm') || 0);
    const origOy = Number(wrap.getAttribute('data-oy-cm') || 0);
    const sheet = wrap.closest('.smart-paper-sheet, .word-paper-sheet');
    const pxPerCm = Math.max(20, sheet ? (sheet.getBoundingClientRect().width / 21.0) : 37.8);
    let curWrap = normalizeWrapMode(wrap.getAttribute('data-wrap-mode') || 'in_line');
    let didDrag = false;

    const onMove = (mEv) => {
      const dx = mEv.clientX - startX;
      const dy = mEv.clientY - startY;
      if (!didDrag && Math.hypot(dx, dy) < 5) return;
      didDrag = true;
      wrap.classList.add('sig-el-dragging');
      if (curWrap === 'in_line') {
        curWrap = 'front';
        syncSigToolbarActiveState(wrap, role);
      }
      let nextOx = roundNum(origOx + dx / pxPerCm, 2);
      let nextOy = roundNum(origOy + dy / pxPerCm, 2);
      applySigWrapVisuals(wrap, role, curWrap, nextOx, nextOy);

      if (sheet && !mEv.altKey) {
        const sheetRect = sheet.getBoundingClientRect();
        const wrapRect = wrap.getBoundingClientRect();
        const targets = collectSheetSnapTargets(sheet, sheetRect);
        const { snapDx, snapDy } = computeCanvasSnapAdjustment(sheet, sheetRect, wrapRect, targets, 7);
        if (snapDx !== 0 || snapDy !== 0) {
          nextOx = roundNum(nextOx + snapDx / pxPerCm, 2);
          nextOy = roundNum(nextOy + snapDy / pxPerCm, 2);
          applySigWrapVisuals(wrap, role, curWrap, nextOx, nextOy);
        }
      } else if (sheet) {
        clearCanvasSnapGuides(sheet);
      }
      positionSigToolbar(wrap);
    };

    const onEnd = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onEnd);
      wrap.classList.remove('sig-el-dragging');
      if (sheet) clearCanvasSnapGuides(sheet);
      if (didDrag) {
        const oxCm = Number(wrap.getAttribute('data-ox-cm') || 0);
        const oyCm = Number(wrap.getAttribute('data-oy-cm') || 0);
        const table = wrap.closest('table[data-smart-role="signature"], table.smart-sig-table');
        onMutate?.('sig-move', { role, wrapMode: curWrap, oxCm, oyCm, table, wrap });
      }
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onEnd);
  });
}
