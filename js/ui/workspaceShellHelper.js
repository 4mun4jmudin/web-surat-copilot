/**
 * workspaceShellHelper.js - Komponen Reusable Enterprise Editor Shell
 * Menyediakan:
 * 1. Persisted drag-to-resize & collapse/expand untuk Document Navigation Panel & AI Copilot Panel
 * 2. Horizontal & Vertical CM Rulers akurat mengikuti ukuran kertas, margin, orientasi, dan zoom
 * 3. Contextual Floating Selection Toolbar saat teks diseleksi di kanvas
 * 4. Ribbon Collapse/Expand & Focus Mode & Fullscreen Editing
 * 5. Sinkronisasi nama dokumen aktif & status autosave dengan Application Header
 * 6. Ekstraksi outline/heading dokumen untuk tab Struktur di panel Navigasi
 */

import { uiIcon } from './icons.js';

const STORAGE_KEYS = {
  navWidth: 'docbuilder_ui_nav_width_v1',
  navCollapsed: 'docbuilder_ui_nav_collapsed_v1',
  copilotWidth: 'docbuilder_ui_copilot_width_v1',
  copilotPinned: 'docbuilder_ui_copilot_pinned_v1',
  ribbonCollapsed: 'docbuilder_ui_ribbon_collapsed_v1'
};

function safeReadStorage(key, fallback = null) {
  try {
    const val = localStorage.getItem(key);
    return val === null ? fallback : val;
  } catch {
    return fallback;
  }
}

function safeWriteStorage(key, value) {
  try {
    localStorage.setItem(key, String(value));
  } catch {}
}

export function getPersistedPanelPrefs() {
  const navW = Number(safeReadStorage(STORAGE_KEYS.navWidth, '204'));
  const copilotW = Number(safeReadStorage(STORAGE_KEYS.copilotWidth, '368'));
  return {
    navWidth: Number.isFinite(navW) ? Math.max(168, Math.min(300, navW)) : 204,
    navCollapsed: safeReadStorage(STORAGE_KEYS.navCollapsed, 'false') === 'true',
    copilotWidth: Number.isFinite(copilotW) ? Math.max(310, Math.min(540, copilotW)) : 368,
    copilotPinned: safeReadStorage(STORAGE_KEYS.copilotPinned, 'false') === 'true',
    ribbonCollapsed: safeReadStorage(STORAGE_KEYS.ribbonCollapsed, 'false') === 'true'
  };
}

export function saveNavCollapsed(collapsed) {
  safeWriteStorage(STORAGE_KEYS.navCollapsed, collapsed ? 'true' : 'false');
}

export function saveCopilotPinned(pinned) {
  safeWriteStorage(STORAGE_KEYS.copilotPinned, pinned ? 'true' : 'false');
}

export function saveRibbonCollapsed(collapsed) {
  safeWriteStorage(STORAGE_KEYS.ribbonCollapsed, collapsed ? 'true' : 'false');
}

/**
 * Menghubungkan drag-to-resize handle untuk panel kiri (Navigasi) atau kanan (AI Copilot).
 */
export function attachPanelResizer({
  handleEl,
  panelEl,
  side = 'left', // 'left' | 'right'
  minWidth = 170,
  maxWidth = 320,
  storageKey = STORAGE_KEYS.navWidth,
  onResize = null
}) {
  if (!handleEl || !panelEl) return;
  let dragging = false;
  let startX = 0;
  let startWidth = 0;

  const onPointerMove = (e) => {
    if (!dragging) return;
    const dx = e.clientX - startX;
    const rawNext = side === 'left' ? startWidth + dx : startWidth - dx;
    const maxSafe = Math.min(maxWidth, Math.floor(window.innerWidth * 0.44));
    const clamped = Math.max(minWidth, Math.min(maxSafe, Math.round(rawNext)));
    panelEl.style.width = `${clamped}px`;
    panelEl.style.flexBasis = `${clamped}px`;
    if (typeof onResize === 'function') onResize(clamped);
  };

  const onPointerUp = () => {
    if (!dragging) return;
    dragging = false;
    handleEl.classList.remove('is-dragging');
    document.body.classList.remove('ws-is-resizing');
    window.removeEventListener('pointermove', onPointerMove);
    window.removeEventListener('pointerup', onPointerUp);
    const finalW = Math.round(panelEl.getBoundingClientRect().width);
    if (finalW >= minWidth) {
      safeWriteStorage(storageKey, finalW);
    }
  };

  handleEl.addEventListener('pointerdown', (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    dragging = true;
    startX = e.clientX;
    startWidth = Math.round(panelEl.getBoundingClientRect().width) || minWidth;
    handleEl.classList.add('is-dragging');
    document.body.classList.add('ws-is-resizing');
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  });
}

export function getPaperDimensionsCm(paperSize = 'a4', orientation = 'portrait') {
  const p = String(paperSize || 'a4').toLowerCase();
  let w = 21.0;
  let h = 29.7;
  if (p === 'f4') { w = 21.5; h = 33.0; }
  else if (p === 'letter') { w = 21.59; h = 27.94; }
  else if (p === 'legal') { w = 21.59; h = 35.56; }
  if (String(orientation || 'portrait').toLowerCase() === 'landscape') {
    return { widthCm: h, heightCm: w };
  }
  return { widthCm: w, heightCm: h };
}

/**
 * Menyelaraskan lebar & tinggi layout wrapper zoom agar paper + horizontal/vertical ruler
 * tetap sejajar presisi tanpa overlap atau potongan scroll pada zoom 50%–150%.
 */
export function syncZoomedPaperBox({
  zoomBoxEl,
  stackEl,
  paperSize = 'a4',
  orientation = 'portrait',
  zoom = 1
} = {}) {
  if (!zoomBoxEl || !stackEl) return;
  const { widthCm } = getPaperDimensionsCm(paperSize, orientation);
  const baseWidthPx = Math.round(widthCm * 37.795);
  const scaledW = Math.round(baseWidthPx * zoom);
  zoomBoxEl.style.width = `${scaledW}px`;
  stackEl.style.width = `${baseWidthPx}px`;
  stackEl.style.transformOrigin = 'top left';
  requestAnimationFrame(() => {
    if (!zoomBoxEl.isConnected || !stackEl.isConnected) return;
    const rawH = stackEl.offsetHeight || stackEl.scrollHeight || 0;
    if (rawH > 0) {
      zoomBoxEl.style.minHeight = `${Math.ceil(rawH * zoom)}px`;
    }
  });
}

/**
 * Merender Penggaris Horizontal CM (akurat sesuai kertas, margin kiri/kanan, & zoom)
 */
export function renderHorizontalCmRuler(rulerEl, {
  paperSize = 'a4',
  orientation = 'portrait',
  margins = { left: 2.5, right: 2.0 },
  zoom = 1
} = {}) {
  if (!rulerEl) return;
  const { widthCm } = getPaperDimensionsCm(paperSize, orientation);
  const leftM = Number(margins?.left ?? 2.5);
  const rightM = Number(margins?.right ?? 2.0);
  const zoomPxPerCm = 37.795 * zoom;
  rulerEl.style.width = `${Math.round(widthCm * zoomPxPerCm)}px`;

  const ticks = [];
  const totalHalfSteps = Math.floor(widthCm * 2);
  for (let s = 0; s <= totalHalfSteps; s++) {
    const cm = s / 2;
    const pct = (cm / widthCm) * 100;
    const isMajor = s % 2 === 0;
    ticks.push(
      `<span class="wcr-tick ${isMajor ? 'is-major' : ''}" style="left:${pct.toFixed(2)}%;">${isMajor && cm > 0 && cm < widthCm ? `<i>${cm}</i>` : ''}</span>`
    );
  }
  const leftPct = Math.min(45, (leftM / widthCm) * 100);
  const rightPct = Math.min(45, (rightM / widthCm) * 100);
  rulerEl.innerHTML = `
    <div class="wcr-margin-shade is-left" style="width:${leftPct.toFixed(2)}%;" title="Margin Kiri: ${leftM} cm"></div>
    <div class="wcr-margin-shade is-right" style="width:${rightPct.toFixed(2)}%;" title="Margin Kanan: ${rightM} cm"></div>
    ${ticks.join('')}
    <span class="wcr-marker is-left" style="left:${leftPct.toFixed(2)}%;" title="Batas Margin Kiri (${leftM} cm)"></span>
    <span class="wcr-marker is-right" style="right:${rightPct.toFixed(2)}%;" title="Batas Margin Kanan (${rightM} cm)"></span>
  `;
}

/**
 * Merender Penggaris Vertikal CM di samping kertas dokumen
 */
export function renderVerticalCmRuler(vRulerEl, {
  paperSize = 'a4',
  orientation = 'portrait',
  margins = { top: 2.0, bottom: 2.0 },
  zoom = 1
} = {}) {
  if (!vRulerEl) return;
  const { heightCm } = getPaperDimensionsCm(paperSize, orientation);
  const topM = Number(margins?.top ?? 2.0);
  const bottomM = Number(margins?.bottom ?? 2.0);
  const zoomPxPerCm = 37.795 * zoom;
  vRulerEl.style.height = `${Math.round(heightCm * zoomPxPerCm)}px`;

  const ticks = [];
  const totalHalfSteps = Math.floor(heightCm * 2);
  for (let s = 0; s <= totalHalfSteps; s++) {
    const cm = s / 2;
    const pct = (cm / heightCm) * 100;
    const isMajor = s % 2 === 0;
    ticks.push(
      `<span class="wvr-tick ${isMajor ? 'is-major' : ''}" style="top:${pct.toFixed(2)}%;">${isMajor && cm > 0 && cm < heightCm ? `<i>${cm}</i>` : ''}</span>`
    );
  }
  const topPct = Math.min(40, (topM / heightCm) * 100);
  const bottomPct = Math.min(40, (bottomM / heightCm) * 100);
  vRulerEl.innerHTML = `
    <div class="wvr-margin-shade is-top" style="height:${topPct.toFixed(2)}%;" title="Margin Atas: ${topM} cm"></div>
    <div class="wvr-margin-shade is-bottom" style="height:${bottomPct.toFixed(2)}%;" title="Margin Bawah: ${bottomM} cm"></div>
    ${ticks.join('')}
  `;
}

/**
 * Mengekstrak daftar heading / struktur dokumen dari DOM kanvas
 */
export function extractDocumentOutline(rootEl, { pageSelector = '.smart-editable-page' } = {}) {
  if (!rootEl) return [];
  const items = [];
  const pages = [...rootEl.querySelectorAll(pageSelector)];
  const targets = pages.length > 0 ? pages : [rootEl];

  targets.forEach((pageEl, pageIdx) => {
    const nodes = pageEl.querySelectorAll('h1, h2, h3, h4, .font-title, p, div');
    nodes.forEach((node) => {
      if (node.closest('table') || node.closest('.no-print')) return;
      const tag = node.tagName.toLowerCase();
      const rawText = (node.innerText || node.textContent || '').replace(/\s+/g, ' ').trim();
      if (!rawText || rawText.length < 3 || rawText.length > 140) return;

      let level = 0;
      if (tag === 'h1' || node.classList.contains('font-title')) level = 1;
      else if (tag === 'h2') level = 2;
      else if (tag === 'h3' || tag === 'h4') level = 3;
      else if (tag === 'p' || tag === 'div') {
        const directBold = node.querySelector('strong, b');
        const isAllCapsHeading = rawText.length <= 70 && rawText === rawText.toUpperCase() && /[A-Z]{4,}/.test(rawText);
        const isNumberedSection = /^([IVX]+\.|[A-Z]\.|BAB\s|LAMPIRAN\s|SURAT\s)/i.test(rawText) && rawText.length <= 85;
        if (isAllCapsHeading && (directBold || node.style?.textAlign === 'center')) {
          level = 1;
        } else if (isNumberedSection && (directBold || isAllCapsHeading)) {
          level = 2;
        }
      }

      if (level > 0) {
        if (items.some(it => it.el === node || (it.pageIdx === pageIdx && it.text === rawText))) return;
        items.push({
          id: `outline-${pageIdx}-${items.length}`,
          level,
          text: rawText,
          pageIdx,
          el: node
        });
      }
    });
  });

  return items.slice(0, 60);
}

/**
 * Memasang Contextual Floating Selection Toolbar saat pengguna menyeleksi teks di editor
 */
export function attachFloatingSelectionToolbar({
  scopeEl,
  onCommand = null,
  onAskAiSelection = null
}) {
  if (!scopeEl) return () => {};

  let bar = document.getElementById('ws-floating-selection-toolbar');
  if (!bar) {
    bar = document.createElement('div');
    bar.id = 'ws-floating-selection-toolbar';
    bar.className = 'ws-float-sel-bar hidden no-print';
    bar.setAttribute('role', 'toolbar');
    bar.setAttribute('aria-label', 'Pemformatan teks terpilih');
    bar.innerHTML = `
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="bold" title="Tebal (Ctrl+B)" aria-label="Tebal"><strong>B</strong></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="italic" title="Miring (Ctrl+I)" aria-label="Miring"><em>I</em></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="underline" title="Garis Bawah (Ctrl+U)" aria-label="Garis Bawah"><u>U</u></button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyLeft" title="Rata Kiri" aria-label="Rata Kiri">${uiIcon('alignLeft', 14)}</button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyCenter" title="Rata Tengah" aria-label="Rata Tengah">${uiIcon('alignCenter', 14)}</button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyFull" title="Rata Kiri-Kanan" aria-label="Rata Kiri-Kanan">${uiIcon('alignJustify', 14)}</button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="hiliteColor" data-fsb-val="#fef08a" title="Sorot Kuning" aria-label="Sorot Kuning"><span class="ws-fsb-hl">ab</span></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="removeFormat" title="Bersihkan Format" aria-label="Bersihkan Format">${uiIcon('eraser', 14)}</button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-ai-btn" data-fsb-ai="1" title="Edit teks terpilih menggunakan AI Copilot" aria-label="Edit dengan AI">
        ${uiIcon('sparkle', 13)} <span>AI Edit</span>
      </button>
    `;
    document.body.appendChild(bar);
  }

  let savedText = '';
  let hideTimer = null;

  const hideBar = () => {
    bar.classList.add('hidden');
  };

  const positionBar = () => {
    if (!scopeEl.isConnected) {
      hideBar();
      return;
    }
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
      hideBar();
      return;
    }
    const selectedText = sel.toString().trim();
    if (!selectedText || selectedText.length < 1) {
      hideBar();
      return;
    }
    const anchorEl = sel.anchorNode?.nodeType === 1 ? sel.anchorNode : sel.anchorNode?.parentElement;
    if (!anchorEl || !scopeEl.contains(anchorEl) || !anchorEl.closest('[contenteditable="true"]')) {
      hideBar();
      return;
    }
    savedText = selectedText;
    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    if (!rect || (rect.width === 0 && rect.height === 0)) {
      hideBar();
      return;
    }

    // Tandai tombol aktif
    bar.querySelectorAll('[data-fsb-cmd]').forEach((b) => {
      const cmd = b.dataset.fsbCmd;
      let active = false;
      try { active = Boolean(document.queryCommandState(cmd)); } catch {}
      b.classList.toggle('is-active', active);
    });

    bar.classList.remove('hidden');
    const barRect = bar.getBoundingClientRect();
    const top = Math.max(8, rect.top - barRect.height - 10);
    const left = Math.max(10, Math.min(window.innerWidth - barRect.width - 10, rect.left + (rect.width / 2) - (barRect.width / 2)));
    bar.style.top = `${Math.round(top)}px`;
    bar.style.left = `${Math.round(left)}px`;
  };

  const onMouseDownBar = (e) => {
    e.preventDefault();
  };

  const onClickBar = (e) => {
    const cmdBtn = e.target.closest('[data-fsb-cmd]');
    if (cmdBtn) {
      const cmd = cmdBtn.dataset.fsbCmd;
      const val = cmdBtn.dataset.fsbVal || null;
      if (typeof onCommand === 'function') onCommand(cmd, val);
      else document.execCommand(cmd, false, val);
      setTimeout(positionBar, 20);
      return;
    }
    const aiBtn = e.target.closest('[data-fsb-ai]');
    if (aiBtn) {
      hideBar();
      if (typeof onAskAiSelection === 'function') {
        onAskAiSelection(savedText);
      }
    }
  };

  const onSelectionCheck = () => {
    if (hideTimer) clearTimeout(hideTimer);
    hideTimer = setTimeout(positionBar, 40);
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') hideBar();
  };

  bar.addEventListener('mousedown', onMouseDownBar);
  bar.addEventListener('click', onClickBar);
  document.addEventListener('selectionchange', onSelectionCheck);
  scopeEl.addEventListener('mouseup', onSelectionCheck);
  document.addEventListener('keydown', onKeyDown);

  return () => {
    bar.removeEventListener('mousedown', onMouseDownBar);
    bar.removeEventListener('click', onClickBar);
    document.removeEventListener('selectionchange', onSelectionCheck);
    scopeEl.removeEventListener('mouseup', onSelectionCheck);
    document.removeEventListener('keydown', onKeyDown);
    hideBar();
  };
}

/**
 * Memberitahu Application Header mengenai judul dokumen aktif & status autosave
 */
export function dispatchHeaderDocMeta({
  title = '',
  saveStatus = 'Tersimpan otomatis',
  saveState = 'saved', // 'saved' | 'saving' | 'unsaved' | 'offline'
  editorKind = 'smart-canvas'
} = {}) {
  if (typeof window === 'undefined') return;
  window.dispatchEvent(new CustomEvent('docbuilder:header-doc-sync', {
    detail: { title, saveStatus, saveState, editorKind }
  }));
}

/**
 * Portal + Fixed-Position Ribbon Popover Manager
 * Mengatasi clipping dari overflow-x: auto pada .ws-ribbon-body dan z-index stacking context
 * sehingga menu Margin, Inden/Spasi Paragraf, maupun menu sisip selalu tampil di depan kanvas.
 */
let activeFixedPopoverState = null;

function positionFixedRibbonPopover(anchorBtn, menuEl, options = {}) {
  if (!anchorBtn || !menuEl || !anchorBtn.isConnected || !menuEl.isConnected) return;
  const gap = Number(options.gap ?? 6);
  const pad = Number(options.viewportPadding ?? 10);
  const anchorRect = anchorBtn.getBoundingClientRect();
  const vw = window.innerWidth || document.documentElement.clientWidth || 1280;
  const vh = window.innerHeight || document.documentElement.clientHeight || 720;

  menuEl.style.position = 'fixed';
  menuEl.style.zIndex = '9600';
  menuEl.style.right = 'auto';
  menuEl.style.bottom = 'auto';
  menuEl.style.maxWidth = `${Math.max(220, vw - pad * 2)}px`;
  menuEl.style.maxHeight = `${Math.max(180, vh - pad * 2)}px`;

  // Ukur dimensi alami popover setelah terlihat
  const menuRect = menuEl.getBoundingClientRect();
  const menuW = menuRect.width || 260;
  const menuH = menuRect.height || 240;

  let left = options.align === 'right'
    ? (anchorRect.right - menuW)
    : anchorRect.left;
  left = Math.max(pad, Math.min(vw - menuW - pad, left));

  const spaceBelow = vh - anchorRect.bottom - gap - pad;
  const spaceAbove = anchorRect.top - gap - pad;
  let top = anchorRect.bottom + gap;
  let maxH = Math.max(160, spaceBelow);

  if (spaceBelow < menuH && spaceAbove > spaceBelow) {
    top = Math.max(pad, anchorRect.top - Math.min(menuH, spaceAbove) - gap);
    maxH = Math.max(160, spaceAbove);
  }

  menuEl.style.left = `${Math.round(left)}px`;
  menuEl.style.top = `${Math.round(top)}px`;
  menuEl.style.maxHeight = `${Math.round(maxH)}px`;
}

export function closeFixedRibbonPopover(menuEl = null) {
  const st = activeFixedPopoverState;
  if (!st) return;
  if (menuEl && st.menuEl !== menuEl) {
    menuEl.classList.add('hidden');
    menuEl.classList.remove('ws-fixed-popover');
    return;
  }

  activeFixedPopoverState = null;
  document.removeEventListener('click', st.onDocClick, true);
  document.removeEventListener('keydown', st.onKeyDown, true);
  window.removeEventListener('resize', st.onViewportChange);
  window.removeEventListener('scroll', st.onViewportChange, true);

  st.menuEl.classList.add('hidden');
  st.menuEl.classList.remove('ws-fixed-popover');
  st.menuEl.style.position = '';
  st.menuEl.style.top = '';
  st.menuEl.style.left = '';
  st.menuEl.style.right = '';
  st.menuEl.style.bottom = '';
  st.menuEl.style.zIndex = '';
  st.menuEl.style.maxWidth = '';
  st.menuEl.style.maxHeight = '';

  if (st.anchorBtn?.isConnected) {
    st.anchorBtn.setAttribute('aria-expanded', 'false');
    st.anchorBtn.classList.remove('is-popover-open');
  }

  // Kembalikan ke induk asli bila induk masih terpasang di DOM; jika tidak, hapus agar tidak yatim
  if (st.origParent && st.origParent.isConnected) {
    if (st.origNextSibling && st.origNextSibling.parentNode === st.origParent) {
      st.origParent.insertBefore(st.menuEl, st.origNextSibling);
    } else {
      st.origParent.appendChild(st.menuEl);
    }
  } else if (st.menuEl.parentNode === document.body) {
    st.menuEl.remove();
  }
}

export function closeAllFixedRibbonPopovers() {
  closeFixedRibbonPopover();
}

export function toggleFixedRibbonPopover(anchorBtn, menuEl, options = {}) {
  if (!anchorBtn || !menuEl) return false;
  const alreadyOpen = Boolean(
    activeFixedPopoverState &&
    activeFixedPopoverState.menuEl === menuEl &&
    !menuEl.classList.contains('hidden')
  );
  closeFixedRibbonPopover();
  if (alreadyOpen) return false;

  const origParent = menuEl.parentNode;
  const origNextSibling = menuEl.nextSibling;

  if (typeof document !== 'undefined' && document.body && menuEl.parentNode !== document.body) {
    document.body.appendChild(menuEl);
  }

  menuEl.classList.add('ws-fixed-popover');
  menuEl.classList.remove('hidden');
  anchorBtn.setAttribute('aria-expanded', 'true');
  anchorBtn.classList.add('is-popover-open');

  positionFixedRibbonPopover(anchorBtn, menuEl, options);

  const onDocClick = (e) => {
    if (!anchorBtn.isConnected) {
      closeFixedRibbonPopover(menuEl);
      return;
    }
    if (menuEl.contains(e.target) || anchorBtn.contains(e.target)) return;
    closeFixedRibbonPopover(menuEl);
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') {
      closeFixedRibbonPopover(menuEl);
      try { anchorBtn.focus(); } catch {}
    }
  };

  const onViewportChange = (e) => {
    if (!anchorBtn.isConnected) {
      closeFixedRibbonPopover(menuEl);
      return;
    }
    if (e?.type === 'scroll' && e.target && menuEl.contains(e.target)) {
      return;
    }
    positionFixedRibbonPopover(anchorBtn, menuEl, options);
  };

  activeFixedPopoverState = {
    anchorBtn,
    menuEl,
    origParent,
    origNextSibling,
    onDocClick,
    onKeyDown,
    onViewportChange
  };

  setTimeout(() => {
    if (activeFixedPopoverState?.menuEl === menuEl) {
      document.addEventListener('click', onDocClick, true);
      document.addEventListener('keydown', onKeyDown, true);
      window.addEventListener('resize', onViewportChange);
      window.addEventListener('scroll', onViewportChange, true);
    }
  }, 0);

  return true;
}

/**
 * Toggle layar penuh browser dengan aman
 */
export async function toggleAppFullscreen() {
  try {
    if (!document.fullscreenElement) {
      await document.documentElement.requestFullscreen();
      return true;
    } else {
      await document.exitFullscreen();
      return false;
    }
  } catch {
    return Boolean(document.fullscreenElement);
  }
}

export { STORAGE_KEYS };
