/**
 * SolinProToolbar v1.0
 * ═══════════════════════════════════════════════════════════════
 * Microsoft Word / CKEditor 5 level rich text toolbar.
 * Fully self-contained — detects existing Quill instances,
 * injects a professional toolbar above them, then hooks into
 * Quill's API for every formatting operation.
 *
 * Integration (add 2 lines to your HTML, anywhere after Quill init):
 *   <link rel="stylesheet" href="toolbar.css">
 *   <script src="toolbar.js"></script>
 *
 * Plugin System: window.SolinProToolbar.registerPlugin(name, fn)
 * Command System: window.SolinProToolbar.execCommand(editorId, cmd, val)
 * ═══════════════════════════════════════════════════════════════
 */

(function (global) {
  'use strict';

  /* ════════════════════════════════════════════════════════════
     CONSTANTS
  ════════════════════════════════════════════════════════════ */
  const COLORS = [
    '#000','#111','#333','#555','#777','#999','#bbb','#ddd','#f5f5f5','#fff',
    '#eb2323','#c41111','#9d0000','#ff5555','#ff8888',
    '#278e43','#1a6b2f','#0d4a1c','#5db87a','#8ed4a2',
    '#fdb913','#e6a510','#cf9007','#f7c740','#fad875',
    '#6c63ff','#5a52e0','#3d35c4','#9b94ff','#bdb8ff',
    '#ff0000','#ff8800','#ffff00','#00ff00','#00ffff',
    '#0000ff','#ff00ff','#e040fb','#40c4ff','#dc143c',
  ];

  const FONTS = [
    // System / Web
    { label: 'Inter (Default)',    value: 'Inter, Tahoma, sans-serif' },
    { label: 'Tahoma',             value: 'Tahoma, sans-serif' },
    { label: 'Arial',              value: 'Arial, sans-serif' },
    { label: 'Georgia',            value: 'Georgia, serif' },
    { label: 'Times New Roman',    value: '"Times New Roman", serif' },
    { label: 'Courier New',        value: '"Courier New", monospace' },
    { label: 'Verdana',            value: 'Verdana, sans-serif' },
    // Kurdish — Rabar family
    { label: '— Rabar 001 (Bold)', value: "'Rabar_001', 'Tahoma', sans-serif" },
    { label: '— Rabar 022',        value: "'Rabar_022', 'Tahoma', sans-serif" },
    { label: '— Rabar 023 (Bold)', value: "'Rabar_023', 'Tahoma', sans-serif" },
    // Kurdish — NRT family
    { label: '— NRT Regular',      value: "'NRT Reg', 'Tahoma', sans-serif" },
    { label: '— NRT Bold',         value: "'NRT', 'Tahoma', sans-serif" },
    // Kurdish — Bahij Nazanin
    { label: '— Bahij Nazanin',    value: "'Bahij Nazanin', 'Times New Roman', serif" },
    // Kurdish — XB Niloofar
    { label: '— XB Niloofar',      value: "'XB Niloofar', 'Times New Roman', serif" },
  ];

  const SIZES = [8,9,10,11,12,14,16,18,20,24,28,32,36,48,60,72];

  const LINE_HEIGHTS = [1, 1.15, 1.5, 1.8, 2, 2.5, 3];

  /* ──────────────────────────────────────────────────────────────
     Patch Quill's built-in size StyleAttributor so it accepts ANY
     pixel value (not just the default whitelist of 3 values).
     We also register font-family and line-height as StyleAttributors
     so formatText() can apply them without the MutationObserver
     stripping the result.
  ────────────────────────────────────────────────────────────── */
  (function patchQuillFormats() {
    try {
      var Q = window.Quill;
      if (!Q) return;

      // 1. Size format — built-in but has a tiny whitelist; null = allow all
      var SizeStyle = Q.import('attributors/style/size');
      if (SizeStyle) {
        SizeStyle.whitelist = null; // allow any px value
        Q.register(SizeStyle, true);
      }

      // 2. Font-family StyleAttributor (not built-in by default in Quill 2)
      var Parchment = Q.import('parchment');
      var SA = Parchment.StyleAttributor;
      var scope = Parchment.Scope.INLINE;
      try {
        var FFStyle = new SA('font-family', 'font-family', { scope: scope });
        Q.register(FFStyle, true);
      } catch(e) {}

      // 3. Line-height StyleAttributor
      try {
        var LHStyle = new SA('line-height', 'line-height', { scope: scope });
        Q.register(LHStyle, true);
      } catch(e) {}

    } catch(e) { /* toolbar loaded before Quill — _ensureFormats() will retry */ }
  })();

  const SPECIAL_CHARS = [
    { label: 'Kurdish Arabic / \u06a9\u0648\u0648\u0631\u062f\u06cc \u0639\u06d5\u0631\u06d5\u0628\u06cc',
      chars: '\u0626 \u0627 \u0628 \u067e \u062a \u062b \u062c \u0686 \u062d \u062e \u062f \u0630 \u0631 \u0632 \u0698 \u0633 \u0634 \u0635 \u0636 \u0637 \u0638 \u0639 \u063a \u0641 \u06a4 \u0642 \u06a9 \u06af \u0644 \u06b5 \u0645 \u0646 \u0647 \u06be \u0648 \u0648\u0648 \u06cc \u06ce \u06c6 \u0695'.split(' ') },
    { label: 'Kurdish Latin / \u06a9\u0648\u0648\u0631\u062f\u06cc \u0644\u0627\u062a\u06cc\u0646\u06cc',
      chars: ['\xe7','\u015f','\xea','\xee','\xfb','\u1e3b','\u1e5f','\u02bf','x\u0331','\u1e96'] },
    { label: 'Punctuation',
      chars: ['\u2014','\u2013','\u2026','\u00ab','\u00bb','\u2039','\u203a','\u201c','\u201d','\u2018','\u2019','\u201e','\u201f','\u201a','\u201b'] },
    { label: 'Math & Symbols',
      chars: ['\xa9','\xae','\u2122','\u20ac','\xa3','\xa5','\xb0','\xb1','\xd7','\xf7','\u221a','\u221e','\u2260','\u2248','\u2264','\u2265','\u2192','\u2190','\u2191','\u2193','\u2194','\u21d2','\u21d0','\u21d4'] },
    { label: 'Emoji / \u0626\u06cc\u0645\u06c6\u062c\u06cc',
      chars: ['\u2b50','\u2713','\u2717','\u2666','\u2660','\u2665','\u2663','\u2605','\u2606','\u2714','\u2718','\u26a1','\ud83d\udd25','\ud83d\udca1','\ud83d\udccc','\ud83d\udcd0','\ud83d\udd17','\ud83d\udcdd','\ud83d\udcac','\ud83c\udfaf'] },
  ];

  // one active popup at a time
  let _openPopup = null;

  /* ════════════════════════════════════════════════════════════
     UTILITY: close all open popups
  ════════════════════════════════════════════════════════════ */
  function closeAllPopups() {
    if (_openPopup) { _openPopup.classList.remove('spt-visible'); _openPopup = null; }
    document.querySelectorAll('.spt-dd-btn.spt-open').forEach(b => b.classList.remove('spt-open'));
  }
  document.addEventListener('mousedown', function(e) {
    if (_openPopup && !_openPopup.contains(e.target) && !e.target.closest('.spt-dd-btn') && !e.target.closest('.spt-btn'))
      closeAllPopups();
  });

  /* ════════════════════════════════════════════════════════════
     UTILITY: Position popup near anchor
  ════════════════════════════════════════════════════════════ */
  function positionPopup(pop, anchor) {
    const r = anchor.getBoundingClientRect();
    pop.style.position = 'fixed';
    pop.style.top  = (r.bottom + 3) + 'px';
    pop.style.left = r.left + 'px';
    requestAnimationFrame(function() {
      const pr = pop.getBoundingClientRect();
      if (pr.right  > window.innerWidth  - 8) pop.style.left = (window.innerWidth  - pr.width  - 8) + 'px';
      if (pr.bottom > window.innerHeight - 8) pop.style.top  = (r.top - pr.height - 3) + 'px';
    });
  }

  /* ════════════════════════════════════════════════════════════
     UTILITY: open popup helper
  ════════════════════════════════════════════════════════════ */
  function openPopup(pop, anchor, toggleBtn) {
    const already = pop.classList.contains('spt-visible');
    closeAllPopups();
    if (already) return;
    document.body.appendChild(pop); // move to body for correct fixed positioning
    pop.classList.add('spt-visible');
    _openPopup = pop;
    positionPopup(pop, anchor);
    if (toggleBtn) toggleBtn.classList.add('spt-open');
  }

  /* ════════════════════════════════════════════════════════════
     DOM FACTORIES
  ════════════════════════════════════════════════════════════ */
  function el(tag, cls, html) {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (html !== undefined) e.innerHTML = html;
    return e;
  }

  function sep() { return el('span', 'spt-sep'); }

  function mkBtn(icon, title, onClick, cmd) {
    const b = el('button', 'spt-btn');
    b.type = 'button';
    b.title = title;
    b.dataset.cmd = cmd || '';
    b.innerHTML = `<span class="spt-ic">${icon}</span>`;
    b.addEventListener('mousedown', e => e.preventDefault());
    b.addEventListener('click', e => { e.preventDefault(); onClick(); });
    return b;
  }

  /* ════════════════════════════════════════════════════════════
     CLASS SolinProToolbar
  ════════════════════════════════════════════════════════════ */
  function SolinProToolbar(quillInstance, wrapperEl) {
    if (!quillInstance || !wrapperEl) return;
    this.q    = quillInstance;
    this.wrap = wrapperEl;
    this._fs  = false;
    this._src = false;
    this._findOpen = false;
    this._plugins  = {};

    this._init();
  }

  SolinProToolbar.prototype = {

    _init: function() {
      // replace Quill's own toolbar
      const existing = this.wrap.querySelector('.ql-toolbar');
      if (existing) existing.remove();

      // wrap container
      this.wrap.classList.add('spt-wrap');

      // find bar
      this._findBar = el('div', 'spt-find-bar');
      this._buildFindBar();

      // source textarea
      this._srcEl = el('textarea', 'spt-src');
      this._srcEl.placeholder = 'Source HTML…';

      // main toolbar
      this._tbEl = el('div', 'spt-toolbar');
      this._buildToolbar();

      // inject: toolbar → find bar → source → (existing ql-container)
      const qlCont = this.wrap.querySelector('.ql-container');
      if (qlCont) {
        this.wrap.insertBefore(this._findBar, qlCont);
        this.wrap.insertBefore(this._srcEl, qlCont);
        this.wrap.insertBefore(this._tbEl, this._findBar);
      } else {
        this.wrap.prepend(this._srcEl);
        this.wrap.prepend(this._findBar);
        this.wrap.prepend(this._tbEl);
      }

      // bind selection change → state sync + save last known range
      const self = this;
      this._savedRange = null;
      self.q.on('selection-change', function(range) {
        if (range) self._savedRange = range;   // save whenever editor has an active selection
        self._syncState();
      });
      // Also save on mouseup inside the editor (catches drag-select)
      self.q.root.addEventListener('mouseup', function() {
        var r = self.q.getSelection();
        if (r) self._savedRange = r;
      });
      // Also save when the editor blurs so toolbar actions can use it
      self.q.root.addEventListener('blur', function() {
        var r = self.q.getSelection();
        if (r) self._savedRange = r;
      }, true);
      document.addEventListener('selectionchange', function() {
        if (self.q.root.contains(document.activeElement) || self.q.root === document.activeElement) self._syncState();
      });

      // keyboard shortcut: Ctrl+K → link dialog
      document.addEventListener('keydown', function(e) {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k' && self.q.hasFocus()) {
          e.preventDefault();
          self._linkDlg();
        }
      });
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR CONSTRUCTION
    ───────────────────────────────────────────────────────── */
    _buildToolbar: function() {
      const T = this._tbEl;
      const self = this;

      /* History */
      T.append(
        mkBtn('↩', 'Undo (Ctrl+Z)',  () => { self.q.root.focus(); document.execCommand('undo'); }),
        mkBtn('↪', 'Redo (Ctrl+Y)',  () => { self.q.root.focus(); document.execCommand('redo'); }),
        sep(),
      );

      /* Heading / Style */
      const headItems = [
        { l:'Paragraph', v: false },
        { l:'Heading 1', v: 1, style:'font-size:22px;font-weight:800' },
        { l:'Heading 2', v: 2, style:'font-size:18px;font-weight:700' },
        { l:'Heading 3', v: 3, style:'font-size:15px;font-weight:700' },
        { l:'Heading 4', v: 4, style:'font-size:13px;font-weight:600' },
        { l:'Heading 5', v: 5, style:'font-size:12px;font-weight:600' },
        { l:'Heading 6', v: 6, style:'font-size:10px;font-weight:600' },
        { l:'Blockquote', v:'blockquote', style:'font-style:italic;padding-left:10px;border-left:3px solid #6c63ff' },
        { l:'Code Block', v:'code-block', style:'font-family:monospace' },
      ];
      const headDd = this._mkDropdown('Paragraph', headItems, (item) => {
        if (item.v === 'blockquote') { self.q.format('blockquote', true); }
        else if (item.v === 'code-block') { self.q.format('code-block', true); }
        else { self.q.format('header', item.v); }
      }, 150);
      this._headLbl = headDd.labelEl;
      T.append(headDd.wrap, sep());

      /* Font Family */
      const fontDd = this._mkDropdown('Font', FONTS.map(f => ({ l: f.label, v: f.value, style: `font-family:${f.value}` })),
        (item) => { self._applyInlineStyle('font-family', item.v); }, 185);
      T.append(fontDd.wrap);

      /* Font Size */
      const sizeDd = this._mkDropdown('Size', SIZES.map(s => ({ l: s + 'px', v: s + '', style: `font-size:${Math.min(s,18)}px` })),
        (item) => { self._applyInlineStyle('font-size', item.v + 'px'); }, 80);
      T.append(sizeDd.wrap);

      /* Line Height */
      const lhDd = this._mkDropdown('LH', LINE_HEIGHTS.map(h => ({ l: h + '\xd7', v: h + '' })),
        (item) => { self._applyInlineStyle('line-height', item.v); }, 60);
      T.append(lhDd.wrap, sep());

      /* Inline Formatting */
      self._boldBtn   = mkBtn('<b>B</b>',       'Bold (Ctrl+B)',        () => self._fmt('bold',          !self.q.getFormat().bold), 'bold');
      self._italicBtn = mkBtn('<i>I</i>',       'Italic (Ctrl+I)',      () => self._fmt('italic',        !self.q.getFormat().italic), 'italic');
      self._ulnBtn    = mkBtn('<u>U</u>',       'Underline (Ctrl+U)',   () => self._fmt('underline',     !self.q.getFormat().underline), 'underline');
      self._strikeBtn = mkBtn('<s>S</s>',       'Strikethrough',        () => self._fmt('strike',        !self.q.getFormat().strike), 'strike');
      self._codeBtn   = mkBtn('<code>`</code>', 'Inline Code',          () => self._fmt('code',          !self.q.getFormat().code), 'code');
      self._supBtn    = mkBtn('x<sup>²</sup>',  'Superscript',          () => self._fmt('script',        self.q.getFormat().script === 'super' ? false : 'super'), 'script');
      self._subBtn    = mkBtn('x<sub>₂</sub>',  'Subscript',            () => self._fmt('script',        self.q.getFormat().script === 'sub'   ? false : 'sub'),   'script');
      T.append(self._boldBtn, self._italicBtn, self._ulnBtn, self._strikeBtn, self._codeBtn, self._supBtn, self._subBtn, sep());

      /* Colors */
      T.append(self._mkColorBtn('color',      '🅰', 'Text Color',       '#ff6584'),
               self._mkColorBtn('background', '🖍', 'Highlight Color',  '#fdb913'), sep());

      /* Alignment */
      self._alL = mkBtn('≡', 'Align Left',   () => self._fmt('align', false), 'align');
      self._alC = mkBtn('⋮⋮', 'Center',      () => self._fmt('align', 'center'), 'align');
      self._alR = mkBtn('≡', 'Align Right',  () => self._fmt('align', 'right'),  'align');
      self._alJ = mkBtn('⫼', 'Justify',      () => self._fmt('align', 'justify'), 'align');
      self._alL.title = 'Align Left';   self._alR.title = 'Align Right';
      T.append(self._alL, self._alC, self._alR, self._alJ, sep());

      /* Indent */
      T.append(
        mkBtn('⇥', 'Increase Indent', () => self._fmt('indent', '+1')),
        mkBtn('⇤', 'Decrease Indent', () => self._fmt('indent', '-1')), sep(),
      );

      /* Lists */
      self._olBtn = mkBtn('1.', 'Ordered List',   () => self._fmt('list', self.q.getFormat().list === 'ordered' ? false : 'ordered'), 'list');
      self._ulBtn = mkBtn('•',  'Bullet List',    () => self._fmt('list', self.q.getFormat().list === 'bullet'  ? false : 'bullet'),  'list');
      self._ckBtn = mkBtn('☑',  'Checklist',      () => self._fmt('list', self.q.getFormat().list === 'check'   ? false : 'check'),   'list');
      T.append(self._olBtn, self._ulBtn, self._ckBtn, sep());

      /* Insert row */
      T.append(
        mkBtn('🔗', 'Insert Link (Ctrl+K)',    () => self._linkDlg()),
        mkBtn('🖼', 'Insert Image',            () => self._imgDlg()),
        mkBtn('▶', 'Embed Video',             () => self._videoDlg()),
        self._mkTableBtn(),
        mkBtn('—', 'Horizontal Rule',         () => { self.q.insertText(self.q.getSelection(true).index, '\n'); self._fmt('blockquote', false); self.q.insertEmbed(self.q.getSelection(true).index, 'divider', true); }),
        self._mkCharBtn(), sep(),
      );

      /* Direction */
      T.append(
        mkBtn('⇄', 'Left-to-Right', () => self._fmt('direction', 'rtl' === self.q.getFormat().direction ? false : 'rtl')),
        sep(),
      );

      /* Utilities */
      self._srcBtnEl = mkBtn('&lt;/&gt;', 'Source Code View', () => self._toggleSrc());
      self._fsBtnEl  = mkBtn('⛶',       'Fullscreen (F11)', () => self._toggleFs());
      T.append(
        mkBtn('🔍', 'Find & Replace',   () => self._toggleFind()),
        mkBtn('✗',  'Clear Formatting', () => self.q.removeFormat(0, self.q.getLength())),
        self._srcBtnEl,
        self._fsBtnEl,
      );
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR COMPONENT: DROPDOWN
    ───────────────────────────────────────────────────────── */
    _mkDropdown: function(label, items, onSelect, minWidth) {
      const self = this;
      const wrap = el('div', 'spt-dd-wrap');

      const btn  = el('button', 'spt-dd-btn');
      btn.type   = 'button';
      const labelSpan = el('span', 'spt-dd-label', label);
      const caret = el('span', 'spt-dd-caret', '▾');
      btn.append(labelSpan, caret);

      const menu = el('div', 'spt-pop spt-menu');
      if (minWidth) menu.style.minWidth = minWidth + 'px';

      items.forEach(function(item) {
        const mi = el('div', 'spt-mi', item.l);
        if (item.style) mi.style.cssText = item.style;
        if (item.kbd)   mi.insertAdjacentHTML('beforeend', `<span class="spt-mi-kbd">${item.kbd}</span>`);
        mi.addEventListener('mousedown', e => e.preventDefault());
        mi.addEventListener('click', () => {
          onSelect(item);
          labelSpan.textContent = item.l;
          closeAllPopups();
        });
        menu.appendChild(mi);
      });

      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', e => { e.preventDefault(); openPopup(menu, btn, btn); });

      wrap.append(btn, menu);
      return { wrap, btn, menu, labelEl: labelSpan };
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR COMPONENT: COLOR BUTTON
    ───────────────────────────────────────────────────────── */
    _mkColorBtn: function(format, icon, title, defaultColor) {
      const self = this;
      const wrap = el('div', 'spt-dd-wrap');
      const btn  = el('button', 'spt-btn');
      btn.type   = 'button';
      btn.title  = title;
      btn.style.flexDirection = 'column';
      btn.style.gap = '2px';
      const bar  = el('span', 'spt-cbar');
      bar.style.background = defaultColor;
      btn.innerHTML = icon;
      btn.appendChild(bar);

      const pop  = el('div', 'spt-pop spt-cpop');
      const head = el('div', 'spt-cpop-head', title);
      const grid = el('div', 'spt-cg');
      COLORS.forEach(c => {
        const cc = el('div', 'spt-cc');
        cc.style.background = c;
        cc.title = c;
        cc.addEventListener('mousedown', e => e.preventDefault());
        cc.addEventListener('click', () => { self._fmt(format, c); bar.style.background = c; closeAllPopups(); });
        grid.appendChild(cc);
      });
      const customRow = el('div', 'spt-cpop-custom');
      const ci = el('input', 'spt-cinp');
      ci.type  = 'color'; ci.value = '#6c63ff';
      const ca = el('button', 'spt-capply', 'Custom');
      ca.type  = 'button';
      ca.addEventListener('mousedown', e => e.preventDefault());
      ca.addEventListener('click', () => { self._fmt(format, ci.value); bar.style.background = ci.value; closeAllPopups(); });
      const rst = el('button', 'spt-creset', '✕ Remove Color');
      rst.type  = 'button';
      rst.addEventListener('mousedown', e => e.preventDefault());
      rst.addEventListener('click', () => { self._fmt(format, false); closeAllPopups(); });
      customRow.append(ci, ca);
      pop.append(head, grid, customRow, rst);

      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', e => { e.preventDefault(); openPopup(pop, btn); });
      wrap.append(btn, pop);
      return wrap;
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR COMPONENT: TABLE GRID PICKER
    ───────────────────────────────────────────────────────── */
    _mkTableBtn: function() {
      const self = this;
      const wrap = el('div', 'spt-dd-wrap');
      const btn  = mkBtn('⊞', 'Insert Table', () => {});
      btn.removeEventListener('click', () => {});

      const pop  = el('div', 'spt-pop spt-tpop');
      const info = el('div', 'spt-tinfo', '');
      const grid = el('div', 'spt-tg');
      const cells = [];
      const R = 8, C = 10;
      for (let r = 0; r < R; r++) {
        for (let c = 0; c < C; c++) {
          const cell = el('div', 'spt-tgc');
          cell.addEventListener('mouseover', () => {
            info.textContent = `${r+1} × ${c+1}`;
            cells.forEach((cc, i) => cc.classList.toggle('spt-ton', Math.floor(i/C) <= r && i%C <= c));
          });
          cell.addEventListener('click', () => { self._insertTable(r+1, c+1); closeAllPopups(); });
          grid.appendChild(cell);
          cells.push(cell);
        }
      }
      grid.addEventListener('mouseleave', () => { info.textContent = ''; cells.forEach(cc => cc.classList.remove('spt-ton')); });
      pop.append(info, grid);

      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', e => { e.preventDefault(); openPopup(pop, btn); });
      wrap.append(btn, pop);
      return wrap;
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR COMPONENT: SPECIAL CHARACTERS
    ───────────────────────────────────────────────────────── */
    _mkCharBtn: function() {
      const self = this;
      const wrap = el('div', 'spt-dd-wrap');
      const btn  = mkBtn('Ω', 'Special Characters', () => {});

      const pop  = el('div', 'spt-pop spt-chpop');
      const si   = el('input', 'spt-chsearch');
      si.type    = 'text';
      si.placeholder = 'Search character…';

      const allKeys = [];
      SPECIAL_CHARS.forEach(section => {
        const lbl = el('div', 'spt-ch-section-label', section.label);
        pop.append(section === SPECIAL_CHARS[0] ? (pop.appendChild(si), si) : lbl);
        if (section !== SPECIAL_CHARS[0]) pop.appendChild(lbl);
        const g = el('div', 'spt-chgrid');
        section.chars.forEach(ch => {
          const k = el('button', 'spt-chkey', ch);
          k.type = 'button';
          k.title = ch;
          k.dataset.ch = ch;
          k.addEventListener('mousedown', e => e.preventDefault());
          k.addEventListener('click', () => {
            const range = self.q.getSelection(true);
            self.q.insertText(range ? range.index : self.q.getLength(), ch);
            if (range) self.q.setSelection(range.index + ch.length);
          });
          g.appendChild(k);
          allKeys.push(k);
        });
        pop.appendChild(g);
      });

      si.addEventListener('input', () => {
        const q = si.value.toLowerCase();
        allKeys.forEach(k => k.style.display = q && !k.dataset.ch.includes(q) ? 'none' : 'flex');
      });

      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', e => { e.preventDefault(); openPopup(pop, btn); setTimeout(() => si.focus(), 60); });
      wrap.append(btn, pop);
      return wrap;
    },

    /* ─────────────────────────────────────────────────────────
       FIND AND REPLACE BAR
    ───────────────────────────────────────────────────────── */
    _buildFindBar: function() {
      const self = this;
      const bar  = this._findBar;
      const fI   = el('input', 'spt-fi');
      fI.placeholder = 'Find…'; fI.type = 'text';
      const rI   = el('input', 'spt-fi');
      rI.placeholder = 'Replace…'; rI.type = 'text';

      const nextBtn = el('button', 'spt-fbtn', 'Next');
      nextBtn.type  = 'button';
      nextBtn.addEventListener('click', () => {
        const t = fI.value; if (!t) return;
        if (!window.find(t, false, false, true)) self._toast('نەدۆزرایەوە', true);
      });

      const replBtn = el('button', 'spt-fbtn', 'Replace');
      replBtn.type  = 'button';
      replBtn.addEventListener('click', () => {
        const f = fI.value, r = rI.value; if (!f) return;
        if (window.find(f, false, false, true)) document.execCommand('insertText', false, r);
      });

      const allBtn = el('button', 'spt-fbtn', 'All');
      allBtn.type  = 'button';
      allBtn.addEventListener('click', () => {
        const f = fI.value, r = rI.value; if (!f) return;
        const editor = self.q.root;
        const rg = new RegExp(f.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        editor.innerHTML = editor.innerHTML.replace(rg, r);
        self._toast('جێگرتنەوە تەواو بوو ✓');
      });

      const closeBtn = el('button', 'spt-fclose', '✕');
      closeBtn.type  = 'button';
      closeBtn.addEventListener('click', () => self._toggleFind());

      bar.append(fI, rI, nextBtn, replBtn, allBtn, closeBtn);
      this._fInput = fI;
    },

    /* ─────────────────────────────────────────────────────────
       LINK DIALOG
    ───────────────────────────────────────────────────────── */
    _linkDlg: function() {
      const self = this;
      const range = self.q.getSelection(true);
      const existing = self.q.getFormat(range).link;

      const ov = el('div', 'spt-overlay');
      ov.innerHTML = `
        <div class="spt-dialog">
          <div class="spt-dlg-head">
            <span class="spt-dlg-icon">🔗</span> ${existing ? 'Edit Link' : 'Insert Link'}
            <button class="spt-dlg-xbtn">✕</button>
          </div>
          <div class="spt-dlg-body">
            <div class="spt-field"><label>URL</label>
              <input type="url" class="spt-dlg-inp" id="spt_url" value="${existing || 'https://'}" placeholder="https://example.com"></div>
            <div class="spt-field"><label>Display Text</label>
              <input type="text" class="spt-dlg-inp" id="spt_txt" value="${range && range.length ? self.q.getText(range.index, range.length) : ''}"></div>
            <div class="spt-field"><label>Open in</label>
              <select class="spt-dlg-sel" id="spt_tgt">
                <option value="">Same window</option>
                <option value="_blank">New tab</option>
              </select></div>
            <div class="spt-cb-row">
              <input type="checkbox" id="spt_nf" style="accent-color:#6c63ff">
              <label for="spt_nf">rel="nofollow"</label>
            </div>
          </div>
          <div class="spt-dlg-foot">
            ${existing ? '<button class="spt-dbtn spt-dbtn-danger" id="spt_lrm">Remove</button>' : ''}
            <button class="spt-dbtn spt-dbtn-ghost" id="spt_lca">Cancel</button>
            <button class="spt-dbtn spt-dbtn-primary" id="spt_lok">Apply</button>
          </div>
        </div>`;
      document.body.appendChild(ov);
      ov.querySelector('#spt_url').focus();

      ov.querySelector('.spt-dlg-xbtn').onclick = () => ov.remove();
      ov.querySelector('#spt_lca').onclick = () => ov.remove();
      ov.onclick = e => { if (e.target === ov) ov.remove(); };

      if (existing) {
        ov.querySelector('#spt_lrm').onclick = () => {
          self.q.format('link', false);
          ov.remove();
        };
      }
      ov.querySelector('#spt_lok').onclick = () => {
        const url = ov.querySelector('#spt_url').value;
        const txt = ov.querySelector('#spt_txt').value;
        const tgt = ov.querySelector('#spt_tgt').value;
        const nf  = ov.querySelector('#spt_nf').checked;
        if (txt && range) {
          self.q.deleteText(range.index, range.length);
          self.q.insertText(range.index, txt, 'link', url);
          const el2 = self.q.root.querySelector(`a[href="${url}"]`);
          if (el2) { if (tgt) el2.target = tgt; if (nf) el2.rel = 'nofollow'; }
        } else if (url) {
          self.q.format('link', url);
        }
        ov.remove();
      };
    },

    /* ─────────────────────────────────────────────────────────
       IMAGE DIALOG
    ───────────────────────────────────────────────────────── */
    _imgDlg: function() {
      const self = this;
      const ov   = el('div', 'spt-overlay');
      ov.innerHTML = `
        <div class="spt-dialog" style="max-width:490px">
          <div class="spt-dlg-head"><span class="spt-dlg-icon">🖼</span> Insert Image <button class="spt-dlg-xbtn">✕</button></div>
          <div class="spt-dlg-body">
            <div class="spt-itabs">
              <button class="spt-itab spt-on" data-t="up">Upload File</button>
              <button class="spt-itab" data-t="url">From URL</button>
            </div>
            <div id="spt_iup">
              <div class="spt-drop-zone" id="spt_dz">
                <span class="spt-drop-icon">⬆️</span>
                <span>Drag & drop or click to upload</span>
                <input type="file" id="spt_fi" accept="image/*" style="display:none">
              </div>
            </div>
            <div id="spt_iurl" style="display:none">
              <div class="spt-field"><label>Image URL</label>
                <input type="url" class="spt-dlg-inp" id="spt_iu" placeholder="https://example.com/image.jpg"></div>
            </div>
            <div class="spt-field"><label>Alt Text</label>
              <input type="text" class="spt-dlg-inp" id="spt_ia" placeholder="Describe image…"></div>
            <div class="spt-row">
              <div class="spt-field"><label>Width (px)</label>
                <input type="number" class="spt-dlg-inp" id="spt_iw" placeholder="Auto"></div>
              <div class="spt-field"><label>Alignment</label>
                <select class="spt-dlg-sel" id="spt_ial">
                  <option value="">None</option><option value="left">Left</option>
                  <option value="center">Center</option><option value="right">Right</option>
                </select></div>
            </div>
          </div>
          <div class="spt-dlg-foot">
            <button class="spt-dbtn spt-dbtn-ghost" id="spt_ica">Cancel</button>
            <button class="spt-dbtn spt-dbtn-primary" id="spt_iok">Insert</button>
          </div>
        </div>`;
      document.body.appendChild(ov);

      // tabs
      ov.querySelectorAll('.spt-itab').forEach(tab => {
        tab.addEventListener('click', () => {
          ov.querySelectorAll('.spt-itab').forEach(t => t.classList.remove('spt-on'));
          tab.classList.add('spt-on');
          ov.querySelector('#spt_iup').style.display = tab.dataset.t === 'up' ? '' : 'none';
          ov.querySelector('#spt_iurl').style.display = tab.dataset.t === 'url' ? '' : 'none';
        });
      });

      // dropzone
      const dz = ov.querySelector('#spt_dz');
      const fi = ov.querySelector('#spt_fi');
      dz.addEventListener('click', () => fi.click());
      fi.addEventListener('change', () => {
        if (!fi.files[0]) return;
        const r = new FileReader();
        r.onload = ev => { dz.dataset.src = ev.target.result; dz.querySelector('span:nth-child(2)').textContent = fi.files[0].name; };
        r.readAsDataURL(fi.files[0]);
      });
      dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('spt-dz-over'); });
      dz.addEventListener('dragleave', () => dz.classList.remove('spt-dz-over'));
      dz.addEventListener('drop', e => {
        e.preventDefault(); dz.classList.remove('spt-dz-over');
        const f = e.dataTransfer.files[0];
        if (!f || !f.type.startsWith('image/')) return;
        const r = new FileReader();
        r.onload = ev => { dz.dataset.src = ev.target.result; dz.querySelector('span:nth-child(2)').textContent = f.name; };
        r.readAsDataURL(f);
      });

      ov.querySelector('.spt-dlg-xbtn').onclick = ov.querySelector('#spt_ica').onclick = () => ov.remove();
      ov.onclick = e => { if (e.target === ov) ov.remove(); };

      ov.querySelector('#spt_iok').onclick = () => {
        const activeTab = ov.querySelector('.spt-itab.spt-on').dataset.t;
        let src = activeTab === 'up' ? (dz.dataset.src || '') : ov.querySelector('#spt_iu').value;
        if (!src) { self._toast('تکایە وێنەیەک هەڵبژێرە', true); return; }
        const alt = ov.querySelector('#spt_ia').value;
        const w   = ov.querySelector('#spt_iw').value;
        const al  = ov.querySelector('#spt_ial').value;
        const range = self.q.getSelection(true) || { index: self.q.getLength() };
        let style = w ? `width:${w}px;` : '';
        if (al === 'center')      style += 'display:block;margin:0 auto;';
        else if (al === 'left')   style += 'float:left;margin:0 12px 8px 0;';
        else if (al === 'right')  style += 'float:right;margin:0 0 8px 12px;';
        self.q.insertEmbed(range.index, 'image', src);
        // apply style via DOM
        setTimeout(() => {
          const imgs = self.q.root.querySelectorAll('img');
          const lastImg = imgs[imgs.length - 1];
          if (lastImg) { lastImg.alt = alt; lastImg.style.cssText += style + 'max-width:100%;border-radius:6px;'; }
        }, 50);
        ov.remove();
      };
    },

    /* ─────────────────────────────────────────────────────────
       VIDEO EMBED DIALOG
    ───────────────────────────────────────────────────────── */
    _videoDlg: function() {
      const self = this;
      const ov   = el('div', 'spt-overlay');
      ov.innerHTML = `
        <div class="spt-dialog">
          <div class="spt-dlg-head"><span class="spt-dlg-icon">▶</span> Embed Video <button class="spt-dlg-xbtn">✕</button></div>
          <div class="spt-dlg-body">
            <div class="spt-field"><label>YouTube / Vimeo URL</label>
              <input type="url" class="spt-dlg-inp" id="spt_vu" placeholder="https://youtube.com/watch?v=…"></div>
            <div class="spt-row">
              <div class="spt-field"><label>Width</label><input type="text" class="spt-dlg-inp" id="spt_vw" value="100%"></div>
              <div class="spt-field"><label>Height (px)</label><input type="number" class="spt-dlg-inp" id="spt_vh" value="315"></div>
            </div>
          </div>
          <div class="spt-dlg-foot">
            <button class="spt-dbtn spt-dbtn-ghost" id="spt_vca">Cancel</button>
            <button class="spt-dbtn spt-dbtn-primary" id="spt_vok">Embed</button>
          </div>
        </div>`;
      document.body.appendChild(ov);

      ov.querySelector('.spt-dlg-xbtn').onclick = ov.querySelector('#spt_vca').onclick = () => ov.remove();
      ov.onclick = e => { if (e.target === ov) ov.remove(); };
      ov.querySelector('#spt_vok').onclick = () => {
        let url = ov.querySelector('#spt_vu').value.trim();
        const w = ov.querySelector('#spt_vw').value || '100%';
        const h = ov.querySelector('#spt_vh').value || '315';
        // convert YT watch URL → embed
        url = url.replace('watch?v=', 'embed/').replace('youtu.be/', 'youtube.com/embed/');
        const iframeHtml = `<iframe src="${url}" width="${w}" height="${h}" frameborder="0" allowfullscreen style="border-radius:8px;max-width:100%"></iframe>`;
        const range = self.q.getSelection(true) || { index: self.q.getLength() };
        self.q.clipboard.dangerouslyPasteHTML(range.index, iframeHtml);
        ov.remove();
      };
    },

    /* ─────────────────────────────────────────────────────────
       INSERT TABLE (HTML via clipboard)
    ───────────────────────────────────────────────────────── */
    _insertTable: function(rows, cols) {
      let html = '<table style="border-collapse:collapse;width:100%;margin:8px 0"><thead><tr>';
      for (let c = 0; c < cols; c++) html += '<th style="border:1px solid rgba(255,255,255,.2);padding:8px 12px;background:rgba(108,99,255,.15)">&nbsp;</th>';
      html += '</tr></thead><tbody>';
      for (let r = 1; r < rows; r++) {
        html += '<tr>';
        for (let c = 0; c < cols; c++) html += '<td style="border:1px solid rgba(255,255,255,.2);padding:8px 12px">&nbsp;</td>';
        html += '</tr>';
      }
      html += '</tbody></table><p><br></p>';
      const range = this.q.getSelection(true) || { index: this.q.getLength() };
      this.q.clipboard.dangerouslyPasteHTML(range.index, html);
    },

    /* ─────────────────────────────────────────────────────────
       REGISTER PARCHMENT FORMATS (lazy — called on first use)
    ───────────────────────────────────────────────────────── */
    _ensureFormats: function() {
      if (this._formatsRegistered) return;
      this._formatsRegistered = true;
      try {
        var Q = window.Quill;
        if (!Q) return;

        // 1. Patch the built-in size attributor to accept any value
        var SizeStyle = Q.import('attributors/style/size');
        if (SizeStyle) {
          SizeStyle.whitelist = null;
          Q.register(SizeStyle, true);
        }

        // 2. Register font-family and line-height StyleAttributors
        var Parchment = Q.import('parchment');
        var SA = Parchment.StyleAttributor;
        var scope = Parchment.Scope.INLINE;
        try { Q.register(new SA('font-family', 'font-family', { scope: scope }), true); } catch(e) {}
        try { Q.register(new SA('line-height', 'line-height', { scope: scope }), true); } catch(e) {}
      } catch(err) {
        console.warn('[Solin] _ensureFormats error:', err);
      }
    },

    /* ─────────────────────────────────────────────────────────
       INLINE STYLE APPLICATION
       Uses Quill's own formatText() API — the ONLY approach that
       works correctly with Quill 2.x MutationObserver.

       IMPORTANT format key mapping for Quill 2.0:
         CSS 'font-size'   → Quill format key: 'size'
         CSS 'font-family' → Quill format key: 'font-family'
         CSS 'line-height' → Quill format key: 'line-height'
    ───────────────────────────────────────────────────────── */
    _applyInlineStyle: function(prop, val) {
      this._ensureFormats();
      var q = this.q;

      // Prefer live Quill selection; fall back to last saved range
      var range = q.getSelection() || this._savedRange;
      if (!range || range.length === 0) return;

      // Map CSS property → Quill 2.0 format name
      var formatName;
      if      (prop === 'font-size')   formatName = 'size';
      else if (prop === 'font-family') formatName = 'font-family';
      else if (prop === 'line-height') formatName = 'line-height';
      else                             formatName = prop;

      try {
        q.formatText(range.index, range.length, formatName, val || false, 'user');
      } catch(e) {
        console.warn('[Solin] formatText failed for', formatName, val, e);
      }
    },

    /* @deprecated — kept for backwards compatibility */
    _wrapCSS: function(styles) {
      var self = this;
      Object.entries(styles).forEach(function(kv) { self._applyInlineStyle(kv[0], kv[1]); });
    },

    /* ─────────────────────────────────────────────────────────
       SOURCE VIEW TOGGLE
    ───────────────────────────────────────────────────────── */
    _toggleSrc: function() {
      this._src = !this._src;
      const qlRoot = this.q.root;
      if (this._src) {
        this._srcEl.value = qlRoot.innerHTML;
        qlRoot.style.display = 'none';
        this._srcEl.classList.add('spt-visible');
        this._srcBtnEl.classList.add('spt-on');
      } else {
        qlRoot.innerHTML = this._srcEl.value;
        qlRoot.style.display = '';
        this._srcEl.classList.remove('spt-visible');
        this._srcBtnEl.classList.remove('spt-on');
      }
    },

    /* ─────────────────────────────────────────────────────────
       FULLSCREEN TOGGLE
    ───────────────────────────────────────────────────────── */
    _toggleFs: function() {
      this._fs = !this._fs;
      this.wrap.classList.toggle('spt-fullscreen', this._fs);
      document.body.style.overflow = this._fs ? 'hidden' : '';
      this._fsBtnEl.classList.toggle('spt-on', this._fs);
      this._fsBtnEl.title = this._fs ? 'Exit Fullscreen' : 'Fullscreen (F11)';
    },

    /* ─────────────────────────────────────────────────────────
       FIND AND REPLACE TOGGLE
    ───────────────────────────────────────────────────────── */
    _toggleFind: function() {
      this._findOpen = !this._findOpen;
      this._findBar.classList.toggle('spt-visible', this._findOpen);
      if (this._findOpen) setTimeout(() => this._fInput.focus(), 60);
    },

    /* ─────────────────────────────────────────────────────────
       FORMAT WRAPPER (calls quill.format)
    ───────────────────────────────────────────────────────── */
    _fmt: function(name, value) {
      this.q.focus();
      this.q.format(name, value, 'user');
      this._syncState();
    },

    /* ─────────────────────────────────────────────────────────
       TOOLBAR STATE SYNC (button active states)
    ───────────────────────────────────────────────────────── */
    _syncState: function() {
      try {
        if (!this.q.hasFocus()) return;
      } catch(e) {}
      const f = this.q.getFormat();
      const toggle = (btn, active) => btn && btn.classList.toggle('spt-on', !!active);
      toggle(this._boldBtn,   f.bold);
      toggle(this._italicBtn, f.italic);
      toggle(this._ulnBtn,    f.underline);
      toggle(this._strikeBtn, f.strike);
      toggle(this._codeBtn,   f.code);
      toggle(this._supBtn,    f.script === 'super');
      toggle(this._subBtn,    f.script === 'sub');
      toggle(this._olBtn,     f.list === 'ordered');
      toggle(this._ulBtn,     f.list === 'bullet');
      toggle(this._ckBtn,     f.list === 'check');
      toggle(this._alL, !f.align);
      toggle(this._alC, f.align === 'center');
      toggle(this._alR, f.align === 'right');
      toggle(this._alJ, f.align === 'justify');
      // heading label
      if (this._headLbl) {
        const h = f.header;
        const bq = f.blockquote;
        const cb = f['code-block'];
        this._headLbl.textContent = bq ? 'Blockquote' : cb ? 'Code Block' : h ? 'Heading ' + h : 'Paragraph';
      }
    },

    /* ─────────────────────────────────────────────────────────
       MINI TOAST (used internally)
    ───────────────────────────────────────────────────────── */
    _toast: function(msg, err) {
      if (typeof showToast === 'function') showToast(msg, err ? 'error' : 'success');
    },

    /* ─────────────────────────────────────────────────────────
       PUBLIC: register plugin
    ───────────────────────────────────────────────────────── */
    registerPlugin: function(name, fn) {
      this._plugins[name] = fn;
      fn.call(this, this); // pass self for btn-building
    },

    /* ─────────────────────────────────────────────────────────
       PUBLIC: exec a command by name
    ───────────────────────────────────────────────────────── */
    execCommand: function(cmd, value) {
      this._fmt(cmd, value);
    },
  };

  /* ════════════════════════════════════════════════════════════
     AUTO-ATTACH: polls until quillSorani & quillLatin appear
     on window (up to 3 seconds of retries).
  ════════════════════════════════════════════════════════════ */
  function attachToolbars() {
    const TARGETS = [
      { key: 'quillSorani', wrapperId: 'soraniEditorWrap' },
      { key: 'quillLatin',  wrapperId: 'latinEditorWrap'  },
    ];
    var attached = 0;
    TARGETS.forEach(function(t) {
      var q   = window[t.key];
      var el2 = document.getElementById(t.wrapperId);
      if (!q || !el2 || el2.dataset.sptAttached) return;
      el2.dataset.sptAttached = '1';
      var instance = new SolinProToolbar(q, el2);
      el2._solinToolbar = instance;
      attached++;
    });
    return attached;
  }

  function tryAttach(remaining) {
    if (attachToolbars() === 2) return; // both attached — done
    if (remaining <= 0) { console.warn('[SolinProToolbar] could not find quillSorani/quillLatin on window'); return; }
    setTimeout(function() { tryAttach(remaining - 1); }, 100);
  }

  if (document.readyState === 'complete' || document.readyState === 'interactive') {
    setTimeout(function() { tryAttach(30); }, 50);
  } else {
    document.addEventListener('DOMContentLoaded', function() { setTimeout(function() { tryAttach(30); }, 50); });
  }

  /* ════════════════════════════════════════════════════════════
     EXPOSE GLOBALLY
  ════════════════════════════════════════════════════════════ */
  global.SolinProToolbar = {
    attach: attachToolbars,
    // Plugin registry for external plugins
    registerPlugin: function(name, fn) {
      document.querySelectorAll('[data-spt-attached]').forEach(function(el2) {
        if (el2._solinToolbar) el2._solinToolbar.registerPlugin(name, fn);
      });
    },
    // Run a format command on a specific editor wrapper
    execCommand: function(wrapperId, cmd, value) {
      const el2 = document.getElementById(wrapperId);
      if (el2 && el2._solinToolbar) el2._solinToolbar.execCommand(cmd, value);
    },
  };

  // F11 → fullscreen for focused editor
  document.addEventListener('keydown', function(e) {
    if (e.key === 'F11') {
      document.querySelectorAll('[data-spt-attached]').forEach(function(el2) {
        if (el2._solinToolbar && el2.contains(document.activeElement)) {
          e.preventDefault();
          el2._solinToolbar._toggleFs();
        }
      });
    }
  });

})(window);
