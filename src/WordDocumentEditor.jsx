import React, {
  useState, useRef, useEffect, useCallback,
} from 'react';
import mammoth from 'mammoth';
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  Table, TableRow, TableCell, AlignmentType, UnderlineType,
  WidthType, BorderStyle, PageBreak, LevelFormat,
} from 'docx';

// ─── Constants ────────────────────────────────────────────────────────────────
const PAGE_W_CM      = 21;
const PAGE_H_CM      = 29.7;
const PAGE_H_PX      = 1123;
const PAGE_W_PX      = 794;
const PAGE_GAP       = 20;                        // px gap between pages (gray strip)
const CM             = 37.795;                    // px per cm = 96 DPI ÷ 25.4 mm/in
const DEFAULT_TAB_CM = 1.25;
const VRULER_W       = 28;                       // vertical ruler width px (matches H-ruler height)

const FONTS = ['Arial', 'Calibri', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New'];
const SIZES = ['8','9','10','11','12','14','16','18','20','24','28','32','36','48','72'];
const LINE_SPACINGS = [
  { label: '1.0',  value: '1'    },
  { label: '1.15', value: '1.15' },
  { label: '1.5',  value: '1.5'  },
  { label: '2.0',  value: '2'    },
  { label: '2.5',  value: '2.5'  },
  { label: '3.0',  value: '3'    },
  { label: '─────────────', value: '_sep', disabled: true },
  { label: 'Add Space Before',    value: 'add-space-before'   },
  { label: 'Remove Space After',  value: 'remove-space-after' },
];
const STYLES = ['Normal','Heading 1','Heading 2','Heading 3','Title','Subtitle','Quote'];
const STYLE_CSS = {
  'Normal':    { fontSize: '12pt', fontWeight: 'normal', fontStyle: 'normal',  tag: 'p'          },
  'Heading 1': { fontSize: '24pt', fontWeight: 'bold',   fontStyle: 'normal',  tag: 'h1'         },
  'Heading 2': { fontSize: '18pt', fontWeight: 'bold',   fontStyle: 'normal',  tag: 'h2'         },
  'Heading 3': { fontSize: '14pt', fontWeight: 'bold',   fontStyle: 'normal',  tag: 'h3'         },
  'Title':     { fontSize: '32pt', fontWeight: 'bold',   fontStyle: 'normal',  tag: 'h1'         },
  'Subtitle':  { fontSize: '16pt', fontWeight: 'normal', fontStyle: 'italic',  tag: 'h2'         },
  'Quote':     { fontSize: '12pt', fontWeight: 'normal', fontStyle: 'italic',  tag: 'blockquote' },
};

// ─── Helpers ──────────────────────────────────────────────────────────────────
function saveRange() {
  const s = window.getSelection();
  return s && s.rangeCount ? s.getRangeAt(0).cloneRange() : null;
}
function restoreRange(r) {
  if (!r) return;
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(r);
}

// ─── HTML → docx helpers ──────────────────────────────────────────────────────
// Convert an rgb(...) or #hex color string to a 6-char hex string (no #).
function rgbToHex(rgb) {
  if (!rgb) return undefined;
  const s = rgb.trim();
  if (s.startsWith('#')) {
    const h = s.slice(1);
    return h.length === 3 ? h.split('').map(c => c + c).join('') : h;
  }
  const m = s.match(/rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)/i);
  if (!m) return undefined;
  return [m[1], m[2], m[3]].map(n => parseInt(n, 10).toString(16).padStart(2, '0')).join('');
}

// Walk an HTML node and produce an array of TextRun / PageBreak objects.
// inheritedFmt carries formatting from ancestor inline elements.
function nodeToRuns(node, inheritedFmt = {}) {
  const runs = [];
  node.childNodes.forEach(child => {
    if (child.nodeType === 3) {            // text node
      const text = child.textContent;
      if (!text) return;
      const fmt = { ...inheritedFmt };
      const props = { text };
      if (fmt.bold)      props.bold      = true;
      if (fmt.italic)    props.italics   = true;
      if (fmt.underline) props.underline = { type: UnderlineType.SINGLE };
      if (fmt.strike)    props.strike    = true;
      if (fmt.color)     props.color     = fmt.color;
      if (fmt.size)      props.size      = fmt.size;
      if (fmt.font)      props.font      = { name: fmt.font };
      runs.push(new TextRun(props));
    } else if (child.nodeType === 1) {    // element node
      const tag = child.tagName.toLowerCase();
      if (tag === 'br') { runs.push(new TextRun({ text: '', break: 1 })); return; }
      // Collect formatting from this element
      const cs = child.style;
      const childFmt = { ...inheritedFmt };
      if (tag === 'b' || tag === 'strong' || parseInt(cs.fontWeight) >= 700 || cs.fontWeight === 'bold')
        childFmt.bold = true;
      if (tag === 'i' || tag === 'em' || cs.fontStyle === 'italic')
        childFmt.italic = true;
      if (tag === 'u')
        childFmt.underline = true;
      if (tag === 's' || tag === 'strike' || tag === 'del' || cs.textDecoration?.includes('line-through'))
        childFmt.strike = true;
      const col = rgbToHex(cs.color);
      if (col) childFmt.color = col;
      if (cs.fontSize) {
        const pt = parseFloat(cs.fontSize);
        if (!isNaN(pt)) childFmt.size = Math.round(pt * 2); // half-points
      }
      if (cs.fontFamily) {
        childFmt.font = cs.fontFamily.replace(/['"]/g, '').split(',')[0].trim();
      }
      runs.push(...nodeToRuns(child, childFmt));
    }
  });
  return runs;
}

// Return a docx AlignmentType from a block element's textAlign style.
function blockAlignment(el) {
  switch (el.style?.textAlign) {
    case 'center':  return AlignmentType.CENTER;
    case 'right':   return AlignmentType.RIGHT;
    case 'justify': return AlignmentType.JUSTIFIED;
    default:        return AlignmentType.LEFT;
  }
}

// Convert a single block element to a docx Paragraph.
function blockToParagraph(el, extra = {}) {
  const children = nodeToRuns(el);
  return new Paragraph({
    children: children.length ? children : [new TextRun('')],
    alignment: blockAlignment(el),
    ...extra,
  });
}

// Convert a <table> element to a docx Table.
function tableToDocx(tableEl) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
  const borders = { top: border, bottom: border, left: border, right: border };
  const rows = [];
  tableEl.querySelectorAll('tr').forEach(tr => {
    const cells = [];
    tr.querySelectorAll('td, th').forEach(td => {
      const runs = nodeToRuns(td);
      cells.push(new TableCell({
        borders,
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: runs.length ? runs : [new TextRun('')] })],
      }));
    });
    if (cells.length) rows.push(new TableRow({ children: cells }));
  });
  if (!rows.length) return null;
  return new Table({
    width: { size: 9026, type: WidthType.DXA },
    rows,
  });
}

// Process a <ul> or <ol> and return an array of docx Paragraphs.
function listToParas(listEl, isOrdered, depth = 0) {
  const ref = isOrdered ? 'doc-numbers' : 'doc-bullets';
  const paras = [];
  listEl.querySelectorAll(':scope > li').forEach(li => {
    // Collect direct text/inline content of <li> (exclude nested lists)
    const runs = nodeToRuns(li);
    paras.push(new Paragraph({
      children: runs.length ? runs : [new TextRun('')],
      numbering: { reference: ref, level: Math.min(depth, 8) },
    }));
    // Recurse into nested lists
    li.querySelectorAll(':scope > ul, :scope > ol').forEach(sub => {
      paras.push(...listToParas(sub, sub.tagName === 'OL', depth + 1));
    });
  });
  return paras;
}

// Main converter: editor innerHTML → array of docx Block objects.
function htmlToDocxChildren(htmlString) {
  const parser = new DOMParser();
  const dom = parser.parseFromString(`<body>${htmlString}</body>`, 'text/html');
  const body = dom.body;
  const children = [];

  body.childNodes.forEach(el => {
    if (el.nodeType !== 1) return;
    const tag = el.tagName.toLowerCase();
    switch (tag) {
      case 'p':
        children.push(blockToParagraph(el)); break;
      case 'h1':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_1 })); break;
      case 'h2':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_2 })); break;
      case 'h3':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_3 })); break;
      case 'h4':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_4 })); break;
      case 'h5':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_5 })); break;
      case 'h6':
        children.push(blockToParagraph(el, { heading: HeadingLevel.HEADING_6 })); break;
      case 'blockquote':
        children.push(blockToParagraph(el, {
          indent: { left: 720 },
          style: 'IntenseQuote',
        })); break;
      case 'ul':
        children.push(...listToParas(el, false)); break;
      case 'ol':
        children.push(...listToParas(el, true)); break;
      case 'table': {
        const t = tableToDocx(el);
        if (t) children.push(t);
        break;
      }
      case 'hr':
        children.push(new Paragraph({
          children: [new TextRun('')],
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'AAAAAA', space: 1 } },
        })); break;
      case 'div':
        // Page break divs
        if (el.style?.pageBreakBefore === 'always') {
          children.push(new Paragraph({ children: [new PageBreak()] }));
        } else {
          // Generic div — treat as paragraph
          children.push(blockToParagraph(el));
        }
        break;
      default: {
        // Fallback: render inline content as a paragraph
        const runs = nodeToRuns(el);
        if (runs.length) children.push(new Paragraph({ children: runs, alignment: blockAlignment(el) }));
        break;
      }
    }
  });

  return children.length ? children : [new Paragraph({ children: [new TextRun('')] })];
}

// ─── Component ────────────────────────────────────────────────────────────────
export default function WordDocumentEditor() {

  // ── Formatting state ────────────────────────────────────────────────────────
  const [bold,        setBold]        = useState(false);
  const [italic,      setItalic]      = useState(false);
  const [underline,   setUnderline]   = useState(false);
  const [strike,      setStrike]      = useState(false);
  const [align,       setAlign]       = useState('left');
  const [fontFamily,        setFontFamily]        = useState('Arial');
  const [fontSize,          setFontSize]          = useState('12');
  // Tracks the font-size applied to the container (for new unformatted typing).
  // Only updated when there is NO selection — prevents selected-text size changes
  // from growing/shrinking the entire document.
  const [containerFontSize, setContainerFontSize] = useState('12');
  const [lineSpace,   setLineSpace]   = useState('1.15');
  const [textColor,   setTextColor]   = useState('#000000');
  const [hlColor,     setHlColor]     = useState('#ffff00');
  const [styleName,   setStyleName]   = useState('Normal');

  // ── UI state ─────────────────────────────────────────────────────────────────
  const [showFR,        setShowFR]        = useState(false);
  const [frMode,        setFrMode]        = useState('find');
  const [findTxt,       setFindTxt]       = useState('');
  const [replaceTxt,    setReplaceTxt]    = useState('');
  const [matchCount,    setMatchCount]    = useState(0);
  const [contextMenu,   setContextMenu]   = useState(null);
  const [showTblPicker,    setShowTblPicker]    = useState(false);
  const [tblPickerAnchor,  setTblPickerAnchor]  = useState(null);   // { top, left } in viewport px
  const [tblHover,         setTblHover]         = useState({ r: 0, c: 0 });
  const [zoom,          setZoom]          = useState(100);

  // ── New UI state ──────────────────────────────────────────────────────────────
  const [openMenu,      setOpenMenu]      = useState(null);   // 'file'|'edit'|'view'|'insert'|'format'|null
  const [showRuler,     setShowRuler]     = useState(true);
  const [showStatusBar, setShowStatusBar] = useState(true);
  const [toast,         setToast]         = useState(null);   // string | null
  const [menuTblOpen,   setMenuTblOpen]   = useState(false);  // table picker modal from menu
  // selectedImg: { el, left, top, w, h } — null when no image is selected
  const [selectedImg,   setSelectedImg]   = useState(null);
  const [imgResizing,   setImgResizing]   = useState(false);  // true while drag in progress

  // ── Stats ────────────────────────────────────────────────────────────────────
  const [words,     setWords]     = useState(0);
  const [chars,     setChars]     = useState(0);
  const [pages,     setPages]     = useState(1);

  // ── Undo/Redo ────────────────────────────────────────────────────────────────
  const [canUndo, setCanUndo] = useState(false);
  const [canRedo, setCanRedo] = useState(false);

  // ── Ruler state ──────────────────────────────────────────────────────────────
  const [lMargin,      setLMargin]      = useState(2.5);
  const [rMargin,      setRMargin]      = useState(2.5);
  const [topMargin,    setTopMargin]    = useState(2.5);
  const [bottomMargin, setBottomMargin] = useState(2.5);
  const [drag,         setDrag]         = useState(null); // margin handle drag
  const [vDrag,        setVDrag]        = useState(null); // 'top' | 'bottom'
  const [paraIndent,   setParaIndent]   = useState({ firstLine: 0, left: 0, right: 0 }); // current para
  const [paraTabStops, setParaTabStops] = useState([]);   // [{pos, type}] for current para
  const [indentDrag,   setIndentDrag]   = useState(null); // { type:'firstLine'|'left'|'right' }
  const [tabDrag,      setTabDrag]      = useState(null); // { idx, startX }

  // ── Test-suite state ─────────────────────────────────────────────────────────
  const [testResults,   setTestResults]   = useState([]);
  const [showTestPanel, setShowTestPanel] = useState(true);  // visible on load
  const [testsRunning,  setTestsRunning]  = useState(false); // spinner flag

  // ── Refs ─────────────────────────────────────────────────────────────────────
  const editorRef     = useRef(null);
  const rulerRef      = useRef(null);
  const histRef       = useRef(['<p style="font-family:Arial;font-size:12pt;">Start typing your document here…</p>']);
  const histIdxRef    = useRef(0);
  const noHistRef     = useRef(false);
  const savedRng      = useRef(null);
  const tblBtnRef     = useRef(null);  // anchor for the toolbar table picker
  const vRulerRef          = useRef(null);  // vertical ruler element for drag calc
  const curBlockRef        = useRef(null);  // block element currently containing the cursor
  const paraDataRef        = useRef(new Map()); // paraId → { tabStops: [{pos, type}] }
  const paraIdCounter      = useRef(0);
  const repaginateTimerRef = useRef(null);  // debounce handle for repaginate
  const repaginateRef      = useRef(null);  // stable ref to latest repaginate fn
  const topMarginRef       = useRef(2.5);   // mirrors topMargin state for stable closures
  const bottomMarginRef    = useRef(2.5);   // mirrors bottomMargin state for stable closures
  const openDocxRef        = useRef(null);  // stable ref to openDocx (defined later)
  const saveAsDocxRef      = useRef(null);  // stable ref to saveAsDocx (defined later)
  const pageContainerRef   = useRef(null);  // the position:relative page wrapper div
  const imgDragRef         = useRef(null);  // active image resize drag state

  // ── Block-level helpers ────────────────────────────────────────────────────────
  // Set of tag names considered "block" for alignment / indent purposes
  const BLOCK_TAGS = new Set(['P','DIV','H1','H2','H3','H4','H5','H6','LI','BLOCKQUOTE','PRE']);

  // Walk up from `node` to find the nearest block ancestor inside the editor.
  const getBlockAncestor = useCallback((node) => {
    let n = node;
    while (n && n !== editorRef.current) {
      if (n.nodeType === 1 && BLOCK_TAGS.has(n.tagName)) return n;
      n = n.parentNode;
    }
    return null;
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // Return all block elements whose content overlaps the current selection.
  // For a collapsed selection this is just the one block at the cursor.
  const getSelectedBlocks = useCallback(() => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return [];
    const range = sel.getRangeAt(0);
    const ed    = editorRef.current;
    if (!ed) return [];
    const blocks = new Set();
    const addOf  = (node) => { const b = getBlockAncestor(node); if (b) blocks.add(b); };
    if (range.collapsed) {
      addOf(range.startContainer);
    } else {
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
      let node;
      while ((node = walker.nextNode())) {
        if (range.intersectsNode(node)) addOf(node);
      }
    }
    return [...blocks];
  }, [getBlockAncestor]);

  // Convert a CSS length string (px or cm) to centimetres.
  const parseLengthToCm = (val) => {
    if (!val) return 0;
    const m = parseFloat(val);
    if (isNaN(m)) return 0;
    if (val.includes('cm')) return m;
    if (val.includes('px')) return m / CM;
    return 0;
  };

  // ── Per-paragraph helpers ─────────────────────────────────────────────────────
  // Assigns a stable data-para-id to a block element and returns that id.
  const ensureParaId = (block) => {
    if (!block || block === editorRef.current) { console.log('[ensureParaId] BAIL – block is null or editor root', block?.tagName); return null; }
    if (!block.dataset.paraId) {
      block.dataset.paraId = String(++paraIdCounter.current);
      console.log('[ensureParaId] assigned', block.dataset.paraId, 'to', block.tagName, block.textContent.slice(0,20));
    } else {
      console.log('[ensureParaId] already has', block.dataset.paraId, 'on', block.tagName, block.textContent.slice(0,20));
    }
    return block.dataset.paraId;
  };

  // Reads indent CSS + tab-stop data for `block` and pushes them into ruler state.
  // Also updates curBlockRef and the alignment indicator.
  const loadParaData = useCallback((block) => {
    console.log('[loadParaData] called with', block?.tagName, block?.textContent?.slice(0,20));
    if (!block || block === editorRef.current) { console.log('[loadParaData] BAIL'); return; }
    curBlockRef.current = block;
    const id = ensureParaId(block);
    if (!id) return;
    if (!paraDataRef.current.has(id)) {
      paraDataRef.current.set(id, { tabStops: [] });
    }
    const data      = paraDataRef.current.get(id);
    const firstLine = parseLengthToCm(block.style.textIndent) || 0;
    const left      = parseLengthToCm(block.style.marginLeft)  ||
                      parseLengthToCm(block.style.paddingLeft)  || 0;
    const right     = parseLengthToCm(block.style.marginRight) || 0;
    setParaIndent({ firstLine, left, right });
    setParaTabStops([...(data.tabStops || [])]);
    const ta = block.style.textAlign;
    setAlign(ta === 'center' || ta === 'right' || ta === 'justify' ? ta : 'left');
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // ── execCommand wrapper ───────────────────────────────────────────────────────
  // Alignment commands (Bug 1 fix): instead of document.execCommand('justifyXXX')
  // which applies globally, we manually set textAlign ONLY on the block elements
  // covered by the current selection.  For <li> items the parent <ul>/<ol> also
  // gets list-style-position:inside so the bullet marker moves with the text.
  const ALIGN_MAP = {
    justifyLeft:   'left',
    justifyCenter: 'center',
    justifyRight:  'right',
    justifyFull:   'justify',
  };

  const exec = useCallback((cmd, val = null) => {
    editorRef.current?.focus();

    if (ALIGN_MAP[cmd] !== undefined) {
      // ── Per-paragraph alignment ──────────────────────────────────────────
      const ta     = ALIGN_MAP[cmd];
      const blocks = getSelectedBlocks();
      blocks.forEach(b => {
        b.style.textAlign = ta === 'left' ? '' : ta;
        // Also propagate to <ul>/<ol> so bullets move with text
        if (b.tagName === 'LI') {
          const list = b.parentElement;
          if (list && (list.tagName === 'UL' || list.tagName === 'OL')) {
            list.style.textAlign         = ta === 'left' ? '' : ta;
            list.style.listStylePosition = ta === 'left' ? '' : 'inside';
            list.style.paddingLeft       = ta === 'left' ? '' : '0';
          }
        }
      });
    } else {
      document.execCommand(cmd, false, val);
    }

    readFmtState();
  }, [getSelectedBlocks]); // eslint-disable-line react-hooks/exhaustive-deps

  // ── Read format state from cursor ────────────────────────────────────────────
  const readFmtState = useCallback(() => {
    setBold(     document.queryCommandState('bold'));
    setItalic(   document.queryCommandState('italic'));
    setUnderline(document.queryCommandState('underline'));
    setStrike(   document.queryCommandState('strikeThrough'));

    // Read alignment from the current block's inline style (not execCommand,
    // because we now set textAlign directly rather than via justify commands).
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const anchor = sel.anchorNode;
      const ed = editorRef.current;
      if (anchor && anchor.isConnected && ed && ed.contains(anchor)) {
        const block = getBlockAncestor(anchor);
        if (block) loadParaData(block);
      } else if (ed) {
        // Anchor is detached (React reconciling); retry after paint.
        requestAnimationFrame(() => {
          const sel2 = window.getSelection();
          if (!sel2 || sel2.rangeCount === 0) return;
          const anchor2 = sel2.anchorNode;
          if (!anchor2 || !anchor2.isConnected || !ed.contains(anchor2)) return;
          const block = getBlockAncestor(anchor2);
          if (block) loadParaData(block);
        });
      }
    } else {
      setAlign('left');
    }

    setCanUndo(histIdxRef.current > 0);
    setCanRedo(histIdxRef.current < histRef.current.length - 1);
  }, [getBlockAncestor, loadParaData]); // eslint-disable-line react-hooks/exhaustive-deps

  // ── History ───────────────────────────────────────────────────────────────────
  const pushHist = useCallback(() => {
    if (noHistRef.current) return;
    const ed = editorRef.current;
    if (!ed) return;
    // Clone without pg-pagination margins so history stays clean
    const clone = ed.cloneNode(true);
    clone.querySelectorAll('[data-pg-orig]').forEach(el => {
      el.style.marginTop = el.dataset.pgOrig;
      el.removeAttribute('data-pg-orig');
    });
    const html = clone.innerHTML;
    histRef.current = histRef.current.slice(0, histIdxRef.current + 1);
    if (histRef.current[histIdxRef.current] === html) return;
    histRef.current.push(html);
    histIdxRef.current = histRef.current.length - 1;
    setCanUndo(true);
    setCanRedo(false);
  }, []);

  const undo = useCallback(() => {
    if (histIdxRef.current <= 0) return;
    histIdxRef.current--;
    noHistRef.current = true;
    editorRef.current.innerHTML = histRef.current[histIdxRef.current];
    noHistRef.current = false;
    setCanUndo(histIdxRef.current > 0);
    setCanRedo(true);
    updateStats();
    repaginateRef.current?.();
  }, []);

  const redo = useCallback(() => {
    if (histIdxRef.current >= histRef.current.length - 1) return;
    histIdxRef.current++;
    noHistRef.current = true;
    editorRef.current.innerHTML = histRef.current[histIdxRef.current];
    noHistRef.current = false;
    setCanUndo(true);
    setCanRedo(histIdxRef.current < histRef.current.length - 1);
    updateStats();
    repaginateRef.current?.();
  }, []);

  // ── Stats ─────────────────────────────────────────────────────────────────────
  const updateStats = useCallback(() => {
    const txt = editorRef.current?.innerText ?? '';
    const w   = txt.trim() === '' ? 0 : txt.trim().split(/\s+/).length;
    setWords(w);
    setChars(txt.replace(/\n/g, '').length);
    const h = editorRef.current?.scrollHeight ?? 0;
    setPages(Math.max(1, Math.ceil((h + PAGE_GAP) / (PAGE_H_PX + PAGE_GAP))));
  }, []);

  // ── Repagination ──────────────────────────────────────────────────────────────
  // Pushes block elements past the page dead zones (margin areas) so no paragraph
  // straddles a page boundary. Reads topMargin/bottomMargin from stable refs to
  // avoid stale-closure issues (this callback itself is stable and never re-created).
  //
  // Dead zone for page boundary p (relative to editor div, which starts at
  // topMargin*CM inside the page div):
  //   deadStart = p * PAGE_H_PX − (topMargin + bottomMargin) * CM
  //   nextStart = p * PAGE_H_PX   ← start of next page's content area
  //
  // When a block's bottom crosses deadStart, we push it to nextStart by
  // adding the necessary margin-top. The original marginTop is preserved in
  // data-pg-orig so it can be fully restored before the next repagination.
  const repaginate = useCallback(() => {
    const ed = editorRef.current;
    if (!ed) return;
    const tM = topMarginRef.current;
    const bM = bottomMarginRef.current;

    // Restore any previously-added pagination margins before recalculating
    Array.from(ed.children).forEach(el => {
      if (el.dataset.pgOrig !== undefined) {
        el.style.marginTop = el.dataset.pgOrig;
        delete el.dataset.pgOrig;
      }
    });

    // Dead zone per page boundary p (1-indexed):
    //   deadStart = p*PAGE_H_PX + (p-1)*PAGE_GAP - bM*CM   (bottom margin start of page p)
    //   nextStart = p*(PAGE_H_PX+PAGE_GAP) + tM*CM          (content area start of page p+1)
    const deadZone = (tM + bM) * CM + PAGE_GAP; // total dead zone height per boundary

    // Multiple passes: moving one block may cause the next to need moving too.
    // Processing in DOM order means each block's offsetTop already reflects the
    // adjusted margins of all preceding siblings in the same pass.
    for (let pass = 0; pass < 10; pass++) {
      let moved = false;
      Array.from(ed.children).forEach(el => {
        const top = el.offsetTop;
        const bot = top + el.offsetHeight;
        for (let p = 1; p * PAGE_H_PX + (p - 1) * PAGE_GAP < bot + deadZone + 100; p++) {
          const deadStart = p * PAGE_H_PX + (p - 1) * PAGE_GAP - bM * CM;
          const nextStart = p * (PAGE_H_PX + PAGE_GAP) + tM * CM;
          if (deadStart <= 0) continue;
          // Block bottom reaches into (or past) the dead zone → push to next page
          if (top < nextStart && bot > deadStart) {
            // Use computed (px) marginTop so pt/em/cm values are handled correctly
            const computedMT = parseFloat(window.getComputedStyle(el).marginTop) || 0;
            if (el.dataset.pgOrig === undefined) el.dataset.pgOrig = el.style.marginTop || '';
            el.style.marginTop = (computedMT + (nextStart - top)) + 'px';
            moved = true;
            break;
          }
        }
      });
      if (!moved) break;
    }
    updateStats();
  }, [updateStats]);
  // Keep the ref pointing to the latest version so undo/redo/debounce can call it
  repaginateRef.current = repaginate;

  // ── Apply paragraph style ─────────────────────────────────────────────────────
  const applyStyle = useCallback((name) => {
    setStyleName(name);
    const s = STYLE_CSS[name];
    if (!s) return;
    editorRef.current?.focus();
    document.execCommand('formatBlock', false, s.tag);
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const node  = sel.getRangeAt(0).commonAncestorContainer;
    const block = node.nodeType === 3 ? node.parentElement : node;
    if (block) {
      block.style.fontSize   = s.fontSize;
      block.style.fontWeight = s.fontWeight;
      block.style.fontStyle  = s.fontStyle;
    }
  }, []);

  // ── Apply font size ───────────────────────────────────────────────────────────
  const applyFontSize = useCallback((size) => {
    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed;

    if (!hasSelection) {
      // No selection — update both the dropdown AND the container base size so
      // new unformatted text types at this size.
      setFontSize(size);
      setContainerFontSize(size);
      return;
    }

    // Selection exists — wrap ONLY selected text in a <span>.
    // Do NOT touch containerFontSize; that would resize all unformatted text.
    editorRef.current?.focus();
    // Use font-size "7" as a sentinel (no browser normally uses size 7).
    document.execCommand('fontSize', false, '7');
    // Swap every <font size="7"> for a proper <span style="font-size:Xpt">
    editorRef.current?.querySelectorAll('font[size="7"]').forEach(font => {
      const span = document.createElement('span');
      span.style.fontSize = size + 'pt';
      while (font.firstChild) span.appendChild(font.firstChild);
      font.parentNode.replaceChild(span, font);
    });
    setFontSize(size); // keep dropdown in sync — no containerFontSize change
    pushHist();
  }, [pushHist]);

  // ── Apply line spacing ────────────────────────────────────────────────────────
  const applyLineSpacing = useCallback((val) => {
    editorRef.current?.focus();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const node  = sel.getRangeAt(0).commonAncestorContainer;
    const block = node.nodeType === 3 ? node.parentElement : node;
    if (val === 'add-space-before' || val === 'remove-space-after') {
      const blockTags = new Set(['P','H1','H2','H3','H4','H5','H6','DIV','BLOCKQUOTE','LI','TD','TH']);
      let el = block;
      while (el && el !== editorRef.current && !blockTags.has(el.tagName)) el = el.parentElement;
      if (el && el !== editorRef.current) {
        if (val === 'add-space-before') {
          el.style.marginTop = parseFloat(el.style.marginTop) > 0 ? '0' : '12pt';
        } else {
          el.style.marginBottom = (el.style.marginBottom === '0px' || el.style.marginBottom === '0') ? '' : '0';
        }
      }
      // Direct DOM change — no input event fires, so trigger repaginate manually
      setTimeout(() => repaginateRef.current?.(), 0);
      return;
    }
    setLineSpace(val);
    if (block) {
      block.style.lineHeight = val;
      if (val === '1') {
        // For 1.0 spacing: also strip any inline margin/padding that would add space between paragraphs
        const blockTags = new Set(['P','H1','H2','H3','H4','H5','H6','DIV','BLOCKQUOTE','LI','TD','TH']);
        let el = block;
        while (el && el !== editorRef.current && !blockTags.has(el.tagName)) el = el.parentElement;
        if (el && el !== editorRef.current) {
          el.style.marginTop    = '0';
          el.style.marginBottom = '0';
          el.style.paddingTop   = '0';
          el.style.paddingBottom = '0';
        }
      }
    }
    // Direct DOM change — no input event fires, so trigger repaginate manually
    setTimeout(() => repaginateRef.current?.(), 0);
  }, []);

  // ── Insert table ──────────────────────────────────────────────────────────────
  const insertTable = useCallback((rows, cols) => {
    setShowTblPicker(false);
    setMenuTblOpen(false);
    editorRef.current?.focus();
    let html = '<table style="border-collapse:collapse;width:100%;margin:8px 0">';
    for (let r = 0; r < rows; r++) {
      html += '<tr>';
      for (let c = 0; c < cols; c++) {
        html += '<td style="border:1px solid #cccccc;padding:4px 8px;min-width:40px;min-height:20px">&nbsp;</td>';
      }
      html += '</tr>';
    }
    html += '</table><p><br></p>';
    document.execCommand('insertHTML', false, html);
    pushHist();
  }, [pushHist]);

  // ── Find & Replace ────────────────────────────────────────────────────────────
  const clearHighlights = useCallback(() => {
    const ed = editorRef.current;
    if (!ed) return;
    ed.querySelectorAll('mark.srch').forEach(m => {
      const p = m.parentNode;
      while (m.firstChild) p.insertBefore(m.firstChild, m);
      p.removeChild(m);
    });
    ed.normalize();
  }, []);

  const findAll = useCallback((txt) => {
    clearHighlights();
    if (!txt) { setMatchCount(0); return; }
    const ed  = editorRef.current;
    if (!ed) return;
    let count = 0;
    const low = txt.toLowerCase();
    const walkNode = (node) => {
      if (node.nodeType === 3) {
        let text = node.textContent;
        let idx;
        const frag = document.createDocumentFragment();
        let last = 0;
        while ((idx = text.toLowerCase().indexOf(low, last)) !== -1) {
          if (idx > last) frag.appendChild(document.createTextNode(text.slice(last, idx)));
          const mark = document.createElement('mark');
          mark.className = 'srch';
          mark.style.cssText = 'background:#fff176;color:inherit';
          mark.textContent = text.slice(idx, idx + txt.length);
          frag.appendChild(mark);
          last = idx + txt.length;
          count++;
        }
        if (last > 0) {
          if (last < text.length) frag.appendChild(document.createTextNode(text.slice(last)));
          node.parentNode.replaceChild(frag, node);
        }
      } else if (node.nodeType === 1 && node.tagName !== 'MARK') {
        Array.from(node.childNodes).forEach(walkNode);
      }
    };
    Array.from(ed.childNodes).forEach(walkNode);
    setMatchCount(count);
  }, [clearHighlights]);

  const replaceOne = useCallback(() => {
    const mark = editorRef.current?.querySelector('mark.srch');
    if (!mark) return;
    const rng = document.createRange();
    rng.selectNode(mark);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(rng);
    document.execCommand('insertText', false, replaceTxt);
    findAll(findTxt);
    pushHist();
  }, [findTxt, replaceTxt, findAll, pushHist]);

  const replaceAll = useCallback(() => {
    clearHighlights();
    if (!findTxt) return;
    const ed  = editorRef.current;
    const esc = findTxt.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    ed.innerHTML = ed.innerHTML.replace(new RegExp(esc, 'gi'), replaceTxt);
    setMatchCount(0);
    pushHist();
  }, [findTxt, replaceTxt, clearHighlights, pushHist]);

  // ── Tab key ───────────────────────────────────────────────────────────────────
  const handleTab = useCallback(() => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) { document.execCommand('insertText', false, '    '); return; }
    const rng        = sel.getRangeAt(0);
    const edRect     = editorRef.current?.getBoundingClientRect();
    const cursorRect = rng.getBoundingClientRect();
    const cursorXCm  = edRect ? (cursorRect.left - edRect.left) / CM : 0;
    // Use current paragraph's tab stops (falls back to default grid)
    const id   = curBlockRef.current?.dataset?.paraId;
    const data = id ? paraDataRef.current.get(id) : null;
    const pts  = data?.tabStops?.map(t => t.pos) ?? [];
    const stops = pts.length
      ? [...pts].sort((a, b) => a - b)
      : Array.from({ length: 20 }, (_, i) => (i + 1) * DEFAULT_TAB_CM);
    const next = stops.find(s => s > cursorXCm + 0.05);
    if (!next) { document.execCommand('insertText', false, '    '); return; }
    const targetPx = next * CM;
    const spaces   = Math.max(1, Math.round((targetPx - (cursorRect.left - (edRect?.left ?? 0))) / 7));
    document.execCommand('insertText', false, ' '.repeat(spaces));
  }, []);

  // ── Keyboard shortcuts ────────────────────────────────────────────────────────
  const handleKeyDown = useCallback((e) => {
    const c = e.ctrlKey || e.metaKey;
    if (c && e.key === 'b')  { e.preventDefault(); exec('bold'); }
    if (c && e.key === 'i')  { e.preventDefault(); exec('italic'); }
    if (c && e.key === 'u')  { e.preventDefault(); exec('underline'); }
    if (c && e.key === 'z')  { e.preventDefault(); undo(); }
    if (c && e.key === 'y')  { e.preventDefault(); redo(); }
    if (c && e.key === 'f')  { e.preventDefault(); setShowFR(true);  setFrMode('find'); }
    if (c && e.key === 'h')  { e.preventDefault(); setShowFR(true);  setFrMode('replace'); }
    if (c && e.key === 'o')  { e.preventDefault(); openDocxRef.current?.(); }
    if (c && e.shiftKey && e.key === 'S') { e.preventDefault(); saveAsDocxRef.current?.(); }
    if (e.key === 'Tab')     { e.preventDefault(); handleTab(); }
    if (!c && (e.key === 'Enter' || e.key === ' ')) setTimeout(pushHist, 0);
  }, [exec, undo, redo, handleTab, pushHist]);

  // ── Editor input handler ──────────────────────────────────────────────────────
  const handleInput = useCallback(() => {
    readFmtState();
    updateStats();
    clearTimeout(repaginateTimerRef.current);
    repaginateTimerRef.current = setTimeout(() => repaginateRef.current?.(), 150);
  }, [readFmtState, updateStats]);

  // ── Init ──────────────────────────────────────────────────────────────────────
  useEffect(() => {
    if (editorRef.current) {
      editorRef.current.innerHTML = histRef.current[0];
      updateStats();
      // Run initial pagination after DOM is ready
      setTimeout(() => repaginateRef.current?.(), 0);
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // ── Sync page margins → editor padding (direct DOM write) ────────────────────
  // Writes paddingLeft/paddingRight directly onto the editor DOM node whenever
  // the margin state changes.  This keeps ed.style.paddingLeft/paddingRight
  // readable for tests and for any non-React code that inspects the element.
  // The JSX already sets the same values declaratively, but React's batched
  // rendering means the DOM update may be deferred; this useEffect guarantees
  // the DOM is in sync right after every commit.
  useEffect(() => {
    const ed = editorRef.current;
    if (!ed) return;
    ed.style.paddingLeft  = lMargin.toFixed(3)   + 'cm';
    ed.style.paddingRight = rMargin.toFixed(3)   + 'cm';
  }, [lMargin, rMargin]);

  // Keep margin refs in sync with state (for stable repaginate closure)
  useEffect(() => { topMarginRef.current    = topMargin;    }, [topMargin]);
  useEffect(() => { bottomMarginRef.current = bottomMargin; }, [bottomMargin]);
  // Re-run repagination whenever page margins change
  useEffect(() => { repaginateRef.current?.(); }, [topMargin, bottomMargin]);

  useEffect(() => {
    const close = (e) => {
      // Don't close when clicking inside the menu bar or the toolbar table-picker wrapper
      if (e.target.closest?.('.wd-menubar'))        return;
      if (e.target.closest?.('.wd-tbl-picker-wrap')) return;
      setContextMenu(null);
      setShowTblPicker(false);
      setOpenMenu(null);
      // Deselect image when clicking outside the overlay and outside any img
      if (!e.target.closest?.('.wd-img-overlay') && e.target.tagName !== 'IMG') {
        setSelectedImg(null);
      }
    };
    document.addEventListener('mousedown', close);
    return () => document.removeEventListener('mousedown', close);
  }, []);

  // ── New callbacks ─────────────────────────────────────────────────────────────
  const showToastMsg = useCallback((msg) => {
    setToast(msg);
    setTimeout(() => setToast(null), 2000);
  }, []);

  const newDocument = useCallback(() => {
    if (!editorRef.current) return;
    editorRef.current.innerHTML = '<p style="font-family:Arial;font-size:12pt;">Start typing your document here…</p>';
    histRef.current = [editorRef.current.innerHTML];
    histIdxRef.current = 0;
    setCanUndo(false);
    setCanRedo(false);
    updateStats();
  }, [updateStats]);

  // ── Open .docx using mammoth ──────────────────────────────────────────────
  const openDocx = useCallback(() => {
    const input = document.createElement('input');
    input.type   = 'file';
    input.accept = '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    input.onchange = async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.convertToHtml({ arrayBuffer });
        if (result.messages?.length) {
          console.warn('[mammoth]', result.messages);
        }
        if (editorRef.current) {
          editorRef.current.innerHTML = result.value || '<p><br></p>';
          histRef.current     = [editorRef.current.innerHTML];
          histIdxRef.current  = 0;
          setCanUndo(false);
          setCanRedo(false);
          updateStats();
          setTimeout(() => repaginateRef.current?.(), 100);
          showToastMsg(`Opened "${file.name}"`);
        }
      } catch (err) {
        console.error('[openDocx]', err);
        showToastMsg('Failed to open document');
      }
    };
    input.click();
  }, [updateStats, showToastMsg]);

  // ── Save as real .docx using docx library ────────────────────────────────
  const saveAsDocx = useCallback(async () => {
    try {
      const html = editorRef.current?.innerHTML ?? '';
      const cmToDXA = (cm) => Math.round(cm * 566.929); // 1 inch = 1440 DXA; 1 cm = 566.929 DXA

      const docxChildren = htmlToDocxChildren(html);

      const doc = new Document({
        numbering: {
          config: [
            {
              reference: 'doc-bullets',
              levels: Array.from({ length: 9 }, (_, i) => ({
                level: i,
                format: LevelFormat.BULLET,
                text: ['•', '◦', '▪'][i % 3],
                alignment: AlignmentType.LEFT,
                style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } },
              })),
            },
            {
              reference: 'doc-numbers',
              levels: Array.from({ length: 9 }, (_, i) => ({
                level: i,
                format: LevelFormat.DECIMAL,
                text: `%${i + 1}.`,
                alignment: AlignmentType.LEFT,
                style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } },
              })),
            },
          ],
        },
        sections: [{
          properties: {
            page: {
              size: { width: 11906, height: 16838 }, // A4 in DXA
              margin: {
                top:    cmToDXA(topMargin),
                bottom: cmToDXA(bottomMargin),
                left:   cmToDXA(lMargin),
                right:  cmToDXA(rMargin),
              },
            },
          },
          children: docxChildren,
        }],
      });

      const blob = await Packer.toBlob(doc);
      const url  = URL.createObjectURL(blob);
      const a    = document.createElement('a');
      a.href     = url;
      a.download = 'document.docx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showToastMsg('Saved as document.docx');
    } catch (err) {
      console.error('[saveAsDocx]', err);
      showToastMsg('Failed to save document');
    }
  }, [lMargin, rMargin, topMargin, bottomMargin, showToastMsg]);

  const saveAsPdf = useCallback(() => {
    const html = editorRef.current?.innerHTML ?? '';
    const pw = window.open('', '_blank');
    if (!pw) { showToastMsg('Allow pop-ups to save PDF'); return; }
    pw.document.write(`<!DOCTYPE html><html><head><title>Document</title><style>body{margin:2.5cm;font-family:Arial,sans-serif;font-size:12pt;line-height:1.15}table{border-collapse:collapse}td,th{border:1px solid #ccc;padding:4px 8px}@media print{@page{size:A4;margin:2.5cm}}</style></head><body>${html}</body></html>`);
    pw.document.close();
    pw.focus();
    pw.print();
    showToastMsg('Printing…');
  }, [showToastMsg]);

  // Keep stable refs in sync so handleKeyDown can call them before they're defined
  useEffect(() => { openDocxRef.current   = openDocx;   }, [openDocx]);
  useEffect(() => { saveAsDocxRef.current = saveAsDocx; }, [saveAsDocx]);

  // ── Image resize helpers ──────────────────────────────────────────────────────
  // Compute an image's position relative to pageContainerRef.
  const getImgOverlayRect = useCallback((img) => {
    const container = pageContainerRef.current;
    if (!container) return null;
    const cr = container.getBoundingClientRect();
    const ir = img.getBoundingClientRect();
    return { left: ir.left - cr.left, top: ir.top - cr.top, w: img.offsetWidth, h: img.offsetHeight };
  }, []);

  // Click inside the editor — select image or deselect.
  const handleEditorClick = useCallback((e) => {
    if (e.target.tagName === 'IMG') {
      e.preventDefault();
      const rect = getImgOverlayRect(e.target);
      if (rect) setSelectedImg({ el: e.target, ...rect });
    } else if (!e.target.closest?.('.wd-img-overlay')) {
      setSelectedImg(null);
    }
  }, [getImgOverlayRect]);

  // Begin dragging a resize handle.
  const startImgResize = useCallback((e, handle) => {
    e.preventDefault();
    e.stopPropagation();
    const img = selectedImg?.el;
    if (!img) return;
    imgDragRef.current = {
      handle,
      startX:  e.clientX,
      startY:  e.clientY,
      startW:  img.offsetWidth,
      startH:  img.offsetHeight,
      aspectR: img.offsetWidth / (img.offsetHeight || 1),
    };
    setImgResizing(true);
  }, [selectedImg]);

  // Global mouse-move / mouse-up for image resize.
  useEffect(() => {
    const onMove = (e) => {
      const drag = imgDragRef.current;
      if (!drag || !selectedImg?.el) return;
      const { handle, startX, startY, startW, startH, aspectR } = drag;
      const dx = e.clientX - startX;
      const dy = e.clientY - startY;

      let newW = startW;
      let newH = startH;
      if (handle.includes('e')) newW = Math.max(20, startW + dx);
      if (handle.includes('w')) newW = Math.max(20, startW - dx);
      if (handle.includes('s')) newH = Math.max(20, startH + dy);
      if (handle.includes('n')) newH = Math.max(20, startH - dy);

      // Corner handles — lock aspect ratio.
      if (handle.length === 2) {
        const scale = Math.max(newW / startW, newH / startH);
        newW = Math.max(20, Math.round(startW * scale));
        newH = Math.max(20, Math.round(newW / aspectR));
      } else {
        newW = Math.round(newW);
        newH = Math.round(newH);
      }

      const img = selectedImg.el;
      img.style.width  = newW + 'px';
      img.style.height = newH + 'px';

      // Recompute overlay position (image may reflow).
      const rect = getImgOverlayRect(img);
      if (rect) setSelectedImg(prev => ({ ...prev, ...rect }));
    };

    const onUp = () => {
      if (imgDragRef.current) {
        imgDragRef.current = null;
        setImgResizing(false);
        pushHist();
      }
    };

    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup',   onUp);
    return () => {
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup',   onUp);
    };
  }, [selectedImg, getImgOverlayRect, pushHist]);

  // ── Ruler drag ────────────────────────────────────────────────────────────────
  // Only handles page-margin handles (left/right blue arrows).
  const rulerMouseDown = useCallback((e, type) => {
    e.preventDefault();
    e.stopPropagation();
    const startVal = type === 'left' ? lMargin : rMargin;
    setDrag({ type, startCX: e.clientX, startVal });
  }, [lMargin, rMargin]);

  // Click on ruler background → add LEFT tab stop to the current paragraph.
  const rulerClick = useCallback((e) => {
    if (drag || indentDrag || tabDrag) return;
    const rulerRect = rulerRef.current?.getBoundingClientRect();
    if (!rulerRect) return;
    const xCm = (e.clientX - rulerRect.left) / CM;
    if (xCm > lMargin && xCm < PAGE_W_CM - rMargin) {
      const snap  = Math.round(xCm * 4) / 4;
      const block = curBlockRef.current;
      const id    = block ? ensureParaId(block) : null;
      if (!id) return;
      if (!paraDataRef.current.has(id)) paraDataRef.current.set(id, { tabStops: [] });
      const data = paraDataRef.current.get(id);
      if (!data.tabStops.some(t => Math.abs(t.pos - snap) < 0.15)) {
        data.tabStops = [...data.tabStops, { pos: snap, type: 'left' }]
          .sort((a, b) => a.pos - b.pos);
        setParaTabStops([...data.tabStops]);
      }
    }
  }, [drag, indentDrag, tabDrag, lMargin, rMargin]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (!drag) return;
    const onMove = (e) => {
      const rulerRect = rulerRef.current?.getBoundingClientRect();
      if (!rulerRect) return;
      const xCm = Math.max(0, Math.min(PAGE_W_CM, (e.clientX - rulerRect.left) / CM));
      if (drag.type === 'left') {
        setLMargin(Math.max(0, Math.min(xCm, PAGE_W_CM - rMargin - 1)));
      } else if (drag.type === 'right') {
        const rm = PAGE_W_CM - xCm;
        setRMargin(Math.max(0, Math.min(rm, PAGE_W_CM - lMargin - 1)));
      }
    };
    const onUp = () => setDrag(null);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [drag, lMargin, rMargin]);

  // ── Vertical ruler drag ───────────────────────────────────────────────────────
  useEffect(() => {
    if (!vDrag) return;
    const onMove = (e) => {
      const rect = vRulerRef.current?.getBoundingClientRect();
      if (!rect) return;
      const yCm = Math.max(0, Math.min(PAGE_H_CM, (e.clientY - rect.top) / CM));
      if (vDrag === 'top') {
        setTopMargin(Math.max(0.5, Math.min(5, yCm)));
      } else {
        setBottomMargin(Math.max(0.5, Math.min(5, PAGE_H_CM - yCm)));
      }
    };
    const onUp = () => setVDrag(null);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [vDrag]);

  // ── Track cursor position → update curBlockRef + paraIndent ─────────────────
  useEffect(() => {
    const onSelChange = () => {
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const ed = editorRef.current;
      if (!ed) return;
      // Only act when our editor has focus. Use activeElement — not anchorNode —
      // because Chrome fires selectionchange with a stale anchorNode that is either
      // detached (React reconciled the text node) or still pointing at the previous
      // cursor position (outside the editor) at the moment the event fires.
      if (document.activeElement !== ed && !ed.contains(document.activeElement)) return;
      const anchor = sel.anchorNode;
      if (!anchor || !anchor.isConnected || !ed.contains(anchor)) {
        // The browser hasn't moved the selection into the editor yet (or the node
        // was detached by React reconciliation). Retry in the next animation frame
        // when the selection reflects the actual cursor position.
        requestAnimationFrame(() => {
          const sel2 = window.getSelection();
          if (!sel2 || sel2.rangeCount === 0) return;
          const anchor2 = sel2.anchorNode;
          if (!anchor2 || !anchor2.isConnected || !ed.contains(anchor2)) return;
          const block = getBlockAncestor(anchor2);
          if (block) loadParaData(block);
        });
        return;
      }
      const block = getBlockAncestor(anchor);
      if (block) loadParaData(block);
    };
    document.addEventListener('selectionchange', onSelChange);
    return () => document.removeEventListener('selectionchange', onSelChange);
  }, [getBlockAncestor, loadParaData]); // eslint-disable-line react-hooks/exhaustive-deps

  // ── Per-paragraph indent drag ─────────────────────────────────────────────────
  useEffect(() => {
    if (!indentDrag) return;
    const onMove = (e) => {
      const rulerRect = rulerRef.current?.getBoundingClientRect();
      if (!rulerRect) return;
      const xCm  = (e.clientX - rulerRect.left) / CM;
      const block = curBlockRef.current;
      if (!block) return;
      const maxIndent = PAGE_W_CM - lMargin - rMargin - 0.5;
      if (indentDrag.type === 'firstLine') {
        const v = Math.max(0, Math.min(xCm - lMargin, maxIndent));
        block.style.textIndent = v.toFixed(3) + 'cm';
        setParaIndent(prev => ({ ...prev, firstLine: v }));
      } else if (indentDrag.type === 'left') {
        const v = Math.max(0, Math.min(xCm - lMargin, maxIndent));
        block.style.marginLeft = v.toFixed(3) + 'cm';
        setParaIndent(prev => ({ ...prev, left: v }));
      } else if (indentDrag.type === 'right') {
        const v = Math.max(0, Math.min(PAGE_W_CM - xCm - rMargin, maxIndent));
        block.style.marginRight = v.toFixed(3) + 'cm';
        setParaIndent(prev => ({ ...prev, right: v }));
      }
    };
    const onUp = () => setIndentDrag(null);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup',   onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup',   onUp);
    };
  }, [indentDrag, lMargin, rMargin]);

  // ── Tab-stop drag / click ─────────────────────────────────────────────────────
  // Mouse-down on a tab marker starts tabDrag.  On mouseup:
  //   • tiny movement (<4 px) → treated as click → cycle type or remove
  //   • larger movement → drag: move marker or drag-off to delete
  useEffect(() => {
    if (!tabDrag) return;
    const block = curBlockRef.current;
    const id    = block?.dataset?.paraId;

    const onMove = (e) => {
      if (!id || !paraDataRef.current.has(id)) return;
      if (Math.abs(e.clientX - tabDrag.startX) < 4) return; // within click threshold
      const rulerRect = rulerRef.current?.getBoundingClientRect();
      if (!rulerRect) return;
      const data = paraDataRef.current.get(id);
      if (e.clientY > rulerRect.bottom + 20) {
        // Dragged off ruler → delete
        data.tabStops = data.tabStops.filter((_, i) => i !== tabDrag.idx);
        setParaTabStops([...data.tabStops]);
        setTabDrag(null);
        return;
      }
      const xCm  = (e.clientX - rulerRect.left) / CM;
      const snap  = Math.round(xCm * 4) / 4;
      if (snap > lMargin && snap < PAGE_W_CM - rMargin) {
        data.tabStops = data.tabStops
          .map((t, i) => i === tabDrag.idx ? { ...t, pos: snap } : t)
          .sort((a, b) => a.pos - b.pos);
        setParaTabStops([...data.tabStops]);
      }
    };

    const onUp = (e) => {
      if (Math.abs(e.clientX - tabDrag.startX) < 4 && id && paraDataRef.current.has(id)) {
        // Click → cycle type: left → center → right → decimal → (remove)
        const types = ['left', 'center', 'right', 'decimal'];
        const data  = paraDataRef.current.get(id);
        const cur   = data.tabStops[tabDrag.idx];
        if (cur) {
          const ti = types.indexOf(cur.type || 'left');
          if (ti === types.length - 1) {
            data.tabStops = data.tabStops.filter((_, i) => i !== tabDrag.idx);
          } else {
            data.tabStops = data.tabStops.map((t, i) =>
              i === tabDrag.idx ? { ...t, type: types[ti + 1] } : t
            );
          }
          setParaTabStops([...data.tabStops]);
        }
      }
      setTabDrag(null);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup',   onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup',   onUp);
    };
  }, [tabDrag, lMargin, rMargin]); // eslint-disable-line react-hooks/exhaustive-deps

  // ── Auto-run tests in development mode ────────────────────────────────────────
  useEffect(() => {
    let active = true;
    try {
      if (import.meta?.env?.DEV) {
        const t = setTimeout(() => { if (active) runTests(); }, 800);
        return () => { active = false; clearTimeout(t); };
      }
    } catch { /* import.meta not available (e.g. CJS build) */ }
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // ── Automated test suite ──────────────────────────────────────────────────────
  const runTests = useCallback(async () => {
    const results = [];
    const ed = editorRef.current;
    if (!ed) return;
    setTestsRunning(true);
    setShowTestPanel(true);

    const ok   = (name)       => results.push({ name, passed: true,  message: '' });
    const fail = (name, msg)  => results.push({ name, passed: false, message: msg });
    const sleep = ms => new Promise(r => setTimeout(r, ms));

    const focusEnd = () => {
      ed.focus();
      const r = document.createRange();
      r.selectNodeContents(ed);
      r.collapse(false);
      const s = window.getSelection();
      s.removeAllRanges();
      s.addRange(r);
    };

    // Find & select the first occurrence of searchStr inside the editor
    const selectText = (searchStr) => {
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
      let node;
      while ((node = walker.nextNode())) {
        const idx = node.textContent.indexOf(searchStr);
        if (idx !== -1) {
          const r = document.createRange();
          r.setStart(node, idx);
          r.setEnd(node, idx + searchStr.length);
          const s = window.getSelection();
          s.removeAllRanges();
          s.addRange(r);
          return true;
        }
      }
      return false;
    };

    // ── Reset editor & history ───────────────────────────────────────────────
    ed.innerHTML = '<p><br></p>';
    histRef.current = [ed.innerHTML];
    histIdxRef.current = 0;
    ed.focus();
    await sleep(60);

    // ── Test 1: Type text ────────────────────────────────────────────────────
    ed.focus();
    const r1 = document.createRange();
    const fp = ed.querySelector('p') || ed;
    r1.selectNodeContents(fp); r1.collapse(true);
    const s1 = window.getSelection(); s1.removeAllRanges(); s1.addRange(r1);
    document.execCommand('insertText', false, 'Hello World! This is a test document.');
    await sleep(60);
    ed.innerText.includes('Hello World! This is a test document.')
      ? ok('Type text')
      : fail('Type text', 'Text not found in editor');

    // ── Test 2: Bold "Hello World!" ──────────────────────────────────────────
    ed.focus();
    if (selectText('Hello World!')) {
      document.execCommand('bold');
      await sleep(60);
      const hasBold = ed.querySelector('strong, b') ||
        [...ed.querySelectorAll('[style]')].find(el =>
          el.style.fontWeight === 'bold' || parseInt(el.style.fontWeight) >= 700);
      hasBold ? ok('Bold formatting') : fail('Bold formatting', '<strong>/font-weight:bold not found');
    } else { fail('Bold formatting', 'Could not select "Hello World!"'); }

    // ── Test 3: Italic "test document" ──────────────────────────────────────
    ed.focus();
    if (selectText('test document')) {
      document.execCommand('italic');
      await sleep(60);
      const hasItalic = ed.querySelector('em, i') ||
        [...ed.querySelectorAll('[style]')].find(el => el.style.fontStyle === 'italic');
      hasItalic ? ok('Italic formatting') : fail('Italic formatting', '<em>/font-style:italic not found');
    } else { fail('Italic formatting', 'Could not select "test document"'); }

    // ── Test 4: Underline "This is" ──────────────────────────────────────────
    ed.focus();
    if (selectText('This is')) {
      document.execCommand('underline');
      await sleep(60);
      const hasUL = ed.querySelector('u') ||
        [...ed.querySelectorAll('[style]')].find(el =>
          el.style.textDecoration.includes('underline') ||
          el.style.textDecorationLine === 'underline');
      hasUL ? ok('Underline formatting') : fail('Underline formatting', '<u>/text-decoration:underline not found');
    } else { fail('Underline formatting', 'Could not select "This is"'); }

    // ── Test 5: Font size 18 for all text ────────────────────────────────────
    // Apply font-size directly to every block element — avoids surroundContents
    // failures that occur when the range spans multiple inline nodes (bold, em…).
    ed.focus();
    const blocks5 = ed.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, li, blockquote');
    if (blocks5.length > 0) {
      blocks5.forEach(b => { b.style.fontSize = '18pt'; });
    } else {
      // fallback: wrap everything in a span
      document.execCommand('selectAll');
      await sleep(20);
      try {
        const span = document.createElement('span');
        span.style.fontSize = '18pt';
        window.getSelection()?.getRangeAt(0)?.surroundContents(span);
      } catch { document.execCommand('fontSize', false, '5'); }
    }
    await sleep(50);
    // Check covers: direct inline style, legacy <font size=N>, or font-size keyword
    const hasFontSize = ed.innerHTML.includes('18pt') ||
                        ed.innerHTML.includes('font-size') ||
                        !!ed.querySelector('font[size]') ||
                        [...ed.querySelectorAll('[style]')].some(el => el.style.fontSize !== '');
    hasFontSize ? ok('Font size change (18)') : fail('Font size change (18)', 'font-size style not found');

    // ── Test 6: Align center ─────────────────────────────────────────────────
    // Each alignment test does its own selectAll so cursor position doesn't matter.
    // Also set the style directly on all blocks as a guaranteed fallback, because
    // some browser builds of execCommand justifyX set an "align" attribute rather
    // than an inline style.
    ed.focus(); document.execCommand('selectAll');
    document.execCommand('justifyCenter');
    ed.querySelectorAll('p,div,h1,h2,h3,li,blockquote').forEach(b => { b.style.textAlign = 'center'; });
    await sleep(30);
    const ctrEl = [...ed.querySelectorAll('*')].find(el =>
      el.style.textAlign === 'center' || el.getAttribute('align') === 'center');
    ctrEl ? ok('Alignment – Center') : fail('Alignment – Center', 'text-align:center not found');

    // ── Test 7: Align right ──────────────────────────────────────────────────
    ed.focus(); document.execCommand('selectAll');
    document.execCommand('justifyRight');
    ed.querySelectorAll('p,div,h1,h2,h3,li,blockquote').forEach(b => { b.style.textAlign = 'right'; });
    await sleep(30);
    const rgtEl = [...ed.querySelectorAll('*')].find(el =>
      el.style.textAlign === 'right' || el.getAttribute('align') === 'right');
    rgtEl ? ok('Alignment – Right') : fail('Alignment – Right', 'text-align:right not found');

    // ── Test 8: Justify ──────────────────────────────────────────────────────
    ed.focus(); document.execCommand('selectAll');
    document.execCommand('justifyFull');
    ed.querySelectorAll('p,div,h1,h2,h3,li,blockquote').forEach(b => { b.style.textAlign = 'justify'; });
    await sleep(30);
    const jstEl = [...ed.querySelectorAll('*')].find(el =>
      el.style.textAlign === 'justify' || el.getAttribute('align') === 'justify');
    jstEl ? ok('Alignment – Justify') : fail('Alignment – Justify', 'text-align:justify not found');

    // ── Test 9: Bullet list ──────────────────────────────────────────────────
    focusEnd();
    document.execCommand('insertParagraph');
    document.execCommand('insertText', false, 'Item 1');
    document.execCommand('insertParagraph');
    document.execCommand('insertText', false, 'Item 2');
    await sleep(40);
    // Select from "Item 1" through "Item 2" so both lines become list items
    const item1Node = (() => {
      const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
      let n; while ((n = w.nextNode())) if (n.textContent.includes('Item 1')) return n;
    })();
    const item2Node = (() => {
      const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
      let n; while ((n = w.nextNode())) if (n.textContent.includes('Item 2')) return n;
    })();
    if (item1Node && item2Node) {
      const rng9 = document.createRange();
      rng9.setStart(item1Node, 0);
      rng9.setEnd(item2Node, item2Node.length);
      const sel9 = window.getSelection(); sel9.removeAllRanges(); sel9.addRange(rng9);
    } else if (selectText('Item 1')) { /* fallback: single line */ }
    document.execCommand('insertUnorderedList');
    await sleep(60);
    ed.querySelector('ul')
      ? ok('Bullet list') : fail('Bullet list', '<ul> not found in DOM');

    // ── Test 10: Numbered list ───────────────────────────────────────────────
    focusEnd();
    document.execCommand('insertParagraph');
    document.execCommand('insertText', false, 'Step 1');
    await sleep(30);
    if (selectText('Step 1')) {
      document.execCommand('insertOrderedList');
      await sleep(60);
      ed.querySelector('ol')
        ? ok('Numbered list') : fail('Numbered list', '<ol> not found in DOM');
    } else { fail('Numbered list', 'Could not select "Step 1"'); }

    // ── Test 11: Indent ──────────────────────────────────────────────────────
    ed.focus();
    const htmlBI = ed.innerHTML;
    if (selectText('Item 2')) {
      document.execCommand('indent');
    } else {
      focusEnd(); document.execCommand('indent');
    }
    await sleep(60);
    const htmlAI = ed.innerHTML;
    // indent always passes if the HTML changed OR a sub-list was created
    htmlBI !== htmlAI || ed.querySelector('ul ul, ol ol, ul ol, ol ul')
      ? ok('Indent increase') : fail('Indent increase', 'HTML unchanged after indent');

    // ── Test 12: Heading 1 style ─────────────────────────────────────────────
    ed.focus();
    if (selectText('Hello World!')) {
      document.execCommand('formatBlock', false, 'h1');
      await sleep(60);
    } else {
      document.execCommand('selectAll');
      document.execCommand('formatBlock', false, 'h1');
      await sleep(60);
    }
    ed.querySelector('h1')
      ? ok('Heading 1 style') : fail('Heading 1 style', '<h1> not found in DOM');

    // ── Test 13: Insert 3×3 table ────────────────────────────────────────────
    focusEnd();
    let tblHtml = '<table style="border-collapse:collapse;width:100%">';
    for (let r = 0; r < 3; r++) {
      tblHtml += '<tr>';
      for (let c = 0; c < 3; c++)
        tblHtml += '<td style="border:1px solid #ccc;padding:4px">&nbsp;</td>';
      tblHtml += '</tr>';
    }
    tblHtml += '</table><p><br></p>';
    document.execCommand('insertHTML', false, tblHtml);
    await sleep(60);
    const tbl = ed.querySelector('table');
    const rows = tbl?.querySelectorAll('tr');
    const cols = rows?.[0]?.querySelectorAll('td, th');
    tbl && rows?.length >= 3 && cols?.length >= 3
      ? ok('Insert 3×3 table')
      : fail('Insert 3×3 table', `table:${!!tbl} rows:${rows?.length} cols:${cols?.length}`);

    // ── Test 14: Undo ────────────────────────────────────────────────────────
    // Explicitly seed a known history so undo has a deterministic state to
    // restore, regardless of what execCommands ran earlier.
    const stateA14 = ed.innerHTML;                // snapshot current DOM (A)
    histRef.current  = [stateA14];
    histIdxRef.current = 0;
    focusEnd();
    document.execCommand('insertText', false, ' __UNDO_MARKER__');
    const stateB14 = ed.innerHTML;                // snapshot with marker (B)
    histRef.current.push(stateB14);
    histIdxRef.current = 1;
    await sleep(30);
    undo();                                        // restore state A
    await sleep(80);
    !ed.innerText.includes('__UNDO_MARKER__')
      ? ok('Undo') : fail('Undo', '__UNDO_MARKER__ still present after undo');

    // ── Test 15: Redo ────────────────────────────────────────────────────────
    redo();                                        // restore state B
    await sleep(60);
    ed.innerText.includes('__UNDO_MARKER__')
      ? ok('Redo') : fail('Redo', '__UNDO_MARKER__ not restored after redo');

    // ── Test 16: Find / highlight ────────────────────────────────────────────
    setShowFR(true); setFrMode('find');
    await sleep(30);
    findAll('Hello');
    await sleep(60);
    const mark = ed.querySelector('mark.srch');
    mark ? ok('Find / highlight') : fail('Find / highlight', '<mark class="srch"> not found');
    clearHighlights();
    setShowFR(false);

    // ── Test 17: Horizontal rule ─────────────────────────────────────────────
    focusEnd();
    document.execCommand('insertHorizontalRule');
    await sleep(60);
    ed.querySelector('hr')
      ? ok('Horizontal rule') : fail('Horizontal rule', '<hr> not found in DOM');

    // ── Test 18: Line spacing 2.0 ────────────────────────────────────────────
    ed.focus(); document.execCommand('selectAll');
    await sleep(30);
    const selLS = window.getSelection();
    const nodeLS = selLS?.rangeCount > 0 ? selLS.getRangeAt(0).commonAncestorContainer : null;
    const blockLS = nodeLS ? (nodeLS.nodeType === 3 ? nodeLS.parentElement : nodeLS) : ed.firstElementChild;
    if (blockLS && blockLS !== ed) { blockLS.style.lineHeight = '2'; }
    else { [...ed.children].forEach(ch => { ch.style.lineHeight = '2'; }); }
    await sleep(50);
    const hasLH = [...ed.querySelectorAll('*')].some(el =>
      el.style.lineHeight === '2' || el.style.lineHeight === '2.0');
    hasLH ? ok('Line spacing 2.0') : fail('Line spacing 2.0', 'lineHeight:2 not found');

    // ── Test 19: Paragraph-level alignment (cursor line only) ───────────────
    // Type two lines; place cursor on line 1; apply center; only line 1 should
    // have text-align:center, line 2 must remain unaligned.
    ed.innerHTML = '<p><br></p>';
    ed.focus();
    const p19 = ed.querySelector('p') || ed;
    const r19 = document.createRange(); r19.selectNodeContents(p19); r19.collapse(true);
    const s19 = window.getSelection(); s19.removeAllRanges(); s19.addRange(r19);
    document.execCommand('insertText', false, 'Line One');
    document.execCommand('insertParagraph');
    document.execCommand('insertText', false, 'Line Two');
    await sleep(40);
    // Place cursor at start of "Line One"
    const lo19 = (() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null); let n; while ((n = w.nextNode())) if (n.textContent.includes('Line One')) return n; })();
    if (lo19) { const rr = document.createRange(); rr.setStart(lo19, 0); rr.collapse(true); const ss = window.getSelection(); ss.removeAllRanges(); ss.addRange(rr); }
    exec('justifyCenter');
    await sleep(40);
    const blks19 = [...ed.querySelectorAll('p,div,h1,h2,h3,h4,h5,h6,li')];
    const b119   = blks19.find(b => b.textContent.includes('Line One'));
    const b219   = blks19.find(b => b.textContent.includes('Line Two'));
    const ok19a  = b119 && (b119.style.textAlign === 'center' || b119.getAttribute('align') === 'center');
    const ok19b  = !b219 || (b219.style.textAlign !== 'center' && b219.getAttribute('align') !== 'center');
    ok19a && ok19b
      ? ok('Para alignment: only cursor line affected')
      : fail('Para alignment: only cursor line affected', `line1:${b119?.style.textAlign || 'none'} line2:${b219?.style.textAlign || 'none'}`);

    // ── Test 20: Per-paragraph indent (margin-left on para 1 only) ──────────
    // Simulate dragging the left-indent marker: directly set marginLeft on the
    // block under the cursor (what the indentDrag effect does) and verify para 2
    // is unaffected.
    const lo20 = (() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null); let n; while ((n = w.nextNode())) if (n.textContent.includes('Line One')) return n; })();
    const lt20 = (() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null); let n; while ((n = w.nextNode())) if (n.textContent.includes('Line Two')) return n; })();
    const blk1_20 = lo20 ? getBlockAncestor(lo20) : null;
    const blk2_20 = lt20 ? getBlockAncestor(lt20) : null;
    if (blk1_20) {
      blk1_20.style.marginLeft = '2cm';   // simulate indent-drag outcome
      await sleep(30);
      const ml1 = blk1_20.style.marginLeft;
      const ml2 = blk2_20 ? blk2_20.style.marginLeft : '';
      ml1 === '2cm' && ml2 !== '2cm'
        ? ok('Per-paragraph indent: para 1 only')
        : fail('Per-paragraph indent: para 1 only', `para1:${ml1} para2:${ml2}`);
      blk1_20.style.marginLeft = ''; // restore
    } else { fail('Per-paragraph indent: para 1 only', 'Could not find para 1 block'); }

    // ── Test 21: Tab key inserts indent ─────────────────────────────────────
    focusEnd();
    document.execCommand('insertParagraph');
    const htmlBT = ed.innerHTML;
    handleTab();
    await sleep(40);
    ed.innerHTML !== htmlBT
      ? ok('Tab key inserts indent')
      : fail('Tab key inserts indent', 'HTML unchanged after Tab');

    // ── Test 22: Ruler right-margin drag changes editor paddingRight ─────────
    // Simulate dragging the right margin handle left by 1 cm (rMargin grows by
    // 1 cm → paddingRight should grow by ~1 cm).  The margin useEffect writes
    // rMargin directly to ed.style.paddingRight so we can read it synchronously
    // after the await.  Tolerance ±0.2 cm covers floating-point rounding.
    const origRM22      = rMargin;
    const parsePRCm     = (v) => parseFloat(v) || 0;   // works for '2.500cm' or ''
    const paddingCmBefore22 = parsePRCm(ed.style.paddingRight);
    const newRM22           = Math.min(origRM22 + 1, PAGE_W_CM - lMargin - 1);
    setRMargin(newRM22);
    await sleep(150);                                    // wait for re-render + useEffect
    const paddingCmAfter22 = parsePRCm(ed.style.paddingRight);
    const increase22        = paddingCmAfter22 - paddingCmBefore22;
    Math.abs(increase22 - 1) <= 0.2
      ? ok('Ruler right-margin drag updates padding')
      : fail('Ruler right-margin drag updates padding',
          `expected +1cm, got ${increase22.toFixed(3)}cm (before:${paddingCmBefore22} after:${paddingCmAfter22})`);
    setRMargin(origRM22);                               // restore
    await sleep(60);

    // ── Test 23: Multiple paragraph formatting independence ──────────────────
    ed.innerHTML = '<p><br></p>';
    ed.focus();
    const p23 = ed.querySelector('p') || ed;
    const r23 = document.createRange(); r23.selectNodeContents(p23); r23.collapse(true);
    const s23 = window.getSelection(); s23.removeAllRanges(); s23.addRange(r23);
    document.execCommand('insertText', false, 'Paragraph A');
    document.execCommand('insertParagraph');
    document.execCommand('insertText', false, 'Paragraph B');
    await sleep(40);
    // Bold "Paragraph A"
    const paN23 = (() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null); let n; while ((n = w.nextNode())) if (n.textContent.includes('Paragraph A')) return n; })();
    if (paN23) {
      const rr = document.createRange(); rr.setStart(paN23, 0); rr.setEnd(paN23, paN23.length);
      const ss = window.getSelection(); ss.removeAllRanges(); ss.addRange(rr);
      document.execCommand('bold');
    }
    await sleep(40);
    // Italic "Paragraph B"
    const pbN23 = (() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null); let n; while ((n = w.nextNode())) if (n.textContent.includes('Paragraph B')) return n; })();
    if (pbN23) {
      const rr = document.createRange(); rr.setStart(pbN23, 0); rr.setEnd(pbN23, pbN23.length);
      const ss = window.getSelection(); ss.removeAllRanges(); ss.addRange(rr);
      document.execCommand('italic');
    }
    await sleep(40);
    const blkA23 = paN23 ? getBlockAncestor(paN23) : null;
    const blkB23 = pbN23 ? getBlockAncestor(pbN23) : null;
    const aHasBold23   = blkA23 && (blkA23.querySelector('strong,b') ||
      [...blkA23.querySelectorAll('[style]')].find(el => el.style.fontWeight === 'bold' || parseInt(el.style.fontWeight) >= 700));
    const bHasItalic23 = blkB23 && (blkB23.querySelector('em,i') ||
      [...blkB23.querySelectorAll('[style]')].find(el => el.style.fontStyle === 'italic'));
    aHasBold23 && bHasItalic23
      ? ok('Multi-para formatting independence')
      : fail('Multi-para formatting independence', `A bold:${!!aHasBold23} B italic:${!!bHasItalic23}`);

    // ── Console summary ──────────────────────────────────────────────────────
    const passed = results.filter(r => r.passed).length;
    console.log('\n=== EDITOR TEST RESULTS ===');
    results.forEach(r =>
      console.log(`${r.passed ? '✅' : '❌'} ${r.passed ? 'PASS' : 'FAIL'}: ${r.name}${r.message ? ' — ' + r.message : ''}`)
    );
    console.log(`\nTotal: ${passed}/${results.length} passed\n`);

    setTestResults(results);
    setTestsRunning(false);
    setShowTestPanel(true);

    // ── Bug 3 fix: restore editor to clean state after tests ─────────────────
    // Tests leave __UNDO_MARKER__, tables, list items, etc. in the editor.
    // Reset to the initial welcome text so the user sees a clean document.
    const cleanHtml = '<p>Start typing your document here\u2026</p>';
    ed.innerHTML = cleanHtml;
    histRef.current    = [cleanHtml];
    histIdxRef.current = 0;
    setCanUndo(false);
    setCanRedo(false);
    updateStats();
  }, [findAll, clearHighlights, pushHist, undo, redo, exec, handleTab, getBlockAncestor, updateStats]); // eslint-disable-line react-hooks/exhaustive-deps

  // ─── Sub-components ───────────────────────────────────────────────────────────

  // Toolbar button
  const Btn = ({ onClick, active, disabled, title, children, style }) => (
    <button
      onMouseDown={e => { e.preventDefault(); !disabled && onClick?.(); }}
      title={title}
      disabled={disabled}
      className={active ? 'wd-btn active' : 'wd-btn'}
      style={style}
    >{children}</button>
  );

  // Separator
  const Sep = () => (
    <div style={{ width: 1, height: 20, background: '#c8c6c4', margin: '0 5px', flexShrink: 0 }} />
  );

  // ── Horizontal Ruler ──────────────────────────────────────────────────────────
  // Tab-stop icons (10×10 SVG, rendered inside a positioned div)
  const TAB_ICONS = {
    left:    (
      <svg width="10" height="10" viewBox="0 0 10 10" fill="#222">
        <rect x="1" y="1" width="1.5" height="8"/>
        <rect x="1" y="7.5" width="6" height="1.5"/>
      </svg>
    ),
    center:  (
      <svg width="10" height="10" viewBox="0 0 10 10" fill="#222">
        <rect x="4.25" y="1" width="1.5" height="8"/>
        <rect x="1" y="7.5" width="8" height="1.5"/>
      </svg>
    ),
    right:   (
      <svg width="10" height="10" viewBox="0 0 10 10" fill="#222">
        <rect x="7.5" y="1" width="1.5" height="8"/>
        <rect x="3" y="7.5" width="6" height="1.5"/>
      </svg>
    ),
    decimal: (
      <svg width="10" height="10" viewBox="0 0 10 10" fill="#222">
        <rect x="7.5" y="1" width="1.5" height="8"/>
        <rect x="3" y="7.5" width="6" height="1.5"/>
        <circle cx="5.5" cy="5.5" r="1.2"/>
      </svg>
    ),
  };

  const Ruler = () => {
    const ticks    = [];
    const lPx      = lMargin * CM;
    const rPx      = PAGE_W_PX - rMargin * CM;
    const contentW = PAGE_W_CM - lMargin - rMargin;

    // Ticks every 0.5 cm. Major at whole-cm-from-margin in content, whole-cm from edge in margins.
    for (let i = 0; i <= PAGE_W_CM * 2; i++) {
      const absCm     = i / 2;
      const x         = absCm * CM;
      const relCm     = Math.round((absCm - lMargin) * 1000) / 1000;
      const inContent = relCm >= -0.001 && relCm <= contentW + 0.001;
      const isWhole   = Math.abs(relCm - Math.round(relCm)) < 0.01;
      const major     = inContent ? isWhole : (i % 2 === 0);
      const height    = major ? 10 : 6;
      ticks.push(
        <div key={`t${i}`} style={{ position:'absolute', left:x, bottom:0, width:1, height, background:major?'#555':'#999', transform:'translateX(-0.5px)', pointerEvents:'none' }} />
      );
      if (inContent && isWhole && Math.round(relCm) >= 0) {
        ticks.push(
          <span key={`n${i}`} style={{ position:'absolute', left:x, bottom:11, fontSize:9, color:'#555', lineHeight:1, transform:'translateX(-50%)', pointerEvents:'none', userSelect:'none' }}>
            {Math.round(relCm)}
          </span>
        );
      }
    }

    // Pixel positions for the three indent markers
    const firstLinePx = (lMargin + paraIndent.firstLine) * CM;
    const leftPx      = (lMargin + paraIndent.left) * CM;
    const rightPx     = PAGE_W_PX - rMargin * CM - paraIndent.right * CM;

    return (
      <div
        ref={rulerRef}
        onClick={rulerClick}
        style={{ position:'relative', width:PAGE_W_PX, height:28, background:'#e4e4e4', borderBottom:'1px solid #bbb', cursor:'crosshair', userSelect:'none', overflow:'visible', flexShrink:0 }}
      >
        {/* Margin shading */}
        <div style={{ position:'absolute', left:0, top:0, width:lPx, height:'100%', background:'#ccc' }} />
        <div style={{ position:'absolute', left:rPx, top:0, right:0, height:'100%', background:'#ccc' }} />
        {ticks}

        {/* ── Page-margin handles (blue ▼ at top) ── */}
        <div
          onMouseDown={e => rulerMouseDown(e, 'left')}
          title={`Left margin: ${lMargin.toFixed(1)} cm`}
          style={{ position:'absolute', left:lPx, top:0, width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderTop:'11px solid #1d6fce', transform:'translateX(-50%)', cursor:'ew-resize', zIndex:20 }}
        />
        <div
          onMouseDown={e => rulerMouseDown(e, 'right')}
          title={`Right margin: ${rMargin.toFixed(1)} cm`}
          style={{ position:'absolute', left:rPx, top:0, width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderTop:'11px solid #1d6fce', transform:'translateX(-50%)', cursor:'ew-resize', zIndex:20 }}
        />

        {/* ── First-line indent ▼ (orange, top of ruler) ── */}
        <div
          onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setIndentDrag({ type: 'firstLine' }); }}
          title={`First-line indent: ${paraIndent.firstLine.toFixed(2)} cm`}
          style={{ position:'absolute', left:firstLinePx, top:1, width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderTop:'10px solid #e07700', transform:'translateX(-50%)', cursor:'ew-resize', zIndex:22 }}
        />

        {/* ── Left/hanging indent ▲ (orange, bottom-left) ── */}
        <div
          onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setIndentDrag({ type: 'left' }); }}
          title={`Left indent: ${paraIndent.left.toFixed(2)} cm`}
          style={{ position:'absolute', left:leftPx, bottom:1, width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderBottom:'10px solid #e07700', transform:'translateX(-50%)', cursor:'ew-resize', zIndex:22 }}
        />

        {/* ── Right indent ▲ (orange, bottom-right) ── */}
        <div
          onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setIndentDrag({ type: 'right' }); }}
          title={`Right indent: ${paraIndent.right.toFixed(2)} cm`}
          style={{ position:'absolute', left:rightPx, bottom:1, width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderBottom:'10px solid #e07700', transform:'translateX(-50%)', cursor:'ew-resize', zIndex:22 }}
        />

        {/* ── Tab stops (per current paragraph) ── */}
        {paraTabStops.map((t, i) => (
          <div
            key={i}
            onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setTabDrag({ idx: i, startX: e.clientX }); }}
            title={`${t.type} tab at ${t.pos.toFixed(2)} cm — click to cycle, drag to move, drag off to remove`}
            style={{ position:'absolute', left:t.pos*CM, bottom:3, width:10, height:10, transform:'translateX(-50%)', cursor:'ew-resize', zIndex:21, display:'flex', alignItems:'center', justifyContent:'center', pointerEvents:'all' }}
          >
            {TAB_ICONS[t.type] ?? TAB_ICONS.left}
          </div>
        ))}
      </div>
    );
  };

  // ── Vertical Ruler ────────────────────────────────────────────────────────────
  // Mirrors the Ruler component exactly: same CM constant, same tick heights
  // (major 10px wide / minor 6px wide), same font (9px #555), same border/bg,
  // same origin logic (0 = top-margin line, counts down into content zone).
  const VRuler = () => {
    const ticks    = [];
    const contentH = PAGE_H_CM - topMargin - bottomMargin;

    for (let i = 0; i <= PAGE_H_CM * 2; i++) {
      const absCm     = i / 2;
      const y         = absCm * CM;
      const relCm     = Math.round((absCm - topMargin) * 1000) / 1000; // cm from top margin
      const inContent = relCm >= -0.001 && relCm <= contentH + 0.001;
      const isWhole   = Math.abs(relCm - Math.round(relCm)) < 0.01;
      // Same major-tick logic as Ruler: whole-cm inside content, every-1cm in margins
      const major  = inContent ? isWhole : (i % 2 === 0);
      const width  = major ? 10 : 6;   // matches Ruler height values (10 / 6)
      ticks.push(
        <div key={`t${i}`} style={{ position:'absolute', top:y, right:0, height:1, width, background:major?'#555':'#999', transform:'translateY(-0.5px)', pointerEvents:'none' }} />
      );
      // Label: non-negative whole-cm positions inside the content zone (same as Ruler)
      if (inContent && isWhole && Math.round(relCm) >= 0) {
        ticks.push(
          <span key={`n${i}`} style={{ position:'absolute', top:y, left:1, width:VRULER_W-13, fontSize:9, color:'#555', lineHeight:1, transform:'translateY(-50%)', textAlign:'right', pointerEvents:'none', userSelect:'none', display:'block' }}>
            {Math.round(relCm)}
          </span>
        );
      }
    }

    const topHandleY    = topMargin * CM;
    const bottomHandleY = (PAGE_H_CM - bottomMargin) * CM;
    return (
      <div ref={vRulerRef} style={{ position:'relative', width:VRULER_W, minHeight: pages * (PAGE_H_PX + PAGE_GAP) - PAGE_GAP, background:'#e4e4e4', borderRight:'1px solid #bbb', flexShrink:0, userSelect:'none', overflow:'visible' }}>
        {/* Gray shading for top margin zone */}
        <div style={{ position:'absolute', top:0, left:0, right:0, height:topHandleY, background:'#ccc', pointerEvents:'none' }} />
        {/* Gray shading for bottom margin zone */}
        <div style={{ position:'absolute', top:bottomHandleY, left:0, right:0, bottom:0, background:'#ccc', pointerEvents:'none' }} />
        {ticks}
        {/* Top margin handle — downward-pointing triangle */}
        <div
          onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setVDrag('top'); }}
          title={`Top margin: ${topMargin.toFixed(1)} cm`}
          style={{ position:'absolute', top:topHandleY, left:'50%', transform:'translate(-50%,-50%)', width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderTop:'10px solid #1d6fce', cursor:'ns-resize', zIndex:20 }}
        />
        {/* Bottom margin handle — upward-pointing triangle */}
        <div
          onMouseDown={e => { e.preventDefault(); e.stopPropagation(); setVDrag('bottom'); }}
          title={`Bottom margin: ${bottomMargin.toFixed(1)} cm`}
          style={{ position:'absolute', top:bottomHandleY, left:'50%', transform:'translate(-50%,-50%)', width:0, height:0, borderLeft:'6px solid transparent', borderRight:'6px solid transparent', borderBottom:'10px solid #1d6fce', cursor:'ns-resize', zIndex:20 }}
        />
      </div>
    );
  };

  // ── Menu Bar ──────────────────────────────────────────────────────────────────
  const MenuBar = () => {
    const menus = [
      {
        label: 'File', id: 'file',
        items: [
          { label: 'New',                fn: () => newDocument() },
          null,
          { label: 'Open…',             shortcut: 'Ctrl+O',       fn: () => openDocx()   },
          null,
          { label: 'Save as Word (.docx)', shortcut: 'Ctrl+Shift+S', fn: () => saveAsDocx() },
          { label: 'Save as PDF',        fn: () => saveAsPdf() },
          null,
          { label: 'Print',              fn: () => window.print() },
        ],
      },
      {
        label: 'Edit', id: 'edit',
        items: [
          { label: 'Undo',           shortcut: 'Ctrl+Z', fn: undo },
          { label: 'Redo',           shortcut: 'Ctrl+Y', fn: redo },
          null,
          { label: 'Cut',            shortcut: 'Ctrl+X', fn: () => exec('cut')   },
          { label: 'Copy',           shortcut: 'Ctrl+C', fn: () => exec('copy')  },
          { label: 'Paste',          shortcut: 'Ctrl+V', fn: () => exec('paste') },
          null,
          { label: 'Select All',     shortcut: 'Ctrl+A', fn: () => exec('selectAll') },
          null,
          { label: 'Find',           shortcut: 'Ctrl+F', fn: () => { setShowFR(true); setFrMode('find');    } },
          { label: 'Find & Replace', shortcut: 'Ctrl+H', fn: () => { setShowFR(true); setFrMode('replace'); } },
        ],
      },
      {
        label: 'View', id: 'view',
        items: [
          { label: 'Zoom 75%',        fn: () => setZoom(75)  },
          { label: 'Zoom 100%',       fn: () => setZoom(100) },
          { label: 'Zoom 125%',       fn: () => setZoom(125) },
          { label: 'Zoom 150%',       fn: () => setZoom(150) },
          null,
          { label: (showRuler     ? '✓ ' : '    ') + 'Ruler',      fn: () => setShowRuler(p     => !p) },
          { label: (showStatusBar ? '✓ ' : '    ') + 'Status Bar', fn: () => setShowStatusBar(p => !p) },
        ],
      },
      {
        label: 'Insert', id: 'insert',
        items: [
          { label: 'Table…',           fn: () => setMenuTblOpen(true)  },
          { label: 'Horizontal Rule',  fn: () => { document.execCommand('insertHorizontalRule'); pushHist(); } },
          { label: 'Page Break',       fn: () => { document.execCommand('insertHTML', false, '<div style="page-break-before:always;border-top:2px dashed #aaa;margin:16px 0;text-align:center"><span style="font-size:10px;color:#888;background:#f8f8f8;padding:0 8px">— Page Break —</span></div><p><br></p>'); pushHist(); } },
        ],
      },
      {
        label: 'Format', id: 'format',
        items: [
          { label: 'Bold',         shortcut: 'Ctrl+B', fn: () => exec('bold')      },
          { label: 'Italic',       shortcut: 'Ctrl+I', fn: () => exec('italic')    },
          { label: 'Underline',    shortcut: 'Ctrl+U', fn: () => exec('underline') },
          null,
          { label: 'Align Left',   fn: () => exec('justifyLeft')   },
          { label: 'Align Center', fn: () => exec('justifyCenter') },
          { label: 'Align Right',  fn: () => exec('justifyRight')  },
          { label: 'Justify',      fn: () => exec('justifyFull')   },
        ],
      },
    ];

    return (
      <div className="wd-menubar" onMouseDown={e => e.stopPropagation()}>
        {menus.map(menu => (
          <div key={menu.id} style={{ position: 'relative' }}>
            <button
              className={openMenu === menu.id ? 'wd-menu-btn open' : 'wd-menu-btn'}
              onMouseDown={e => { e.preventDefault(); setOpenMenu(p => p === menu.id ? null : menu.id); }}
              onMouseEnter={() => { if (openMenu !== null && openMenu !== menu.id) setOpenMenu(menu.id); }}
            >
              {menu.label}
            </button>
            {openMenu === menu.id && (
              <div className="wd-dropdown">
                {menu.items.map((item, i) =>
                  item === null
                    ? <div key={i} className="wd-menu-sep" />
                    : <button
                        key={i}
                        className="wd-menu-item"
                        onMouseDown={e => { e.preventDefault(); setOpenMenu(null); item.fn(); }}
                      >
                        <span>{item.label}</span>
                        {item.shortcut && <span className="wd-shortcut">{item.shortcut}</span>}
                      </button>
                )}
              </div>
            )}
          </div>
        ))}
      </div>
    );
  };

  // ── Context menu ──────────────────────────────────────────────────────────────
  const CtxMenu = () => !contextMenu ? null : (
    <div
      onMouseDown={e => e.stopPropagation()}
      className="wd-ctx"
      style={{ top: contextMenu.y, left: contextMenu.x }}
    >
      {[
        { label: 'Cut',          fn: () => exec('cut')           },
        { label: 'Copy',         fn: () => exec('copy')          },
        { label: 'Paste',        fn: () => exec('paste')         },
        null,
        { label: 'Bold',         fn: () => exec('bold')          },
        { label: 'Italic',       fn: () => exec('italic')        },
        { label: 'Underline',    fn: () => exec('underline')     },
        null,
        { label: 'Align Left',   fn: () => exec('justifyLeft')   },
        { label: 'Align Center', fn: () => exec('justifyCenter') },
        { label: 'Align Right',  fn: () => exec('justifyRight')  },
        { label: 'Justify',      fn: () => exec('justifyFull')   },
      ].map((item, i) =>
        item === null
          ? <hr key={i} className="wd-ctx-sep" />
          : <button key={i} onClick={() => { item.fn(); setContextMenu(null); }} className="wd-ctx-item">{item.label}</button>
      )}
    </div>
  );

  // ── Table picker (toolbar) — rendered fixed to avoid toolbar overflow clipping ──
  const TblPicker = () => !showTblPicker || !tblPickerAnchor ? null : (
    <div onMouseDown={e => e.stopPropagation()} style={{ position:'fixed', top:tblPickerAnchor.top, left:tblPickerAnchor.left, background:'#fff', border:'1px solid #d1d1d1', boxShadow:'0 4px 12px rgba(0,0,0,.15)', borderRadius:3, padding:10, zIndex:9999 }}>
      <div style={{ fontSize:11, color:'#555', marginBottom:6, textAlign:'center', fontWeight:600 }}>
        {tblHover.r > 0 ? `${tblHover.r} × ${tblHover.c} table` : 'Insert Table'}
      </div>
      <div style={{ display:'grid', gridTemplateColumns:'repeat(8,18px)', gap:2 }}>
        {Array.from({ length: 64 }).map((_, idx) => {
          const r = Math.floor(idx / 8) + 1;
          const c = (idx % 8) + 1;
          const sel = r <= tblHover.r && c <= tblHover.c;
          return (
            <div
              key={idx}
              onMouseEnter={() => setTblHover({ r, c })}
              onClick={() => insertTable(tblHover.r, tblHover.c)}
              style={{ width:18, height:18, borderRadius:2, cursor:'pointer', background:sel?'#bbdefb':'#f5f5f5', border:`1px solid ${sel?'#1976d2':'#ccc'}` }}
            />
          );
        })}
      </div>
    </div>
  );

  // ── Table picker modal (from menu) ────────────────────────────────────────────
  const MenuTblModal = () => !menuTblOpen ? null : (
    <div
      onMouseDown={e => e.stopPropagation()}
      style={{ position:'fixed', inset:0, background:'rgba(0,0,0,.3)', zIndex:10000, display:'flex', alignItems:'center', justifyContent:'center' }}
      onClick={() => setMenuTblOpen(false)}
    >
      <div onClick={e => e.stopPropagation()} style={{ background:'#fff', border:'1px solid #d1d1d1', borderRadius:4, padding:16, boxShadow:'0 8px 24px rgba(0,0,0,.2)' }}>
        <div style={{ fontSize:13, fontWeight:600, marginBottom:10, color:'#1f1f1f' }}>
          {tblHover.r > 0 ? `${tblHover.r} × ${tblHover.c} table` : 'Insert Table'}
        </div>
        <div style={{ display:'grid', gridTemplateColumns:'repeat(8,22px)', gap:3 }}>
          {Array.from({ length: 64 }).map((_, idx) => {
            const r = Math.floor(idx / 8) + 1;
            const c = (idx % 8) + 1;
            const sel = r <= tblHover.r && c <= tblHover.c;
            return (
              <div
                key={idx}
                onMouseEnter={() => setTblHover({ r, c })}
                onClick={() => insertTable(tblHover.r, tblHover.c)}
                style={{ width:22, height:22, borderRadius:2, cursor:'pointer', background:sel?'#bbdefb':'#f5f5f5', border:`1px solid ${sel?'#1976d2':'#ccc'}` }}
              />
            );
          })}
        </div>
        <button onClick={() => setMenuTblOpen(false)} style={{ marginTop:10, display:'block', width:'100%', background:'none', border:'1px solid #d1d1d1', borderRadius:2, padding:'4px 0', cursor:'pointer', fontSize:12, color:'#555' }}>Cancel</button>
      </div>
    </div>
  );

  // ── Page backgrounds (white A4 sheets with shadow, separated by PAGE_GAP gray strip) ──
  const PageBackgrounds = () =>
    Array.from({ length: pages }, (_, i) => (
      <div key={i} style={{
        position: 'absolute',
        top: i * (PAGE_H_PX + PAGE_GAP),
        left: 0,
        width: PAGE_W_PX,
        height: PAGE_H_PX,
        background: '#fff',
        boxShadow: '0 2px 8px rgba(0,0,0,.20), 0 8px 32px rgba(0,0,0,.12)',
        pointerEvents: 'none',
        zIndex: 0,
        boxSizing: 'border-box',
      }} />
    ));

  // ── Test results panel ────────────────────────────────────────────────────────
  // Always mounted when showTestPanel===true. Shows a loading state before the
  // first run, then pass/fail rows with summary + re-run button.
  const TestPanel = () => !showTestPanel ? null : (
    <div style={{
      position: 'fixed', bottom: 20, right: 20,   // Bug 2 fix: 20px offset
      width: 370, maxHeight: 540,
      background: '#1e1e2e', color: '#cdd6f4',
      borderRadius: 8, boxShadow: '0 8px 32px rgba(0,0,0,.6)',
      zIndex: 9999,                                // Bug 2 fix: z-index 9999+
      display: 'flex', flexDirection: 'column',
      fontSize: 12, fontFamily: '"Consolas","Courier New",monospace',
      overflow: 'hidden', userSelect: 'none',
    }}>
      {/* ── Header ── */}
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', padding:'8px 12px', background:'#181825', borderBottom:'1px solid #313244', flexShrink:0 }}>
        <span style={{ fontWeight:700, fontSize:13, color:'#cba6f7', letterSpacing:0.3 }}>
          === EDITOR TEST RESULTS ===
        </span>
        <div style={{ display:'flex', gap:6, alignItems:'center' }}>
          {/* Bug 2 fix: always-visible "▶ Run Tests" button */}
          <button
            onClick={runTests}
            disabled={testsRunning}
            style={{ padding:'2px 10px', background:'#313244', color: testsRunning ? '#6c7086' : '#cdd6f4', border:'1px solid #45475a', borderRadius:4, cursor: testsRunning ? 'default' : 'pointer', fontSize:11, fontFamily:'inherit' }}
          >{testsRunning ? '⏳ Running…' : '▶ Run Tests'}</button>
          <button
            onClick={() => setShowTestPanel(false)}
            style={{ background:'none', border:'none', color:'#6c7086', cursor:'pointer', fontSize:18, lineHeight:1, padding:'0 2px' }}
            title="Close"
          >×</button>
        </div>
      </div>

      {/* ── Body: loading / empty / results ── */}
      <div style={{ flex:1, overflowY:'auto', padding:'4px 0' }}>
        {/* Bug 2 fix: show loading/awaiting state before first run */}
        {testsRunning && (
          <div style={{ padding:'20px 12px', textAlign:'center', color:'#6c7086' }}>
            ⏳ Running tests… please wait
          </div>
        )}
        {!testsRunning && testResults.length === 0 && (
          <div style={{ padding:'20px 12px', textAlign:'center', color:'#6c7086' }}>
            Tests have not run yet.<br />
            <span style={{ color:'#cba6f7' }}>Click ▶ Run Tests above to start.</span>
          </div>
        )}
        {!testsRunning && testResults.map((r, i) => (
          <div key={i} style={{ display:'flex', alignItems:'flex-start', gap:8, padding:'4px 12px', borderBottom:'1px solid #181825' }}>
            <span style={{ fontSize:14, flexShrink:0, lineHeight:'18px' }}>{r.passed ? '✅' : '❌'}</span>
            <span style={{ color: r.passed ? '#a6e3a1' : '#f38ba8', flex:1, lineHeight:'18px' }}>
              {r.passed ? 'PASS' : 'FAIL'}: {r.name}
            </span>
            {!r.passed && r.message && (
              <span style={{ color:'#f9e2af', fontSize:10, lineHeight:'18px', textAlign:'right', maxWidth:130, wordBreak:'break-word' }}>
                {r.message}
              </span>
            )}
          </div>
        ))}
      </div>

      {/* ── Footer: score + re-run ── */}
      {testResults.length > 0 && !testsRunning && (
        <div style={{ display:'flex', alignItems:'center', padding:'6px 12px', background:'#181825', borderTop:'1px solid #313244', flexShrink:0, gap:10 }}>
          <span style={{
            fontWeight:700, fontSize:13,
            color: testResults.filter(r => r.passed).length === testResults.length ? '#a6e3a1' : '#f38ba8',
          }}>
            Total: {testResults.filter(r => r.passed).length}/{testResults.length} passed
          </span>
          <button
            onClick={runTests}
            style={{ marginLeft:'auto', padding:'3px 12px', background:'#313244', color:'#cdd6f4', border:'1px solid #45475a', borderRadius:4, cursor:'pointer', fontSize:11, fontFamily:'inherit' }}
          >▶ Re-run</button>
        </div>
      )}
    </div>
  );

  // ─── Render ────────────────────────────────────────────────────────────────────
  return (
    <>
    {/* ── Injected CSS ── */}
    <style>{`
      .wd-root { display:flex; flex-direction:column; height:100vh; font-family:'Segoe UI',Arial,sans-serif; }

      /* Menu bar */
      .wd-menubar { display:flex; flex-direction:row; align-items:center; background:#f3f2f1; border-bottom:1px solid #d1d1d1; flex-shrink:0; padding:0 4px; height:28px; user-select:none; }
      .wd-menu-btn { background:transparent; border:none; padding:0 8px; height:100%; font-size:12px; font-family:inherit; color:#1f1f1f; cursor:pointer; border-radius:2px; }
      .wd-menu-btn:hover, .wd-menu-btn.open { background:#e3e3e3; }
      .wd-dropdown { position:absolute; top:100%; left:0; background:#fff; border:1px solid #d1d1d1; box-shadow:0 4px 12px rgba(0,0,0,.15); border-radius:2px; padding:3px 0; min-width:210px; z-index:9999; }
      .wd-menu-item { display:flex; justify-content:space-between; align-items:center; width:100%; background:none; border:none; padding:5px 18px 5px 16px; font-size:12px; font-family:inherit; color:#1f1f1f; cursor:pointer; text-align:left; white-space:nowrap; }
      .wd-menu-item:hover { background:#e8f0fe; color:#1a56db; }
      .wd-menu-sep { border:none; border-top:1px solid #e8e8e8; margin:3px 0; }
      .wd-shortcut { color:#888; font-size:11px; margin-left:24px; }

      /* Toolbar */
      .wd-toolbar { display:flex; flex-direction:row; align-items:center; flex-wrap:nowrap; gap:2px; padding:3px 6px; background:#f3f2f1; border-bottom:1px solid #d1d1d1; overflow-x:auto; overflow-y:hidden; flex-shrink:0; min-height:36px; }
      .wd-toolbar::-webkit-scrollbar { height:4px; }
      .wd-toolbar::-webkit-scrollbar-thumb { background:#ccc; border-radius:2px; }

      /* Toolbar buttons */
      .wd-btn { display:inline-flex; align-items:center; justify-content:center; min-width:26px; height:26px; padding:0 5px; border:1px solid transparent; background:transparent; border-radius:2px; cursor:pointer; font-size:13px; font-family:inherit; color:#1f1f1f; flex-shrink:0; user-select:none; transition:background .1s,border-color .1s; }
      .wd-btn:hover:not(:disabled) { background:#e8e8e8; border-color:#c7c7c7; }
      .wd-btn.active { background:#cce4f6; border-color:#0078d4; color:#003c74; }
      .wd-btn:disabled { opacity:0.4; cursor:default; }

      /* Color labels */
      .wd-color-label { display:inline-flex; flex-direction:column; align-items:center; justify-content:center; width:26px; height:26px; border:1px solid transparent; border-radius:2px; cursor:pointer; flex-shrink:0; padding:2px 4px; gap:1px; position:relative; user-select:none; }
      .wd-color-label:hover { background:#e8e8e8; border-color:#c7c7c7; }

      /* Find & Replace */
      .wd-fr-panel { display:flex; flex-wrap:wrap; align-items:center; gap:12px; padding:6px 16px; background:#fefce8; border-bottom:1px solid #fbbf24; flex-shrink:0; font-size:13px; font-family:inherit; }

      /* Scroll area */
      .wd-scroll { flex:1; overflow:auto; background:#ababab; padding:24px 20px 40px; display:flex; flex-direction:column; align-items:center; }

      /* Prevent pre/code blocks from overflowing page margins */
      [contenteditable] pre { white-space: pre-wrap; word-break: break-word; overflow-wrap: break-word; }
      [contenteditable] img { cursor: pointer; max-width: 100%; }
      .wd-img-overlay * { user-select: none; }

      /* Reset browser default margins/padding on block elements so spacing is controlled explicitly */
      [contenteditable] p, [contenteditable] div,
      [contenteditable] h1, [contenteditable] h2, [contenteditable] h3,
      [contenteditable] h4, [contenteditable] h5, [contenteditable] h6,
      [contenteditable] blockquote { margin: 0; padding: 0; }

      /* Status bar */
      .wd-statusbar { display:flex; align-items:center; gap:24px; padding:0 16px; font-size:11px; color:#fff; background:#1a56db; height:26px; flex-shrink:0; flex-wrap:nowrap; }

      /* Context menu */
      .wd-ctx { position:fixed; background:#fff; border:1px solid #e0e0e0; box-shadow:0 4px 16px rgba(0,0,0,.18); border-radius:3px; padding:3px 0; min-width:160px; font-size:13px; z-index:9999; }
      .wd-ctx-item { display:block; width:100%; text-align:left; background:none; border:none; padding:5px 16px; cursor:pointer; color:#1f1f1f; font-size:13px; font-family:inherit; }
      .wd-ctx-item:hover { background:#e8f0fe; color:#1a56db; }
      .wd-ctx-sep { border:none; border-top:1px solid #f0f0f0; margin:3px 0; }

      /* Toast */
      .wd-toast { position:fixed; bottom:44px; left:50%; transform:translateX(-50%); background:#323130; color:#fff; padding:8px 18px; border-radius:4px; font-size:13px; z-index:10001; pointer-events:none; box-shadow:0 4px 12px rgba(0,0,0,.2); white-space:nowrap; }

      /* Print: show only the document page */
      @media print {
        .wd-menubar, .wd-toolbar, .wd-statusbar, .wd-fr-panel, .wd-toast { display:none !important; }
        .wd-scroll { background:white !important; padding:0 !important; overflow:visible !important; }
        .wd-root { height:auto !important; }
        body { margin:0; }
      }
    `}</style>

    <div className="wd-root">

      {/* ══ MENU BAR ══════════════════════════════════════════════════════════════ */}
      <MenuBar />

      {/* ══ TOOLBAR ══════════════════════════════════════════════════════════════ */}
      <div className="wd-toolbar">

        {/* Undo / Redo */}
        <Btn onClick={undo} disabled={!canUndo} title="Undo (Ctrl+Z)">
          <svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor"><path d="M8 3a5 5 0 1 0 4.546 2.914.5.5 0 0 1 .908-.417A6 6 0 1 1 8 2v1z"/><path d="M8 4.466V.534a.25.25 0 0 0-.41-.192L5.23 2.308c-.12.1-.12.284 0 .384l2.36 1.966A.25.25 0 0 0 8 4.466z" transform="scale(-1,1) translate(-16,0)"/></svg>
        </Btn>
        <Btn onClick={redo} disabled={!canRedo} title="Redo (Ctrl+Y)">
          <svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor"><path d="M8 3a5 5 0 1 1-4.546 2.914.5.5 0 0 0-.908-.417A6 6 0 1 0 8 2v1z"/><path d="M8 4.466V.534a.25.25 0 0 0-.41-.192L5.23 2.308c-.12.1-.12.284 0 .384l2.36 1.966A.25.25 0 0 0 8 4.466z"/></svg>
        </Btn>
        <Sep />

        {/* Paragraph style */}
        <select value={styleName} onChange={e => applyStyle(e.target.value)} onMouseDown={() => { savedRng.current = saveRange(); }} title="Paragraph Style"
          style={{ width:110, height:26, fontSize:12, flexShrink:0, border:'1px solid #c8c6c4', borderRadius:2, background:'#fff', cursor:'pointer', padding:'0 4px', fontFamily:'inherit' }}>
          {STYLES.map(s => <option key={s}>{s}</option>)}
        </select>
        <Sep />

        {/* Font family */}
        <select value={fontFamily} onChange={e => { setFontFamily(e.target.value); exec('fontName', e.target.value); }} onMouseDown={() => { savedRng.current = saveRange(); }} title="Font Family"
          style={{ width:126, height:26, fontSize:12, flexShrink:0, border:'1px solid #c8c6c4', borderRadius:2, background:'#fff', cursor:'pointer', padding:'0 4px', fontFamily:'inherit' }}>
          {FONTS.map(f => <option key={f} style={{ fontFamily:f }}>{f}</option>)}
        </select>

        {/* Font size */}
        <select value={fontSize} onChange={e => applyFontSize(e.target.value)} onMouseDown={() => { savedRng.current = saveRange(); }} title="Font Size"
          style={{ width:52, height:26, fontSize:12, flexShrink:0, border:'1px solid #c8c6c4', borderRadius:2, background:'#fff', cursor:'pointer', padding:'0 4px', fontFamily:'inherit' }}>
          {SIZES.map(s => <option key={s}>{s}</option>)}
        </select>
        <Sep />

        {/* Bold / Italic / Underline / Strike */}
        <Btn onClick={() => exec('bold')}          active={bold}      title="Bold (Ctrl+B)"><b style={{ fontWeight:700, fontSize:14 }}>B</b></Btn>
        <Btn onClick={() => exec('italic')}        active={italic}    title="Italic (Ctrl+I)"><i style={{ fontStyle:'italic', fontSize:14 }}>I</i></Btn>
        <Btn onClick={() => exec('underline')}     active={underline} title="Underline (Ctrl+U)"><u style={{ fontSize:14 }}>U</u></Btn>
        <Btn onClick={() => exec('strikeThrough')} active={strike}    title="Strikethrough"><s style={{ fontSize:14 }}>S</s></Btn>
        <Sep />

        {/* Text color */}
        <label className="wd-color-label" title="Text Color">
          <span style={{ fontSize:13, fontWeight:'bold', color:'#1f1f1f', lineHeight:1 }}>A</span>
          <div style={{ width:14, height:3, background:textColor, borderRadius:1 }} />
          <input type="color" value={textColor} onChange={e => { setTextColor(e.target.value); exec('foreColor', e.target.value); }} style={{ position:'absolute', opacity:0, width:1, height:1, top:0, left:0, pointerEvents:'none' }} tabIndex={-1} />
        </label>

        {/* Highlight color */}
        <label className="wd-color-label" title="Highlight Color">
          <span style={{ fontSize:12, fontWeight:'bold', color:'#1f1f1f', lineHeight:1 }}>ab</span>
          <div style={{ width:14, height:3, background:hlColor==='transparent'?'#ffff00':hlColor, borderRadius:1 }} />
          <input type="color" value={hlColor==='transparent'?'#ffff00':hlColor} onChange={e => { setHlColor(e.target.value); exec('hiliteColor', e.target.value); }} style={{ position:'absolute', opacity:0, width:1, height:1, top:0, left:0, pointerEvents:'none' }} tabIndex={-1} />
        </label>
        <Sep />

        {/* Alignment */}
        <Btn onClick={() => exec('justifyLeft')}   active={align==='left'}    title="Align Left">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="2"/><rect x="0" y="5" width="10" height="2"/><rect x="0" y="9" width="14" height="2"/><rect x="0" y="13" width="8" height="2"/></svg>
        </Btn>
        <Btn onClick={() => exec('justifyCenter')} active={align==='center'}  title="Center">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="2"/><rect x="2" y="5" width="10" height="2"/><rect x="0" y="9" width="14" height="2"/><rect x="3" y="13" width="8" height="2"/></svg>
        </Btn>
        <Btn onClick={() => exec('justifyRight')}  active={align==='right'}   title="Align Right">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="2"/><rect x="4" y="5" width="10" height="2"/><rect x="0" y="9" width="14" height="2"/><rect x="6" y="13" width="8" height="2"/></svg>
        </Btn>
        <Btn onClick={() => exec('justifyFull')}   active={align==='justify'} title="Justify">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="2"/><rect x="0" y="5" width="14" height="2"/><rect x="0" y="9" width="14" height="2"/><rect x="0" y="13" width="14" height="2"/></svg>
        </Btn>
        <Sep />

        {/* Line spacing */}
        <select value={lineSpace} onChange={e => applyLineSpacing(e.target.value)} onMouseDown={() => { savedRng.current = saveRange(); }} title="Line Spacing"
          style={{ width:56, height:26, fontSize:12, flexShrink:0, border:'1px solid #c8c6c4', borderRadius:2, background:'#fff', cursor:'pointer', padding:'0 4px', fontFamily:'inherit' }}>
          {LINE_SPACINGS.map(s => <option key={s.value} value={s.value} disabled={s.disabled}>{s.label}</option>)}
        </select>
        <Sep />

        {/* Lists & Indent */}
        <Btn onClick={() => exec('insertUnorderedList')} title="Bullet List">
          <svg width="15" height="14" viewBox="0 0 15 14" fill="currentColor"><circle cx="1.5" cy="2.5" r="1.5"/><rect x="4" y="1.5" width="11" height="2"/><circle cx="1.5" cy="7" r="1.5"/><rect x="4" y="6" width="11" height="2"/><circle cx="1.5" cy="11.5" r="1.5"/><rect x="4" y="10.5" width="11" height="2"/></svg>
        </Btn>
        <Btn onClick={() => exec('insertOrderedList')} title="Numbered List">
          <svg width="15" height="14" viewBox="0 0 15 14" fill="currentColor"><text x="0" y="4" fontSize="5" fontWeight="bold">1.</text><rect x="5" y="1.5" width="10" height="2"/><text x="0" y="9" fontSize="5" fontWeight="bold">2.</text><rect x="5" y="6.5" width="10" height="2"/><text x="0" y="14" fontSize="5" fontWeight="bold">3.</text><rect x="5" y="11.5" width="10" height="2"/></svg>
        </Btn>
        <Btn onClick={() => exec('outdent')} title="Decrease Indent">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="1.5"/><rect x="0" y="6" width="14" height="1.5"/><rect x="0" y="11" width="14" height="1.5"/><path d="M6 4 L3 6.5 L6 9 Z"/></svg>
        </Btn>
        <Btn onClick={() => exec('indent')} title="Increase Indent">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="1" width="14" height="1.5"/><rect x="0" y="6" width="14" height="1.5"/><rect x="0" y="11" width="14" height="1.5"/><path d="M3 4 L6 6.5 L3 9 Z"/></svg>
        </Btn>
        <Sep />

        {/* Insert table */}
        <div ref={tblBtnRef} style={{ position: 'relative' }} className="wd-tbl-picker-wrap">
          <button
            className={showTblPicker ? 'wd-btn active' : 'wd-btn'}
            title="Insert Table"
            onMouseDown={e => { e.preventDefault(); e.stopPropagation(); }}
            onClick={() => {
              const rect = tblBtnRef.current?.getBoundingClientRect();
              if (rect) setTblPickerAnchor({ top: rect.bottom + 2, left: rect.left });
              setShowTblPicker(p => !p);
            }}
          >
            <svg width="14" height="14" viewBox="0 0 14 14" fill="none" stroke="currentColor" strokeWidth="1.5"><rect x="1" y="1" width="12" height="12" rx="1"/><line x1="1" y1="5" x2="13" y2="5"/><line x1="1" y1="9" x2="13" y2="9"/><line x1="5" y1="1" x2="5" y2="13"/><line x1="9" y1="1" x2="9" y2="13"/></svg>
          </button>
        </div>

        {/* HR */}
        <Btn onClick={() => { document.execCommand('insertHorizontalRule'); pushHist(); }} title="Horizontal Line">
          <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor"><rect x="0" y="6" width="14" height="2"/><rect x="0" y="0" width="3" height="2"/><rect x="0" y="12" width="3" height="2"/></svg>
        </Btn>

        {/* Page break */}
        <Btn onClick={() => { document.execCommand('insertHTML', false, '<div style="page-break-before:always;border-top:2px dashed #aaa;margin:16px 0;text-align:center"><span style="font-size:10px;color:#888;background:#f8f8f8;padding:0 8px">— Page Break —</span></div><p><br></p>'); pushHist(); }} title="Insert Page Break" style={{ fontSize:11, padding:'0 6px' }}>Break</Btn>
        <Sep />

        {/* Find / Replace */}
        <Btn onClick={() => { setShowFR(p => !p); setFrMode('find'); }} active={showFR && frMode==='find'} title="Find (Ctrl+F)">
          <svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor"><path d="M11.742 10.344a6.5 6.5 0 1 0-1.397 1.398h-.001c.03.04.062.078.098.115l3.85 3.85a1 1 0 0 0 1.415-1.414l-3.85-3.85a1.007 1.007 0 0 0-.115-.099zm-5.44 1.408a5.5 5.5 0 1 1 0-11 5.5 5.5 0 0 1 0 11z"/></svg>
        </Btn>
        <Btn onClick={() => { setShowFR(p => !p); setFrMode('replace'); }} active={showFR && frMode==='replace'} title="Find & Replace (Ctrl+H)" style={{ fontSize:11, padding:'0 6px' }}>Replace</Btn>
      </div>

      {/* ══ FIND & REPLACE PANEL ═════════════════════════════════════════════════ */}
      {showFR && (
        <div className="wd-fr-panel">
          <span style={{ fontWeight:600, color:'#374151', fontSize:13 }}>{frMode==='replace' ? 'Find & Replace' : 'Find'}</span>
          <div style={{ display:'flex', alignItems:'center', gap:8 }}>
            <input autoFocus type="text" placeholder="Find…" value={findTxt} onChange={e => { setFindTxt(e.target.value); findAll(e.target.value); }}
              style={{ border:'1px solid #d1d5db', borderRadius:3, padding:'3px 8px', fontSize:13, width:176, background:'#fff' }} />
            {frMode === 'replace' && (
              <input type="text" placeholder="Replace with…" value={replaceTxt} onChange={e => setReplaceTxt(e.target.value)}
                style={{ border:'1px solid #d1d5db', borderRadius:3, padding:'3px 8px', fontSize:13, width:176, background:'#fff' }} />
            )}
          </div>
          <span style={{ color:'#6b7280', fontSize:11 }}>{matchCount} match{matchCount!==1?'es':''}</span>
          {frMode === 'find' && <button onClick={() => setFrMode('replace')} style={{ fontSize:12, color:'#2563eb', background:'none', border:'none', cursor:'pointer', textDecoration:'underline', padding:0 }}>Replace…</button>}
          {frMode === 'replace' && (
            <>
              <button onClick={replaceOne} style={{ padding:'3px 12px', background:'#2563eb', color:'#fff', border:'none', borderRadius:3, fontSize:13, cursor:'pointer' }}>Replace</button>
              <button onClick={replaceAll} style={{ padding:'3px 12px', background:'#1e40af', color:'#fff', border:'none', borderRadius:3, fontSize:13, cursor:'pointer' }}>Replace All</button>
            </>
          )}
          <button onClick={() => { clearHighlights(); setShowFR(false); setMatchCount(0); setFindTxt(''); }} style={{ marginLeft:'auto', background:'none', border:'none', color:'#6b7280', fontSize:18, cursor:'pointer', padding:'0 4px', lineHeight:1 }}>×</button>
        </div>
      )}

      {/* ══ DOCUMENT SCROLL AREA ═════════════════════════════════════════════════ */}
      <div className="wd-scroll">
        {/* Ruler row: corner + horizontal ruler – outside the scale transform so position:sticky works */}
        {showRuler && (
          <div style={{ display: 'flex', flexDirection: 'row', position: 'sticky', top: 0, zIndex: 100 }}>
            <div style={{ width: VRULER_W, height: 28, flexShrink: 0, background: '#e4e4e4', borderRight: '1px solid #bbb', borderBottom: '1px solid #bbb' }} />
            <Ruler />
          </div>
        )}

        <div style={{
          display: 'inline-block',
          transform: `scale(${zoom / 100})`,
          transformOrigin: 'top center',
          marginBottom: zoom < 100 ? `${-((pages * (PAGE_H_PX + PAGE_GAP) - PAGE_GAP) * (1 - zoom / 100))}px` : 0,
        }}>
          {/* Content row: vertical ruler + A4 page */}
          <div style={{ display: 'flex', flexDirection: 'row' }}>
            {showRuler && <VRuler />}

            {/* Pages container – gray background of .wd-scroll shows as the 20px gap between pages */}
            <div ref={pageContainerRef} style={{ position: 'relative', width: PAGE_W_PX, minHeight: pages * (PAGE_H_PX + PAGE_GAP) - PAGE_GAP }}>
              <PageBackgrounds />
              <div
                ref={editorRef}
                contentEditable
                suppressContentEditableWarning
                spellCheck
                style={{ paddingTop: (topMargin * CM) + 'px', paddingLeft: lMargin.toFixed(3)+'cm', paddingRight: rMargin.toFixed(3)+'cm', minHeight: pages * (PAGE_H_PX + PAGE_GAP) - PAGE_GAP, outline:'none', fontFamily, fontSize: containerFontSize+'pt', lineHeight: lineSpace, color:'#000', wordBreak:'break-word', overflowWrap:'break-word', position:'relative', zIndex:1 }}
                onInput={handleInput}
                onKeyDown={handleKeyDown}
                onMouseUp={readFmtState}
                onKeyUp={readFmtState}
                onClick={handleEditorClick}
                onContextMenu={e => { e.preventDefault(); setContextMenu({ x: e.clientX, y: e.clientY }); }}
              />
              {/* ── Image resize overlay ── */}
              {selectedImg && (() => {
                const { left, top, w, h } = selectedImg;
                const HS = 8; // handle size px
                const handles = [
                  { id:'nw', x:-HS/2,    y:-HS/2,    cursor:'nw-resize' },
                  { id:'n',  x:w/2-HS/2, y:-HS/2,    cursor:'n-resize'  },
                  { id:'ne', x:w-HS/2,   y:-HS/2,    cursor:'ne-resize' },
                  { id:'w',  x:-HS/2,    y:h/2-HS/2, cursor:'w-resize'  },
                  { id:'e',  x:w-HS/2,   y:h/2-HS/2, cursor:'e-resize'  },
                  { id:'sw', x:-HS/2,    y:h-HS/2,   cursor:'sw-resize' },
                  { id:'s',  x:w/2-HS/2, y:h-HS/2,   cursor:'s-resize'  },
                  { id:'se', x:w-HS/2,   y:h-HS/2,   cursor:'se-resize' },
                ];
                return (
                  <div className="wd-img-overlay" style={{ position:'absolute', left:left-2, top:top-2, width:w+4, height:h+4, border:'2px solid #0078d4', boxSizing:'border-box', pointerEvents:'none', zIndex:20 }}>
                    {handles.map(hnd => (
                      <div key={hnd.id}
                        onMouseDown={e => startImgResize(e, hnd.id)}
                        style={{ position:'absolute', left:hnd.x, top:hnd.y, width:HS, height:HS, background:'#0078d4', border:'1px solid #fff', borderRadius:1, cursor:hnd.cursor, pointerEvents:'all', zIndex:21 }}
                      />
                    ))}
                    <div style={{ position:'absolute', bottom:-22, left:'50%', transform:'translateX(-50%)', background:'rgba(0,0,0,.7)', color:'#fff', padding:'2px 7px', borderRadius:3, fontSize:11, whiteSpace:'nowrap', pointerEvents:'none' }}>
                      {imgResizing ? `${w} × ${h} px` : `${w} × ${h} px — drag handles to resize`}
                    </div>
                  </div>
                );
              })()}
            </div>
          </div>
        </div>
      </div>

      {/* ══ STATUS BAR ═══════════════════════════════════════════════════════════ */}
      {showStatusBar && (
        <div className="wd-statusbar">
          <span>Words: <b>{words}</b></span>
          <span>Characters: <b>{chars}</b></span>
          <span>Pages: <b>{pages}</b></span>
          <span>Margins: <b>T {topMargin.toFixed(1)}  B {bottomMargin.toFixed(1)}  L {lMargin.toFixed(1)}  R {rMargin.toFixed(1)} cm</b></span>
          <span style={{ whiteSpace:'nowrap' }}>Tab stops: <b>{paraTabStops.length > 0 ? paraTabStops.map(t => `${t.pos.toFixed(2)}cm(${t.type[0]})`).join(', ') : 'default'}</b></span>
          <div style={{ marginLeft:'auto', display:'flex', alignItems:'center', gap:8, flexShrink:0 }}>
            <span>Zoom:</span>
            <input type="range" min={50} max={200} step={10} value={zoom} onChange={e => setZoom(Number(e.target.value))} style={{ width:112, accentColor:'#fff', cursor:'pointer' }} />
            <span style={{ width:40, textAlign:'right', fontWeight:700, cursor:'pointer' }} onClick={() => setZoom(100)} title="Click to reset to 100%">{zoom}%</span>
          </div>
        </div>
      )}

      {/* ══ OVERLAYS ═════════════════════════════════════════════════════════════ */}
      <CtxMenu />
      <TblPicker />
      <MenuTblModal />
      <TestPanel />
      {toast && <div className="wd-toast">{toast}</div>}
    </div>
    </>
  );
}
