/**
 * Shared WPS/Office-style inline SVG icons for Office Studio toolbars.
 * 16x16 viewBox, stroke-based so they inherit `currentColor` and theme.
 */

const svg = (body) =>
  `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${body}</svg>`;

export const ICONS = {
  undo: svg('<path d="M5.5 4 2.5 7l3 3M2.5 7h6.2a3.8 3.8 0 0 1 0 7.6H6.5"/>'),
  redo: svg('<path d="M10.5 4 13.5 7l-3 3M13.5 7H7.3a3.8 3.8 0 0 0 0 7.6h2.2"/>'),
  copy: svg('<rect x="6" y="5" width="7.5" height="8.5" rx="1"/><path d="M3.5 11V3.5a1 1 0 0 1 1-1H10"/>'),
  cut: svg('<path d="M6 5.5 12.5 12M10.5 5.5 4 12"/><circle cx="3.5" cy="12.5" r="1.4"/><circle cx="12.5" cy="12.5" r="1.4"/>'),
  paste: svg('<rect x="4" y="3.5" width="8" height="10" rx="1"/><path d="M6 3.5V2.8h4v.7M5.5 7h5M5.5 9.5h4"/>'),

  alignLeft: svg('<path d="M2.5 4h11M2.5 8h7M2.5 12h11"/>'),
  alignCenter: svg('<path d="M2.5 4h11M4.5 8h7M2.5 12h11"/>'),
  alignRight: svg('<path d="M2.5 4h11M6.5 8h7M2.5 12h11"/>'),
  alignJustify: svg('<path d="M2.5 4h11M2.5 8h11M2.5 12h11"/>'),

  valignTop: svg('<path d="M2.5 3h11M8 13V5.5M5 8l3-3 3 3"/>'),
  valignMiddle: svg(
    '<path d="M2.5 8h11M8 3v3M8 13v-3M5.5 5.5 8 3l2.5 2.5M5.5 10.5 8 13l2.5-2.5"/>',
  ),
  valignBottom: svg('<path d="M2.5 13h11M8 3v7.5M5 8l3 3 3-3"/>'),

  fill: svg(
    '<path d="M2.6 8.4 7.4 3.6l4.9 4.9-4.6 4.6a1 1 0 0 1-1.4 0L2.6 9.8a1 1 0 0 1 0-1.4ZM5 3.6 6.3 5M12.6 10.2c.7.9 1.1 1.6 1.1 2.2a1.2 1.2 0 0 1-2.4 0c0-.6.5-1.3 1.3-2.2Z"/>',
  ),
  line: svg('<path d="M2.5 12.5 11.8 3.2l1.5 1.5-9.3 9.3H2.5v-1.5ZM10.6 4.4l1 1"/>'),
  noLine: svg('<path d="M3 3l10 10M2.5 12.5 11.8 3.2l1.5 1.5-9.3 9.3H2.5v-1.5Z"/>'),
  noFill: svg('<path d="M3 3l10 10M6.2 4.8 7.4 3.6l4.9 4.9-1.2 1.2M2.6 8.4l2 2"/>'),

  colWidth: svg(
    '<path d="M3 3v10M13 3v10M5 8h6M6.8 6.2 5 8l1.8 1.8M9.2 6.2 11 8 9.2 9.8"/>',
  ),
  rowHeight: svg(
    '<path d="M3 3h10M3 13h10M8 5v6M6.2 6.8 8 5l1.8 1.8M6.2 9.2 8 11l1.8-1.8"/>',
  ),
  insertRow: svg('<path d="M2.5 3.5h11M2.5 6.5h11M2.5 9.5h11M12.5 12v3M11 13.5h3"/>'),
  deleteRow: svg('<path d="M2.5 3.5h11M2.5 6.5h11M2.5 9.5h11M11 13.5h3"/>'),
  insertCol: svg('<path d="M3.5 2.5v11M6.5 2.5v11M9.5 2.5v11M12 13.5h3M13.5 12v3"/>'),
  deleteCol: svg('<path d="M3.5 2.5v11M6.5 2.5v11M9.5 2.5v11M11 13.5h3"/>'),

  clear: svg(
    '<path d="M6.2 12.5h7M3.2 9.8l5-5a1.2 1.2 0 0 1 1.7 0l1.8 1.8a1.2 1.2 0 0 1 0 1.7l-4.2 4.2H4.8l-1.6-1.6a1 1 0 0 1 0-1.1ZM6 7l3 3"/>',
  ),

  bulletList: svg(
    '<circle cx="3" cy="4" r="0.9" fill="currentColor" stroke="none"/><circle cx="3" cy="8" r="0.9" fill="currentColor" stroke="none"/><circle cx="3" cy="12" r="0.9" fill="currentColor" stroke="none"/><path d="M6 4h7.5M6 8h7.5M6 12h7.5"/>',
  ),
  indentInc: svg('<path d="M2.5 3.5h11M6.5 6.5h7M6.5 9.5h7M2.5 12.5h11M2.5 8h3M4.5 6.5 6 8l-1.5 1.5"/>'),
  indentDec: svg('<path d="M2.5 3.5h11M6.5 6.5h7M6.5 9.5h7M2.5 12.5h11M5.5 8h-3M4 6.5 2.5 8 4 9.5"/>'),
  sum: svg('<path d="M12.5 3.5H3.5l4.5 4.5-4.5 4.5h9"/>'),
  outline: svg('<path d="M3 4h1.5M6.5 4h6.5M3 8h1.5M6.5 8h6.5M3 12h1.5M6.5 12h6.5"/>'),

  distH: svg(
    '<rect x="2.5" y="4" width="3" height="8" rx="0.6"/><rect x="10.5" y="4" width="3" height="8" rx="0.6"/><path d="M6.2 8h3.6"/>',
  ),
  distV: svg(
    '<rect x="4" y="2.5" width="8" height="3" rx="0.6"/><rect x="4" y="10.5" width="8" height="3" rx="0.6"/><path d="M8 6.2v3.6"/>',
  ),

  centerH: svg('<path d="M8 2v12"/><rect x="4" y="4.5" width="8" height="7" rx="1"/>'),
  centerV: svg('<path d="M2 8h12"/><rect x="4.5" y="4" width="7" height="8" rx="1"/>'),

  zForward: svg(
    '<rect x="2.5" y="7" width="6.5" height="6.5" rx="1"/><path d="M9.5 5.5V2.5M7.5 4.5l2-2 2 2"/>',
  ),
  zBackward: svg(
    '<rect x="7" y="2.5" width="6.5" height="6.5" rx="1"/><path d="M5.5 10.5v3M3.5 11.5l2 2 2-2"/>',
  ),
  zFront: svg(
    '<rect x="4.5" y="4.5" width="7" height="7" rx="1"/><path d="M8 1.5v2M6.5 3l1.5-1.5L9.5 3"/>',
  ),
  zBack: svg(
    '<rect x="4.5" y="4.5" width="7" height="7" rx="1"/><path d="M8 14.5v-2M6.5 13l1.5 1.5L9.5 13"/>',
  ),

  duplicate: svg(
    '<rect x="5.5" y="5.5" width="8" height="8" rx="1"/><path d="M3.5 10.5V4A1.5 1.5 0 0 1 5 2.5h6.5"/>',
  ),
  trash: svg(
    '<path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.7 8h5.6l.7-8M6.8 6.8v3.5M9.2 6.8v3.5"/>',
  ),
  hide: svg(
    '<path d="M2.5 8s2.2-4 5.5-4 5.5 4 5.5 4-2.2 4-5.5 4S2.5 8 2.5 8ZM2.5 2.5l11 11"/><circle cx="8" cy="8" r="1.8"/>',
  ),

  find: svg('<circle cx="7" cy="7" r="4"/><path d="m10.2 10.2 3.3 3.3"/>'),
  save: svg(
    '<path d="M3 2.5h8.2L13.5 4.8V13a.5.5 0 0 1-.5.5H3a.5.5 0 0 1-.5-.5V3a.5.5 0 0 1 .5-.5ZM5.2 2.8v3.4h5.2V2.8M5 13.5V9.2h6v4.3"/>',
  ),
  fit: svg(
    '<path d="M2.5 6V3.5a1 1 0 0 1 1-1H6M10 2.5h2.5a1 1 0 0 1 1 1V6M13.5 10v2.5a1 1 0 0 1-1 1H10M6 13.5H3.5a1 1 0 0 1-1-1V10"/>',
  ),
  reset: svg('<path d="M3.5 8a4.5 4.5 0 1 0 1.3-3.2M3 3v2.6h2.6"/>'),
  plus: svg('<path d="M8 3v10M3 8h10"/>'),
  minus: svg('<path d="M3 8h10"/>'),

  // Markdown toolbar
  mdQuote: svg(
    '<path d="M3 5.2h3.6v3.3c0 2-1 3.3-3.2 4.1M9.4 5.2h3.6v3.3c0 2-1 3.3-3.2 4.1"/>',
  ),
  mdCode: svg('<path d="M5.5 4 2.5 8l3 4M10.5 4l3 4-3 4M9 3 7 13"/>'),
  mdLink: svg(
    '<path d="M6.8 9.2a2.6 2.6 0 0 0 3.7 0l1.8-1.8a2.6 2.6 0 0 0-3.7-3.7L7.5 4.8M9.2 6.8a2.6 2.6 0 0 0-3.7 0L3.7 8.6a2.6 2.6 0 0 0 3.7 3.7l1.1-1.1"/>',
  ),
  mdTask: svg('<rect x="2.5" y="3" width="11" height="10" rx="1.5"/><path d="m5 8 2 2 4-4"/>'),
  mdSplit: svg('<rect x="2.5" y="3" width="11" height="10" rx="1.5"/><path d="M8 3v10"/>'),
  mdPreview: svg(
    '<path d="M2 8s2.3-4.2 6-4.2S14 8 14 8s-2.3 4.2-6 4.2S2 8 2 8Z"/><circle cx="8" cy="8" r="1.8"/>',
  ),
  mdEdit: svg('<path d="M3 13h2.2l7.1-7.1-2.2-2.2L3 10.8V13ZM9.5 4.3l2.2 2.2M10.6 3.2a1.5 1.5 0 0 1 2.2 2.2l-.6.6-2.2-2.2.6-.6Z"/>'),
  mdImage: svg('<rect x="2.5" y="3" width="11" height="10" rx="1.5"/><circle cx="6" cy="6.4" r="1.2"/><path d="m3.5 11.5 3.2-3.2 2.1 2.1 1.6-1.6 2.1 2.1"/>'),
  mdHr: svg('<path d="M2.5 8h11M5 4.5h6M5 11.5h6"/>'),
  numberList: svg('<path d="M7 4h6.5M7 8h6.5M7 12h6.5M3 3.5l1-.7V6M2.6 6h2.2M3 9.3c1 0 1.6.4 1.6 1s-.6.9-1.3.9c.8 0 1.5.4 1.5 1.1s-.7 1.2-1.8 1.1"/>'),

  // XMind / shared
  chevronLeft: svg('<path d="M10 3 5 8l5 5"/>'),
  chevronRight: svg('<path d="m6 3 5 5-5 5"/>'),
  fitPage: svg('<rect x="3" y="2.5" width="10" height="11" rx="1"/><path d="M5.5 5h1.5M9 5h1.5M5.5 11h1.5M9 11h1.5M5.5 5v1.5M10.5 5v1.5M5.5 11v-1.5M10.5 11v-1.5"/>'),
  rotateLeft: svg('<path d="M3 8a5 5 0 1 0 1.5-3.6M3 1.8v3h3"/>'),
  rotateRight: svg('<path d="M13 8a5 5 0 1 1-1.5-3.6M13 1.8v3h-3"/>'),
  expandAll: svg('<path d="M8 2v4M6 4l2-2 2 2M8 14v-4M6 12l2 2 2-2M2.5 8h11"/>'),
  collapseAll: svg('<path d="M8 6V2M6 3.5 8 6l2-2.5M8 10v4M6 12.5 8 10l2 2.5M2.5 8h11"/>'),
  mdTable: svg('<rect x="2.5" y="3" width="11" height="10" rx="1.5"/><path d="M2.5 6.5h11M2.5 9.5h11M6 3v10M10 3v10"/>'),
  download: svg('<path d="M8 2.5v8M5 7.5l3 3 3-3M3 13.5h10"/>'),
  note: svg('<path d="M4 2.5h6l2.5 2.5v8.5H4z"/><path d="M9.5 2.5V5.5H12.5M6 8h4M6 10.5h4"/>'),
  arrowUp: svg('<path d="M8 13V3M4.5 6.5 8 3l3.5 3.5"/>'),
  arrowDown: svg('<path d="M8 3v10M4.5 9.5 8 13l3.5-3.5"/>'),

  // Spreadsheet data tools
  sortAsc: svg('<path d="M2.5 4h5M2.5 8h3.5M2.5 12h2M11.5 12V4M8.8 6.7 11.5 4l2.7 2.7"/>'),
  sortDesc: svg('<path d="M2.5 4h2M2.5 8h3.5M2.5 12h5M11.5 4v8M8.8 9.3l2.7 2.7 2.7-2.7"/>'),
  filter: svg('<path d="M2.5 3.5h11l-4.1 4.9v3.8l-2.8 1.2V8.4L2.5 3.5Z"/>'),
  freezePanes: svg('<rect x="2.5" y="3" width="11" height="10" rx="1"/><path d="M2.5 6.5h11M6.5 3v10"/><path d="M4.5 5h.1M8.5 5h3.5"/>'),
  unfreezePanes: svg('<rect x="2.5" y="3" width="11" height="10" rx="1"/><path d="M2.5 6.5h11M6.5 3v10M2.5 13l11-11"/>'),

  // Word table and page tools
  mergeCells: svg('<rect x="2.5" y="3.5" width="4.5" height="9" rx="0.8"/><rect x="9" y="3.5" width="4.5" height="9" rx="0.8"/><path d="M5 8h6M8.5 6.5 10 8l-1.5 1.5"/>'),
  unmergeCells: svg('<rect x="2.5" y="3.5" width="4" height="9" rx="0.8"/><rect x="9.5" y="3.5" width="4" height="9" rx="0.8"/><path d="M7 8h2M6.5 6.5 4.8 8l1.7 1.5M9.5 6.5 11.2 8l-1.7 1.5"/>'),
  tableBorders: svg('<rect x="2.5" y="3" width="11" height="10" rx="0.8"/><path d="M2.5 6.3h11M2.5 9.7h11M6.2 3v10M9.8 3v10" stroke-dasharray="1.5 1.5"/>'),
  pageBreak: svg('<path d="M3 2.5h6l4 4v3M3 13.5h10M2.5 9h11M8 7.2v4M6.2 9.4 8 11.2l1.8-1.8"/>'),
  comment: svg('<path d="M3 3.5h10a1 1 0 0 1 1 1v5.8a1 1 0 0 1-1 1H7.5L4.5 14v-2.7H3a1 1 0 0 1-1-1V4.5a1 1 0 0 1 1-1Z"/><path d="M5 6h6M5 8.5h4"/>'),
  addComment: svg('<path d="M2.8 3.5h8.7a1 1 0 0 1 1 1v5.2a1 1 0 0 1-1 1H7L4.3 13.2v-2.5H2.8a1 1 0 0 1-1-1V4.5a1 1 0 0 1 1-1Z"/><path d="M12.5 10.5v4M10.5 12.5h4"/>'),
  mergeRight: svg('<rect x="2.5" y="3.5" width="4.5" height="9" rx="0.8"/><rect x="9" y="3.5" width="4.5" height="9" rx="0.8"/><path d="M5 8h6M8.5 6.5 10 8l-1.5 1.5"/>'),
  mergeDown: svg('<rect x="3.5" y="2.5" width="9" height="4.5" rx="0.8"/><rect x="3.5" y="9" width="9" height="4.5" rx="0.8"/><path d="M8 5v6M6.5 8.5 8 10l1.5-1.5"/>'),
  splitCell: svg('<rect x="2.5" y="3" width="11" height="10" rx="1"/><path d="M8 3v10M2.5 8h11M5.3 8 6.8 6.5M10.7 8l-1.5 1.5"/>'),
  pageSetup: svg('<path d="M4 2.5h8a.8.8 0 0 1 .8.8v9.4a.8.8 0 0 1-.8.8H4a.8.8 0 0 1-.8-.8V3.3A.8.8 0 0 1 4 2.5ZM5.5 5.5h5M5.5 8h5M5.5 10.5h3"/><path d="M11.5 2v2.5H14" transform="scale(0.82) translate(2 1)"/>'),
};
