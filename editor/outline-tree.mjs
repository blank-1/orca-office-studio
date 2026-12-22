/**
 * Pure outline tree helpers for the Word editor sidebar.
 * Keeps hierarchy, filtering and collapse logic independent from DOM code.
 */

export function buildOutlineTree(items) {
  const roots = [];
  const stack = [];
  for (const item of items || []) {
    const node = {
      blockIndex: item.blockIndex,
      level: item.level,
      text: item.text,
      depth: 0,
      children: [],
      descendantCount: 0,
    };
    while (stack.length && stack[stack.length - 1].level >= node.level) stack.pop();
    const parent = stack[stack.length - 1];
    if (parent) {
      node.depth = parent.depth + 1;
      parent.children.push(node);
    } else {
      roots.push(node);
    }
    stack.push(node);
  }
  const count = (node) => {
    let total = 0;
    for (const child of node.children) total += 1 + count(child);
    node.descendantCount = total;
    return total;
  };
  for (const root of roots) count(root);
  return roots;
}

/** Return a pruned tree containing matches and their ancestor headings. */
export function filterOutlineTree(roots, query) {
  const q = String(query || "").trim().toLowerCase();
  if (!q) return { roots, matchCount: totalOutlineItems(roots) };
  let matchCount = 0;
  const filterNode = (node) => {
    const children = node.children.map(filterNode).filter(Boolean);
    const selfMatch = node.text.toLowerCase().includes(q);
    if (selfMatch) matchCount += 1;
    if (!selfMatch && children.length === 0) return null;
    return { ...node, children, matched: selfMatch };
  };
  const filtered = roots.map(filterNode).filter(Boolean);
  return { roots: filtered, matchCount };
}

/** Flatten the tree into visible rows for the current collapse state. */
export function flattenOutlineTree(roots, { collapsed = new Set(), forceExpand = false } = {}) {
  const rows = [];
  const visit = (node) => {
    const hasChildren = node.children.length > 0;
    const expanded = hasChildren && (forceExpand || !collapsed.has(node.blockIndex));
    rows.push({
      blockIndex: node.blockIndex,
      level: node.level,
      text: node.text,
      depth: node.depth,
      matched: Boolean(node.matched),
      descendantCount: node.descendantCount,
      hasChildren,
      expanded,
    });
    if (expanded) {
      for (const child of node.children) visit(child);
    }
  };
  for (const root of roots) visit(root);
  return rows;
}

export function totalOutlineItems(roots) {
  let total = 0;
  for (const root of roots) {
    total += 1 + countDescendants(root);
  }
  return total;
}

function countDescendants(node) {
  let total = 0;
  for (const child of node.children) total += 1 + countDescendants(child);
  return total;
}

export function collectCollapsibleBlocks(roots) {
  const keys = new Set();
  const visit = (node) => {
    if (node.children.length > 0) keys.add(node.blockIndex);
    for (const child of node.children) visit(child);
  };
  for (const root of roots) visit(root);
  return keys;
}
