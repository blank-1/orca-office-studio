/**
 * Literal, case-insensitive replacement helpers shared by Office editors.
 * Replacement text is inserted verbatim (no `$&` / `$1` expansion).
 */

export function replaceLiteral(input, query, replacement = "", { all = true } = {}) {
  const source = String(input ?? "");
  const needle = String(query ?? "");
  if (!needle) return { text: source, count: 0 };
  const marker = String(replacement ?? "");

  if (!all) {
    const index = source.toLowerCase().indexOf(needle.toLowerCase());
    if (index < 0) return { text: source, count: 0 };
    return {
      text: source.slice(0, index) + marker + source.slice(index + needle.length),
      count: 1,
    };
  }

  const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const matcher = new RegExp(escaped, "gi");
  let count = 0;
  const text = source.replace(matcher, () => {
    count++;
    return marker;
  });
  return { text, count };
}
