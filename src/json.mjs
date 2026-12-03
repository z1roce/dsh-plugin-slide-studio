// Kept self-contained so the exporter can also install it in the measurement page.
export function parseLooseJson(text) {
  try {
    return JSON.parse(text);
  } catch (strictError) {
    if (typeof text !== 'string') throw strictError;
    let output = '';
    let close = '';
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (close) {
        if (ch === '\\') {
          output += ch + (text[++i] ?? '');
        } else if (ch === close) {
          output += '"';
          close = '';
        } else {
          output += ch === '"' ? '\\"' : ch;
        }
        continue;
      }
      if (ch === '“' || ch === '＂' || ch === '"') {
        close = ch === '“' ? '”' : ch;
        output += '"';
      } else if (ch === ',') {
        let next = i + 1;
        while (next < text.length && /\s/u.test(text[next])) next++;
        if (text[next] !== ']' && text[next] !== '}') output += ch;
      } else {
        output += ch;
      }
    }
    return JSON.parse(output.replace(/^\uFEFF/, ''));
  }
}
