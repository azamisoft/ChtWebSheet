// Excel quotes a field, not a physical line. A record terminator after
// the last row does not start a new row. A final tab does add a cell.
export function clipboardField(value) {
  const text = String(value ?? "");
  return /["\t\r\n]/u.test(text) ? '"' + text.replaceAll('"', '""') + '"' : text;
}

export function clipboardRows(value) {
  // Only record separators are interchangeable. CR and LF inside a quoted field are data.
  const text = String(value ?? "");
  const rows = [];
  let row = [];
  // Only strip a complete pair of delimiters. Preserve standalone quotes
  // in prose, even when the next cell contains a quoted field.
  const quoted = /"((?:[^"]|"")*)"(?=\t|\r|\n|$)/y;
  let i = 0;
  do {
    quoted.lastIndex = i;
    const field = text[i] === '"' && quoted.exec(text);
    if (field) {
      row.push(field[1].replaceAll('""', '"'));
      i = quoted.lastIndex;
    } else {
      const start = i;
      while (i < text.length && text[i] !== "\t" && text[i] !== "\n" && text[i] !== "\r") i++;
      row.push(text.slice(start, i));
    }
    if (text[i++] !== "\t") {
      if (text[i - 1] === "\r" && text[i] === "\n") i++;
      rows.push(row);
      row = [];
      if (i >= text.length) break;
    }
  } while (i <= text.length);
  return rows;
}
