/**
 * Cell address helpers: column index to letter, A1 notation.
 */

export function colToLetter(col: number): string {
  let s = '';
  while (col > 0) {
    const r = (col - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

export function cellAddress(row: number, col: number): string {
  return colToLetter(col) + row;
}
