// 字体工具：所有模块统一用 fontSpec = { family, size(px), bold, italic }
export function stripFontQuotes(name) {
  if (!name) return 'serif';
  return String(name).replace(/^["']|["']$/g, '');
}

export function fontSpecToCss({ family, size, bold, italic }) {
  const fam = stripFontQuotes(family);
  const parts = [];
  if (italic) parts.push('italic');
  if (bold) parts.push('bold');
  parts.push(`${size}px`);
  // 中文名不需要引号，但带空格的英文名需要
  parts.push(/\s/.test(fam) && !/^[一-龥]+$/.test(fam) ? `"${fam}"` : fam);
  parts.push('sans-serif');
  return parts.join(' ');
}
