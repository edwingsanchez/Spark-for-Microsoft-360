const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const ExcelJS = require('exceljs');

const unxml = (s) => s.replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

async function docx(buf) {
  const z = await JSZip.loadAsync(buf);
  const x = await z.file('word/document.xml').async('string');
  return unxml(x.replace(/<\/w:p>/g, '\n').replace(/<w:tab\/>/g, '\t').replace(/<\/w:tc>/g, ' | ').replace(/<w:br\/>/g, '\n'));
}
async function pptx(buf) {
  const z = await JSZip.loadAsync(buf);
  const slides = Object.keys(z.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f)).sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));
  const out = [];
  for (const [i, f] of slides.entries()) {
    const x = await z.file(f).async('string');
    out.push(`--- Diapositiva ${i + 1} ---\n` + unxml(x.replace(/<\/a:p>/g, '\n')).replace(/\n{2,}/g, '\n').trim());
  }
  return out.join('\n\n');
}
async function xlsx(file) {
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file);
  const out = [];
  wb.eachSheet(ws => {
    out.push(`--- Hoja: ${ws.name} ---`);
    ws.eachRow({ includeEmpty: false }, (row) => {
      out.push(row.values.slice(1).map(v => v == null ? '' : typeof v === 'object' ? (v.result ?? v.text ?? (v.richText ? v.richText.map(r => r.text).join('') : '')) : v).join(' | '));
    });
  });
  return out.join('\n');
}
module.exports = async (p) => {
  const ext = path.extname(p).toLowerCase();
  let text;
  if (ext === '.docx') text = await docx(fs.readFileSync(p));
  else if (ext === '.pptx') text = await pptx(fs.readFileSync(p));
  else if (ext === '.xlsx') text = await xlsx(p);
  else text = fs.readFileSync(p, 'utf8');
  return text.length > 60000 ? text.slice(0, 60000) + '\n…[recortado]' : text;
};
