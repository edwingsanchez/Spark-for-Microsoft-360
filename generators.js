const fs = require('fs');
const docx = require('docx');
const PptxGenJS = require('pptxgenjs');
const ExcelJS = require('exceljs');

// ---------- Word ----------
function runs(text, base = {}) {
  return String(text).split(/(\*\*[^*]+\*\*)/).filter(Boolean).map(t =>
    t.startsWith('**') && t.endsWith('**') && t.length > 4 ? new docx.TextRun({ ...base, text: t.slice(2, -2), bold: true }) : new docx.TextRun({ ...base, text: t }));
}
exports.document = async (a, file) => {
  const { Paragraph, HeadingLevel, Table, TableRow, TableCell, WidthType } = docx;
  const kids = [new Paragraph({ heading: HeadingLevel.TITLE, children: runs(a.title) })];
  const lines = String(a.content).replace(/\r/g, '').split('\n');
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i], t = l.trim();
    if (!t) continue;
    let m;
    if (t.startsWith('|')) {
      const rows = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) { if (!/^\|[\s:|-]+\|?$/.test(lines[i].trim())) rows.push(lines[i].trim().replace(/^\||\|$/g, '').split('|').map(c => c.trim())); i++; }
      i--;
      kids.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: rows.map((r, ri) => new TableRow({ children: r.map(c => new TableCell({ children: [new Paragraph({ children: runs(c, ri === 0 ? { bold: true } : {}) })] })) })) }));
      kids.push(new Paragraph(''));
    } else if ((m = t.match(/^(#{1,3})\s+(.*)/))) kids.push(new Paragraph({ heading: [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3][m[1].length - 1], children: runs(m[2]) }));
    else if ((m = t.match(/^[-*•]\s+(.*)/))) kids.push(new Paragraph({ bullet: { level: l.match(/^\s*/)[0].length >= 2 ? 1 : 0 }, children: runs(m[1]) }));
    else if ((m = t.match(/^(\d+)[.)]\s+(.*)/))) kids.push(new Paragraph({ indent: { left: 360 }, children: runs(m[1] + '. ' + m[2]) }));
    else kids.push(new Paragraph({ spacing: { after: 120 }, children: runs(t) }));
  }
  const doc = new docx.Document({ title: a.title, styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } }, sections: [{ children: kids }] });
  fs.writeFileSync(file, await docx.Packer.toBuffer(doc));
};

// ---------- PowerPoint ----------
const TEMPLATES = {
  'Office Theme': { bg: 'FFFFFF', title: '262626', text: '404040', accent: '4472C4', font: 'Calibri', deco: 'none' },
  Facet: { bg: 'FFFFFF', title: '4F6228', text: '404040', accent: '90C226', accent2: '54A021', font: 'Trebuchet MS', deco: 'left-bar' },
  Ion: { bg: '1E5155', title: 'FFFFFF', text: 'E8F3F4', accent: '3891A7', accent2: 'FEB80A', font: 'Century Gothic', deco: 'side-block' },
  Retrospect: { bg: 'FFFFFF', title: '3A3A3A', text: '4A4A4A', accent: 'E48312', accent2: 'BD582C', font: 'Calibri', deco: 'bottom-bar' },
  Integral: { bg: 'F2F2F2', title: '1CADE4', text: '404040', accent: '2683C6', accent2: '27CED7', font: 'Tw Cen MT', deco: 'top-band' },
  Berlin: { bg: '2B2B2B', title: 'FFFFFF', text: 'EDEDED', accent: 'F09415', accent2: 'C1B56B', font: 'Trebuchet MS', deco: 'top-band' }
};
const hex = (v, d) => (/^#?[0-9a-fA-F]{6}$/.test(v || '') ? v.replace('#', '').toUpperCase() : d);
// Temas reales de Office (.thmx) + PowerPoint real vía COM
const os = require('os'), path = require('path'), { execFile } = require('child_process');
function themeDir() {
  const roots = [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], 'C:\\Program Files'].filter(Boolean);
  for (const r of roots) for (const sub of ['Microsoft Office\\root\\Document Themes 16', 'Microsoft Office\\Document Themes 16', 'Microsoft Office\\root\\Document Themes 15'])
    if (fs.existsSync(path.join(r, sub))) return path.join(r, sub);
  return null;
}
exports.listThemes = () => { const d = themeDir(); return d ? fs.readdirSync(d).filter(f => /\.thmx$/i.test(f)).map(f => f.replace(/\.thmx$/i, '')) : []; };
const COM = String.raw`$ErrorActionPreference='Stop'
$a=Get-Content -Raw -Encoding UTF8 $env:SPARK_FILE | ConvertFrom-Json
$app=New-Object -ComObject PowerPoint.Application
$pres=$app.Presentations.Add(0)
try {
  if($a.theme){ $pres.ApplyTheme($a.theme) }
  $cr=[string][char]13
  function Fill($sl,$types,$text){ foreach($s in $sl.Shapes){ if($s.Type -eq 14 -and ($types -contains $s.PlaceholderFormat.Type)){ $s.TextFrame.TextRange.Text=$text; return } } }
  function Clean($sl){ for($i=$sl.Shapes.Count;$i -ge 1;$i--){ $s=$sl.Shapes.Item($i); if($s.Type -eq 14 -and $s.HasTextFrame -and -not $s.TextFrame.HasText){ $s.Delete() } } }
  $L=$pres.SlideMaster.CustomLayouts
  $t=$pres.Slides.AddSlide(1,$L.Item(1)); Fill $t @(1,3) $a.title; if($a.subtitle){ Fill $t @(4,2,7) $a.subtitle }; Clean $t
  foreach($d in @($a.slides)){
    $s=$pres.Slides.AddSlide($pres.Slides.Count+1,$L.Item(2)); Fill $s @(1,3) $d.title
    if($d.bullets){ Fill $s @(2,7,13) ([string]::Join($cr,[string[]]@($d.bullets))) }
    Clean $s
    if($d.notes){ $s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text=$d.notes }
  }
  $pres.SaveAs($a.file)
} finally { $pres.Close(); if($app.Presentations.Count -eq 0){ $app.Quit() } }`;
function viaPowerPoint(a, file) {
  let theme = '';
  if (a.style === 'template') {
    const dir = themeDir(); if (!dir) throw new Error('No se encontraron los temas de Office instalados.');
    const want = String(a.template || 'Office Theme').toLowerCase();
    const f = fs.readdirSync(dir).find(x => x.toLowerCase() === want + '.thmx') || fs.readdirSync(dir).find(x => x.toLowerCase().startsWith(want));
    if (!f) throw new Error('Tema de Office no encontrado: ' + a.template);
    theme = path.join(dir, f);
  }
  const tmp = path.join(os.tmpdir(), 'spark-' + Date.now() + '.json');
  fs.writeFileSync(tmp, JSON.stringify({ title: a.title, subtitle: a.subtitle || '', slides: a.slides || [], theme, file }), 'utf8');
  return new Promise((res, rej) => execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', Buffer.from(COM, 'utf16le').toString('base64')],
    { env: { ...process.env, SPARK_FILE: tmp }, timeout: 180000, windowsHide: true }, (e, o, err) => {
      fs.rmSync(tmp, { force: true });
      if (e) rej(new Error('PowerPoint: ' + (err || e.message).toString().split('\n')[0].slice(0, 250))); else res();
    }));
}
exports.presentation = async (a, file) => {
  if (a.style === 'plain' || a.style === 'template') {
    try { return await viaPowerPoint(a, file); }
    catch (e) { if (a.style === 'template') throw e; /* plain: respaldo sin PowerPoint */ }
  }
  return pptxFallback(a, file);
};
const pptxFallback = async (a, file) => {
  const pptx = new PptxGenJS(); pptx.layout = 'LAYOUT_WIDE'; pptx.title = a.title;
  const W = 13.33, H = 7.5, S = pptx.ShapeType;
  let d;
  if (a.style === 'plain') d = { bg: 'FFFFFF', title: '000000', text: '000000', accent: '000000', font: 'Calibri', deco: 'none', plain: true };
  else if (a.style === 'template') d = TEMPLATES[a.template] || TEMPLATES['Office Theme'];
  else {
    const c = a.custom_design || {};
    d = { bg: hex(c.bg, '0F172A'), title: hex(c.title, 'FFFFFF'), text: hex(c.text, 'CBD5E1'), accent: hex(c.accent, '6366F1'), accent2: hex(c.accent2, 'EC4899'), font: c.font || 'Segoe UI', deco: c.deco || 'circles' };
  }
  const a2 = d.accent2 || d.accent;
  const deco = (s, first) => {
    s.background = { color: d.bg };
    const R = (x, y, w, h, color, shape = S.rect) => s.addShape(shape, { x, y, w, h, fill: { color }, line: { color, width: 0 } });
    switch (d.deco) {
      case 'left-bar': R(0, 0, first ? 0.9 : 0.35, H, d.accent); R(first ? 0.9 : 0.35, 0, 0.12, H, a2); break;
      case 'top-band': R(0, 0, W, first ? 0.5 : 0.28, d.accent); R(0, first ? 0.5 : 0.28, W, 0.06, a2); break;
      case 'bottom-bar': R(0, H - (first ? 0.7 : 0.3), W, first ? 0.7 : 0.3, d.accent); R(0, H - (first ? 0.7 : 0.3) - 0.06, W, 0.06, a2); break;
      case 'side-block': R(W - (first ? 3.2 : 0.6), 0, first ? 3.2 : 0.6, H, d.accent); R(W - (first ? 3.2 : 0.6) - 0.1, 0, 0.1, H, a2); break;
      case 'circles': R(W - 4, -2, 6, 6, d.accent, S.ellipse); R(W - 2.2, 0.8, 3.2, 3.2, a2, S.ellipse); if (!first) { R(-1.5, H - 1.2, 3, 3, d.accent, S.ellipse); } break;
      default: if (!d.plain) R(0.9, first ? 4.3 : 1.55, 1.6, 0.06, d.accent);
    }
  };
  const right = d.deco === 'side-block' ? 0.9 : 0.5;
  const title = pptx.addSlide(); deco(title, true);
  title.addText(a.title, { x: 0.9, y: 2.2, w: W - 0.9 - 3.4 - right * 0 - 0.6, h: 2, fontFace: d.font, fontSize: 44, bold: true, color: d.title, valign: 'bottom' });
  if (a.subtitle) title.addText(a.subtitle, { x: 0.9, y: 4.5, w: W - 5, h: 1, fontFace: d.font, fontSize: 22, color: d.text, valign: 'top' });
  for (const sl of a.slides || []) {
    const s = pptx.addSlide(); deco(s, false);
    const w = W - 0.9 - (d.deco === 'side-block' ? 1.4 : 0.9) ;
    s.addText(sl.title, { x: 0.9, y: 0.5, w, h: 1, fontFace: d.font, fontSize: 32, bold: true, color: d.title, valign: 'middle' });
    if (sl.bullets?.length) s.addText(sl.bullets.map(b => ({ text: String(b), options: { bullet: d.plain || true, breakLine: true, paraSpaceAfter: 10 } })), { x: 0.9, y: 1.8, w, h: H - 2.6, fontFace: d.font, fontSize: sl.bullets.length > 6 ? 18 : 22, color: d.text, valign: 'top' });
    if (sl.notes) s.addNotes(sl.notes);
  }
  await pptx.writeFile({ fileName: file });
};

// ---------- Excel ----------
exports.spreadsheet = async (a, file) => {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Microsoft Spark';
  for (const sh of a.sheets) {
    const ws = wb.addWorksheet(String(sh.name).replace(/[\\/?*[\]:]/g, '').slice(0, 31) || 'Hoja');
    (sh.rows || []).forEach((r, ri) => {
      const row = ws.addRow(r.map(v => {
        if (typeof v === 'string') { if (v.startsWith('=')) return { formula: v.slice(1) }; if (v.trim() !== '' && !isNaN(v) && !/^0\d/.test(v.trim())) return Number(v); }
        return v;
      }));
      if (ri === 0) row.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF217346' } }; c.alignment = { vertical: 'middle' }; });
    });
    ws.columns.forEach((col, i) => { let m = 8; (sh.rows || []).forEach(r => { const v = r[i]; if (v != null && !String(v).startsWith('=')) m = Math.max(m, String(v).length + 2); }); col.width = Math.min(m, 50); });
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    if ((sh.rows || []).length > 1 && sh.rows[0].length) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: sh.rows[0].length } };
  }
  await wb.xlsx.writeFile(file);
};
