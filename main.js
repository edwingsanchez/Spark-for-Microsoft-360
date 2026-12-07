const { app, BrowserWindow, ipcMain, shell, dialog, Notification, safeStorage, Tray, Menu, nativeImage } = require('electron');
const extract = require('./extract');
const path = require('path');
const fs = require('fs');
const os = require('os');
const { execFile } = require('child_process');
const gen = require('./generators');
const outlook = require('./outlook');

// ---------- Store ----------
const dir = () => app.getPath('userData');
const load = (n, d) => { try { return JSON.parse(fs.readFileSync(path.join(dir(), n), 'utf8')); } catch { return d; } };
const save = (n, v) => { fs.mkdirSync(dir(), { recursive: true }); fs.writeFileSync(path.join(dir(), n), JSON.stringify(v, null, 2)); };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

const DEFAULTS = {
  provider: 'gemini', geminiModel: 'gemini-2.5-flash', deepseekModel: 'deepseek-chat',
  deepseekBase: 'https://api.deepseek.com', geminiKey: '', deepseekKey: '', startWithWindows: true, userName: ''
};
const enc = (s) => (s && safeStorage.isEncryptionAvailable() ? 'enc:' + safeStorage.encryptString(s).toString('base64') : s);
const dec = (s) => { if (s && s.startsWith('enc:')) { try { return safeStorage.decryptString(Buffer.from(s.slice(4), 'base64')); } catch { return ''; } } return s || ''; };
const getSettings = () => ({ ...DEFAULTS, ...load('settings.json', {}) });
const keyOf = (p) => dec(getSettings()[p + 'Key']);

let win;
const send = (ch, data) => { if (win && !win.isDestroyed()) win.webContents.send(ch, data); };

// ---------- Tools ----------
const TOOLS = [
  { name: 'list_emails', description: 'Lista correos recientes de la bandeja de entrada de Outlook con vista previa.', parameters: { type: 'object', properties: { count: { type: 'integer', description: 'Cantidad (por defecto 10, máx 30)' }, unread_only: { type: 'boolean' }, query: { type: 'string', description: 'Texto a buscar en asunto/cuerpo (ej. factura, confirmación)' } } } },
  { name: 'read_email', description: 'Lee el contenido completo de un correo por su id.', parameters: { type: 'object', properties: { id: { type: 'string' } }, required: ['id'] } },
  { name: 'create_email_draft', description: 'Crea un borrador de correo (nuevo o respuesta) en la carpeta Borradores de Outlook. Nunca envía.', parameters: { type: 'object', properties: { to: { type: 'string' }, subject: { type: 'string' }, body: { type: 'string' }, reply_to_id: { type: 'string', description: 'Id del correo al que se responde' } }, required: ['body'] } },
  { name: 'list_events', description: 'Lista eventos del calendario de Outlook en un rango.', parameters: { type: 'object', properties: { from: { type: 'string', description: 'ISO local, ej. 2026-12-07T00:00' }, to: { type: 'string' } }, required: ['from', 'to'] } },
  { name: 'create_event', description: 'Crea un evento en el calendario de Outlook.', parameters: { type: 'object', properties: { subject: { type: 'string' }, start: { type: 'string', description: 'ISO local' }, end: { type: 'string' }, location: { type: 'string' }, body: { type: 'string' }, attendees: { type: 'array', items: { type: 'string' } } }, required: ['subject', 'start', 'end'] } },
  { name: 'update_event', description: 'Actualiza un evento existente por id (solo los campos indicados).', parameters: { type: 'object', properties: { id: { type: 'string' }, subject: { type: 'string' }, start: { type: 'string' }, end: { type: 'string' }, location: { type: 'string' }, body: { type: 'string' } }, required: ['id'] } },
  { name: 'create_document', description: 'Genera un documento Word (.docx) en segundo plano. content en Markdown simple: #/##/### títulos, - viñetas, 1. listas, **negrita**, tablas con |.', parameters: { type: 'object', properties: { title: { type: 'string' }, content: { type: 'string' }, location: { type: 'string', enum: ['onedrive', 'desktop'], description: 'onedrive por defecto; desktop solo si el usuario lo pide' } }, required: ['title', 'content'] } },
  {
    name: 'create_presentation', description: 'Genera una presentación PowerPoint (.pptx) en segundo plano. style: plain = diapositivas básicas de PowerPoint sin tema (solo contenido y formato); template = se aplica un tema REAL de Office (elige template); ai = diseño propio creado por la IA (define custom_design).',
    parameters: {
      type: 'object', properties: {
        title: { type: 'string' }, subtitle: { type: 'string' },
        style: { type: 'string', enum: ['plain', 'template', 'ai'] },
        template: { type: 'string', description: 'Nombre exacto de un tema real de Office instalado' },
        custom_design: { type: 'object', properties: { bg: { type: 'string', description: 'hex sin #' }, title: { type: 'string' }, text: { type: 'string' }, accent: { type: 'string' }, accent2: { type: 'string' }, font: { type: 'string' }, deco: { type: 'string', enum: ['left-bar', 'top-band', 'bottom-bar', 'side-block', 'circles', 'none'] } } },
        slides: { type: 'array', items: { type: 'object', properties: { title: { type: 'string' }, bullets: { type: 'array', items: { type: 'string' } }, notes: { type: 'string' } }, required: ['title'] } },
        location: { type: 'string', enum: ['onedrive', 'desktop'] }
      }, required: ['title', 'style', 'slides']
    }
  },
  { name: 'create_spreadsheet', description: 'Genera un libro Excel (.xlsx) en segundo plano. La primera fila de cada hoja es el encabezado. Texto que empiece con "=" se escribe como fórmula.', parameters: { type: 'object', properties: { title: { type: 'string' }, sheets: { type: 'array', items: { type: 'object', properties: { name: { type: 'string' }, rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } } }, required: ['name', 'rows'] } }, location: { type: 'string', enum: ['onedrive', 'desktop'] } }, required: ['title', 'sheets'] } },
  { name: 'save_skill', description: 'Guarda (o actualiza) una skill reutilizable: instrucciones o estilo que se aplicarán automáticamente en peticiones futuras.', parameters: { type: 'object', properties: { name: { type: 'string' }, description: { type: 'string', description: 'Cuándo aplicarla' }, instructions: { type: 'string' } }, required: ['name', 'instructions'] } },
  { name: 'schedule_task', description: 'Programa una rutina recurrente que ejecutará un prompt automáticamente.', parameters: { type: 'object', properties: { name: { type: 'string' }, prompt: { type: 'string', description: 'Instrucción autocontenida que se ejecutará' }, frequency: { type: 'string', enum: ['daily', 'weekly', 'monthly', 'on_app_start'] }, time: { type: 'string', description: 'HH:MM 24h' }, weekday: { type: 'integer', description: '0=domingo..6=sábado (weekly)' }, day_of_month: { type: 'integer', description: '1-31 (monthly)' } }, required: ['name', 'prompt', 'frequency'] } },
  { name: 'list_scheduled_tasks', description: 'Lista las rutinas programadas.', parameters: { type: 'object', properties: {} } },
  { name: 'delete_scheduled_task', description: 'Elimina una rutina por nombre o id.', parameters: { type: 'object', properties: { name: { type: 'string' } }, required: ['name'] } }
];
const TOOL_LABELS = { list_emails: 'Revisando correos', read_email: 'Leyendo correo', create_email_draft: 'Redactando borrador', list_events: 'Consultando calendario', create_event: 'Creando evento', update_event: 'Actualizando evento', create_document: 'Generando documento', create_presentation: 'Generando presentación', create_spreadsheet: 'Generando Excel', save_skill: 'Guardando skill', schedule_task: 'Programando rutina', list_scheduled_tasks: 'Listando rutinas', delete_scheduled_task: 'Eliminando rutina' };

// ---------- Files (background generation) ----------
function baseDir(loc) {
  if (loc === 'desktop') return app.getPath('desktop');
  const od = process.env.OneDrive || process.env.OneDriveCommercial || process.env.OneDriveConsumer;
  return path.join(od || app.getPath('documents'), 'Microsoft Spark');
}
function uniquePath(d, name, ext) {
  fs.mkdirSync(d, { recursive: true });
  const safe = name.replace(/[<>:"/\\|?*\x00-\x1f]/g, '').trim().slice(0, 80) || 'Sin título';
  let p = path.join(d, safe + ext), n = 2;
  while (fs.existsSync(p)) p = path.join(d, `${safe} (${n++})${ext}`);
  return p;
}
function queueFile(kind, a, ctx) {
  const ext = { document: '.docx', presentation: '.pptx', spreadsheet: '.xlsx' }[kind];
  const p = uniquePath(baseDir(a.location), a.title, ext);
  const rec = { id: uid(), kind, name: path.basename(p), path: p, status: 'working', createdAt: new Date().toISOString(), chatId: ctx.chatId || null, location: a.location === 'desktop' ? 'Escritorio' : 'OneDrive' };
  const files = load('files.json', []); files.unshift(rec); save('files.json', files); send('files:update');
  setImmediate(async () => {
    try {
      await gen[kind](a, p);
      rec.status = 'done';
      if (Notification.isSupported()) new Notification({ title: 'Microsoft Spark', body: `Listo: ${rec.name}` }).show();
    } catch (e) { rec.status = 'error'; rec.error = String(e.message || e); }
    const fs2 = load('files.json', []); const i = fs2.findIndex(f => f.id === rec.id); if (i >= 0) fs2[i] = rec; save('files.json', fs2); send('files:update');
  });
  return { status: 'generando_en_segundo_plano', archivo: rec.name, ruta: p, nota: 'Aparecerá en la sección Archivos de la app cuando termine.' };
}

// ---------- Scheduler ----------
function latestOccurrence(t, now) {
  const [h, m] = (t.time || '09:00').split(':').map(Number);
  const at = (d) => { const x = new Date(d); x.setHours(h || 0, m || 0, 0, 0); return x; };
  if (t.frequency === 'daily') { let x = at(now); if (x > now) x.setDate(x.getDate() - 1); return x; }
  if (t.frequency === 'weekly') { let x = at(now); while (x.getDay() !== (t.weekday ?? 1) || x > now) x.setDate(x.getDate() - 1); return x; }
  if (t.frequency === 'monthly') {
    const mk = (y, mo) => { const last = new Date(y, mo + 1, 0).getDate(); const x = at(new Date(y, mo, Math.min(t.day_of_month || 1, last))); return x; };
    let x = mk(now.getFullYear(), now.getMonth()); if (x > now) x = mk(now.getFullYear(), now.getMonth() - 1); return x;
  }
  return null;
}
let running = new Set();
async function runTask(t, manual) {
  if (running.has(t.id)) return; running.add(t.id);
  send('tasks:update');
  let result = '', ok = true;
  try {
    result = await runAgent([{ role: 'user', content: t.prompt }], { chatId: null, headless: true });
  } catch (e) { ok = false; result = String(e.message || e); }
  const tasks = load('tasks.json', []); const i = tasks.findIndex(x => x.id === t.id);
  if (i >= 0) { tasks[i].lastRun = new Date().toISOString(); tasks[i].lastResult = result; tasks[i].lastOk = ok; save('tasks.json', tasks); }
  running.delete(t.id); send('tasks:update');
  if (Notification.isSupported()) new Notification({ title: 'Rutina: ' + t.name, body: (ok ? result : 'Error: ' + result).slice(0, 180) }).show();
}
function tick(startup) {
  const now = new Date();
  for (const t of load('tasks.json', [])) {
    if (!t.enabled) continue;
    if (t.frequency === 'on_app_start') { if (startup) runTask(t); continue; }
    const occ = latestOccurrence(t, now); if (!occ) continue;
    const since = new Date(t.lastRun || t.createdAt);
    if (occ > since) runTask(t);
  }
}

// ---------- Tool execution ----------
async function execTool(name, a, ctx) {
  switch (name) {
    case 'list_emails': return outlook.listEmails(a);
    case 'read_email': return outlook.readEmail(a);
    case 'create_email_draft': return outlook.draft(a);
    case 'list_events': return outlook.listEvents(a);
    case 'create_event': return outlook.createEvent(a);
    case 'update_event': return outlook.updateEvent(a);
    case 'create_document': return queueFile('document', a, ctx);
    case 'create_presentation': return queueFile('presentation', a, ctx);
    case 'create_spreadsheet': return queueFile('spreadsheet', a, ctx);
    case 'save_skill': {
      const s = load('skills.json', []); const i = s.findIndex(x => x.name.toLowerCase() === a.name.toLowerCase());
      const rec = { id: i >= 0 ? s[i].id : uid(), name: a.name, description: a.description || '', instructions: a.instructions, enabled: true };
      if (i >= 0) s[i] = rec; else s.push(rec); save('skills.json', s); send('skills:update'); return { ok: true, skill: a.name };
    }
    case 'schedule_task': {
      const t = load('tasks.json', []);
      const rec = { id: uid(), name: a.name, prompt: a.prompt, frequency: a.frequency, time: a.time || '09:00', weekday: a.weekday, day_of_month: a.day_of_month, enabled: true, createdAt: new Date().toISOString() };
      t.push(rec); save('tasks.json', t); send('tasks:update'); return { ok: true, id: rec.id };
    }
    case 'list_scheduled_tasks': return load('tasks.json', []).map(({ id, name, frequency, time, weekday, day_of_month, enabled }) => ({ id, name, frequency, time, weekday, day_of_month, enabled }));
    case 'delete_scheduled_task': {
      const t = load('tasks.json', []); const n = t.filter(x => x.id !== a.name && x.name.toLowerCase() !== a.name.toLowerCase());
      save('tasks.json', n); send('tasks:update'); return { deleted: t.length - n.length };
    }
  }
  throw new Error('Herramienta desconocida: ' + name);
}

// ---------- LLM ----------
function systemPrompt(headless) {
  const skills = load('skills.json', []).filter(s => s.enabled !== false);
  const now = new Date();
  let p = `Eres Microsoft Spark, un asistente de IA de escritorio para aplicaciones de Windows/Microsoft 365 (Outlook, Word, PowerPoint, Excel, OneDrive). Responde en el idioma del usuario (por defecto español), de forma concisa.
Fecha y hora local: ${now.toString()}. Zona horaria del sistema: ${Intl.DateTimeFormat().resolvedOptions().timeZone}.
Reglas:
- Correo: puedes revisar, extraer confirmaciones/facturas (proveedor, fecha, monto, número) y crear BORRADORES. Nunca envías correos.
- Calendario: crea/actualiza eventos con fechas ISO locales; resuelve fechas relativas con la fecha actual.
- Archivos (Word, PowerPoint, Excel): usa las herramientas create_*. Se generan EN SEGUNDO PLANO y aparecen en la sección "Archivos". Se guardan en OneDrive por defecto; usa location=desktop solo si el usuario pide el escritorio.
- Presentaciones: si el usuario no indicó estilo, pregunta brevemente: (1) sin diseño, solo contenido y formato, (2) un tema real de PowerPoint (ej. Office Theme, Facet, Ion, Retrospect, Integral, Slice, Wisp, Organic, Gallery, Dune; la lista completa está en el parámetro template) o (3) diseño propio de la IA. Luego genera.
- Rutinas: usa schedule_task cuando pidan algo recurrente. Skills: usa save_skill cuando pidan recordar un estilo/instrucciones reutilizables.
- Genera contenido real y completo a partir de la información del usuario; no inventes datos de correos ni del calendario: consúltalos con herramientas.`;
  if (headless) p += '\n- Esta es una ejecución programada sin supervisión: no hagas preguntas, completa la tarea y resume el resultado.';
  if (skills.length) p += '\n\nSKILLS DEL USUARIO (aplícalas automáticamente cuando correspondan):\n' + skills.map(s => `### ${s.name}${s.description ? ' — ' + s.description : ''}\n${s.instructions}`).join('\n\n');
  return p;
}
async function post(url, headers, body) {
  const r = await fetch(url, { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify(body) });
  const txt = await r.text(); let j; try { j = JSON.parse(txt); } catch { j = null; }
  if (!r.ok) throw new Error(`API ${r.status}: ${(j?.error?.message || txt).slice(0, 400)}`);
  return j;
}
function toGemini(msgs) {
  const out = [];
  for (const m of msgs) {
    if (m.role === 'user') out.push({ role: 'user', parts: [{ text: m.content }] });
    else if (m.role === 'assistant') {
      const parts = m._parts || [...(m.content ? [{ text: m.content }] : []), ...(m.tool_calls || []).map(c => ({ functionCall: { name: c.name, args: c.args } }))];
      out.push({ role: 'model', parts: parts.length ? parts : [{ text: '' }] });
    } else if (m.role === 'tool') {
      const part = { functionResponse: { name: m.name, response: { result: m.content } } };
      const last = out[out.length - 1];
      if (last && last._tool) last.parts.push(part); else out.push({ role: 'user', parts: [part], _tool: true });
    }
  }
  return out.map(({ _tool, ...r }) => r);
}
async function callGemini(s, msgs, headless) {
  const key = dec(s.geminiKey); if (!key) throw new Error('Falta la API key de Gemini. Agrégala en Configuración.');
  const j = await post(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(s.geminiModel)}:generateContent`, { 'x-goog-api-key': key }, {
    systemInstruction: { parts: [{ text: systemPrompt(headless) }] }, contents: toGemini(msgs), tools: [{ functionDeclarations: TOOLS }]
  });
  const c = j.candidates?.[0];
  if (!c?.content?.parts) throw new Error('Gemini no devolvió respuesta' + (j.promptFeedback?.blockReason ? ` (${j.promptFeedback.blockReason})` : c?.finishReason ? ` (${c.finishReason})` : ''));
  const parts = c.content.parts;
  return {
    role: 'assistant', content: parts.filter(p => p.text && !p.thought).map(p => p.text).join(''),
    tool_calls: parts.filter(p => p.functionCall).map(p => ({ id: uid(), name: p.functionCall.name, args: p.functionCall.args || {} })), _parts: parts
  };
}
async function callDeepseek(s, msgs, headless) {
  const key = dec(s.deepseekKey); if (!key) throw new Error('Falta la API key de DeepSeek. Agrégala en Configuración.');
  const messages = [{ role: 'system', content: systemPrompt(headless) }];
  for (const m of msgs) {
    if (m.role === 'user') messages.push({ role: 'user', content: m.content });
    else if (m.role === 'assistant') {
      const o = { role: 'assistant', content: m.content || null };
      if (m.tool_calls?.length) o.tool_calls = m.tool_calls.map(c => ({ id: c.id, type: 'function', function: { name: c.name, arguments: JSON.stringify(c.args) } }));
      if (m.reasoning) o.reasoning_content = m.reasoning;
      messages.push(o);
    } else messages.push({ role: 'tool', tool_call_id: m.tool_call_id, content: m.content });
  }
  const j = await post(s.deepseekBase.replace(/\/$/, '') + '/chat/completions', { authorization: 'Bearer ' + key }, {
    model: s.deepseekModel, messages, tools: TOOLS.map(t => ({ type: 'function', function: t }))
  });
  const m = j.choices?.[0]?.message; if (!m) throw new Error('DeepSeek no devolvió respuesta');
  return {
    role: 'assistant', content: m.content || '', reasoning: m.reasoning_content,
    tool_calls: (m.tool_calls || []).map(c => { let args = {}; try { args = JSON.parse(c.function.arguments || '{}'); } catch { } return { id: c.id, name: c.function.name, args }; })
  };
}
async function runAgent(history, ctx) {
  const s = getSettings(); const msgs = history;
  for (let i = 0; i < 10; i++) {
    const reply = await (s.provider === 'deepseek' ? callDeepseek : callGemini)(s, msgs, ctx.headless);
    msgs.push(reply); ctx.onMessage?.(reply);
    if (!reply.tool_calls.length) return reply.content;
    for (const c of reply.tool_calls) {
      send('chat:event', { chatId: ctx.chatId, type: 'tool', label: TOOL_LABELS[c.name] || c.name });
      let out; try { out = JSON.stringify(await execTool(c.name, c.args, ctx)); } catch (e) { out = JSON.stringify({ error: String(e.message || e) }); }
      const tm = { role: 'tool', tool_call_id: c.id, name: c.name, content: out.length > 6000 ? out.slice(0, 6000) + '…' : out };
      msgs.push(tm); ctx.onMessage?.(tm);
    }
  }
  return 'Alcancé el límite de pasos. Intenta dividir la petición.';
}

// ---------- IPC ----------
const chatBusy = new Set();
function registerIpc() {
  ipcMain.handle('settings:get', () => {
    const s = getSettings();
    return { ...s, geminiKey: '', deepseekKey: '', hasGeminiKey: !!dec(s.geminiKey), hasDeepseekKey: !!dec(s.deepseekKey), userName: s.userName || os.userInfo().username, oneDrive: baseDir('onedrive'), desktop: baseDir('desktop') };
  });
  ipcMain.handle('settings:set', (_, v) => {
    const cur = getSettings(); const n = { ...cur, ...v };
    n.geminiKey = v.geminiKey ? enc(v.geminiKey) : cur.geminiKey;
    n.deepseekKey = v.deepseekKey ? enc(v.deepseekKey) : cur.deepseekKey;
    if (v.clearGemini) n.geminiKey = ''; if (v.clearDeepseek) n.deepseekKey = '';
    delete n.clearGemini; delete n.clearDeepseek; delete n.hasGeminiKey; delete n.hasDeepseekKey; delete n.oneDrive; delete n.desktop;
    save('settings.json', n); applyLogin(); return true;
  });
  ipcMain.handle('models:list', async (_, provider) => {
    const s = getSettings();
    try {
      if (provider === 'gemini') {
        const r = await fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': dec(s.geminiKey) } });
        const j = await r.json(); if (!r.ok) throw new Error(j.error?.message);
        return { ok: true, models: j.models.filter(m => m.supportedGenerationMethods?.includes('generateContent')).map(m => m.name.replace('models/', '')).filter(n => n.startsWith('gemini')) };
      }
      const r = await fetch(s.deepseekBase.replace(/\/$/, '') + '/models', { headers: { authorization: 'Bearer ' + dec(s.deepseekKey) } });
      const j = await r.json(); if (!r.ok) throw new Error(j.error?.message);
      return { ok: true, models: j.data.map(m => m.id) };
    } catch (e) { return { ok: false, error: String(e.message || e) }; }
  });
  ipcMain.handle('chat:list', () => load('chats.json', []).map(({ id, title, updatedAt }) => ({ id, title, updatedAt })).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt)));
  ipcMain.handle('chat:get', (_, id) => load('chats.json', []).find(c => c.id === id) || null);
  ipcMain.handle('chat:delete', (_, id) => { save('chats.json', load('chats.json', []).filter(c => c.id !== id)); return true; });
  ipcMain.handle('chat:send', async (_, { chatId, text, attachments }) => {
    const chats = load('chats.json', []);
    let chat = chats.find(c => c.id === chatId);
    if (!chat) { chat = { id: uid(), title: text.slice(0, 48) || 'Nuevo chat', messages: [], updatedAt: '' }; chats.push(chat); }
    if (chatBusy.has(chat.id)) return { error: 'Este chat aún está trabajando.' };
    chatBusy.add(chat.id);
    let content = text;
    for (const a of attachments || []) content += `\n\n--- Archivo adjunto: ${a.name} ---\n${a.content}`;
    chat.messages.push({ role: 'user', content, display: text, attachments: (attachments || []).map(a => a.name) });
    chat.updatedAt = new Date().toISOString(); save('chats.json', chats);
    send('chat:event', { chatId: chat.id, type: 'start' });
    let error = null;
    const persist = () => { const all = load('chats.json', []); const i = all.findIndex(c => c.id === chat.id); if (i >= 0) all[i] = chat; else all.push(chat); chat.updatedAt = new Date().toISOString(); save('chats.json', all); };
    try {
      const before = chat.messages.length;
      await runAgent(chat.messages, { chatId: chat.id, onMessage: () => { persist(); send('chat:event', { chatId: chat.id, type: 'message' }); } });
    } catch (e) {
      error = String(e.message || e);
      chat.messages.push({ role: 'assistant', content: '⚠️ ' + error, error: true, tool_calls: [] }); persist();
    }
    chatBusy.delete(chat.id);
    send('chat:event', { chatId: chat.id, type: 'done' });
    return { chatId: chat.id, error };
  });
  ipcMain.handle('files:list', () => load('files.json', []));
  ipcMain.handle('files:open', (_, p) => shell.openPath(p));
  ipcMain.handle('files:reveal', (_, p) => shell.showItemInFolder(p));
  ipcMain.handle('files:remove', (_, id) => { save('files.json', load('files.json', []).filter(f => f.id !== id)); return true; });
  ipcMain.handle('tasks:list', () => load('tasks.json', []).map(t => ({ ...t, running: running.has(t.id) })));
  ipcMain.handle('tasks:save', (_, t) => {
    const all = load('tasks.json', []); const i = all.findIndex(x => x.id === t.id);
    if (i >= 0) all[i] = { ...all[i], ...t }; else all.push({ ...t, id: uid(), enabled: true, createdAt: new Date().toISOString() });
    save('tasks.json', all); send('tasks:update'); return true;
  });
  ipcMain.handle('tasks:delete', (_, id) => { save('tasks.json', load('tasks.json', []).filter(t => t.id !== id)); return true; });
  ipcMain.handle('tasks:run', (_, id) => { const t = load('tasks.json', []).find(x => x.id === id); if (t) runTask(t, true); return true; });
  ipcMain.handle('skills:list', () => load('skills.json', []));
  ipcMain.handle('skills:save', (_, s) => {
    const all = load('skills.json', []); const i = all.findIndex(x => x.id === s.id);
    if (i >= 0) all[i] = { ...all[i], ...s }; else all.push({ ...s, id: uid(), enabled: true });
    save('skills.json', all); return true;
  });
  ipcMain.handle('skills:delete', (_, id) => { save('skills.json', load('skills.json', []).filter(s => s.id !== id)); return true; });
  ipcMain.handle('dialog:attach', async () => {
    const r = await dialog.showOpenDialog(win, { properties: ['openFile', 'multiSelections'], filters: [{ name: 'Documentos y texto', extensions: ['docx', 'pptx', 'xlsx', 'txt', 'md', 'csv', 'json', 'html', 'xml', 'log', 'eml'] }] });
    if (r.canceled) return [];
    const out = [];
    for (const p of r.filePaths) { try { out.push({ name: path.basename(p), content: await extract(p) }); } catch (e) { out.push({ name: path.basename(p), content: '[No se pudo leer: ' + e.message + ']' }); } }
    return out;
  });
}

let tray, quitting = false;
const hiddenStart = process.argv.includes('--hidden');
const ICON = path.join(__dirname, 'assets', 'icon.png');
function showWindow() { if (!win || win.isDestroyed()) createWindow(); else { win.show(); win.focus(); } }
function applyLogin() {
  app.setLoginItemSettings({ openAtLogin: !!getSettings().startWithWindows, path: process.execPath, args: [...(app.isPackaged ? [] : [__dirname]), '--hidden'] });
}
function createWindow() {
  win = new BrowserWindow({
    width: 1280, height: 820, minWidth: 900, minHeight: 600, title: 'Microsoft Spark', icon: ICON,
    backgroundMaterial: 'mica', backgroundColor: '#00000000', autoHideMenuBar: true, show: !hiddenStart,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false }
  });
  win.loadFile('index.html');
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:/.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.on('close', (e) => {
    if (quitting) return;
    e.preventDefault(); win.hide();
    if (!load('tray-hint.json', false)) { save('tray-hint.json', true); if (Notification.isSupported()) new Notification({ title: 'Microsoft Spark', body: 'Sigue activo en segundo plano (bandeja del sistema). Clic derecho en el icono para salir.' }).show(); }
  });
}
function createTray() {
  tray = new Tray(nativeImage.createFromPath(ICON).resize({ width: 16, height: 16 }));
  tray.setToolTip('Microsoft Spark');
  tray.setContextMenu(Menu.buildFromTemplate([
    { label: 'Abrir Microsoft Spark', click: showWindow },
    { label: 'Nuevo chat', click: () => { showWindow(); send('nav:newchat'); } },
    { type: 'separator' },
    { label: 'Salir por completo', click: () => { quitting = true; app.quit(); } }
  ]));
  tray.on('click', showWindow);
}
if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', showWindow);
  app.on('before-quit', () => { quitting = true; });
  app.whenReady().then(() => {
    app.setAppUserModelId('com.microsoft.spark');
    const themes = gen.listThemes();
    if (themes.length) { const t = TOOLS.find(x => x.name === 'create_presentation').parameters.properties.template; t.enum = themes; t.description = 'Tema real de Office instalado en este equipo'; }
    registerIpc(); createTray(); createWindow(); applyLogin();
    setTimeout(() => tick(true), 4000); setInterval(() => tick(false), 30000);
    app.on('activate', showWindow);
  });
  app.on('window-all-closed', () => { /* se mantiene en la bandeja */ });
}