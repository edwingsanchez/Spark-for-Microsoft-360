const $ = (s, r = document) => r.querySelector(s);
const main = $('#main');
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const state = { view: 'chat', chatId: null, busy: new Set(), pending: [], settings: null, tools: {} };
const ICON = { send: '<svg viewBox="0 0 24 24"><path d="M12 19V5M5 12l7-7 7 7"/></svg>', clip: '<svg viewBox="0 0 24 24"><path d="M20 11l-8.5 8.5a5 5 0 01-7-7L13 4a3.5 3.5 0 015 5l-8.5 8.5a2 2 0 01-3-3L14 7"/></svg>' };
const toast = (m) => { const t = $('#toast'); t.textContent = m; t.classList.remove('hidden'); setTimeout(() => t.classList.add('hidden'), 3000); };

function md(src) {
  const blocks = []; let t = esc(src).replace(/```(\w*)\n([\s\S]*?)```/g, (_, l, c) => { blocks.push(`<pre><code>${c}</code></pre>`); return `\u0000${blocks.length - 1}\u0000`; });
  const inline = (s) => s.replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/(^|\W)\*([^*\n]+)\*/g, '$1<i>$2</i>').replace(/\[([^\]]+)\]\((https?:[^)]+)\)/g, '<a href="$2" target="_blank">$1</a>');
  const lines = t.split('\n'); let out = '', list = null;
  const close = () => { if (list) { out += `</${list}>`; list = null; } };
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i]; let m;
    if (/^\s*\|/.test(l)) {
      close(); const rows = [];
      while (i < lines.length && /^\s*\|/.test(lines[i])) { if (!/^\s*\|[\s:|-]+\|?\s*$/.test(lines[i])) rows.push(lines[i].trim().replace(/^\||\|$/g, '').split('|')); i++; } i--;
      out += '<table>' + rows.map((r, ri) => '<tr>' + r.map(c => `<${ri ? 'td' : 'th'}>${inline(c.trim())}</${ri ? 'td' : 'th'}>`).join('') + '</tr>').join('') + '</table>';
    } else if ((m = l.match(/^(#{1,4})\s+(.*)/))) { close(); out += `<h${m[1].length + 2}>${inline(m[2])}</h${m[1].length + 2}>`; }
    else if ((m = l.match(/^\s*[-*â€¢]\s+(.*)/))) { if (list !== 'ul') { close(); out += '<ul>'; list = 'ul'; } out += `<li>${inline(m[1])}</li>`; }
    else if ((m = l.match(/^\s*\d+[.)]\s+(.*)/))) { if (list !== 'ol') { close(); out += '<ol>'; list = 'ol'; } out += `<li>${inline(m[1])}</li>`; }
    else if (!l.trim()) close(); else { close(); out += `<p>${inline(l)}</p>`; }
  }
  close(); return out.replace(/\u0000(\d+)\u0000/g, (_, n) => blocks[n]);
}

// ---------- navigation ----------
document.addEventListener('click', (e) => {
  const nav = e.target.closest('[data-view]'); if (nav) show(nav.dataset.view);
});
$('#newChat').onclick = () => { state.chatId = null; state.pending = []; show('chat'); };
function show(v) {
  state.view = v;
  document.querySelectorAll('.nav').forEach(n => n.classList.toggle('active', n.dataset.view === v));
  ({ chat: viewChat, files: viewFiles, routines: viewRoutines, skills: viewSkills, settings: viewSettings })[v]();
}
async function refreshRecent() {
  const chats = await spark.chats();
  $('#recent').innerHTML = chats.map(c => `<div class="chat-item ${c.id === state.chatId ? 'active' : ''}" data-id="${c.id}"><span>${esc(c.title)}</span><button class="x" data-del="${c.id}">âœ•</button></div>`).join('');
}
$('#recent').onclick = async (e) => {
  const del = e.target.closest('[data-del]');
  if (del) { await spark.deleteChat(del.dataset.del); if (state.chatId === del.dataset.del) state.chatId = null; refreshRecent(); if (state.view === 'chat') viewChat(); return; }
  const it = e.target.closest('.chat-item'); if (it) { state.chatId = it.dataset.id; show('chat'); }
};

// ---------- chat ----------
const greeting = () => { const h = new Date().getHours(); return h < 12 ? 'Buenos dÃ­as' : h < 19 ? 'Buenas tardes' : 'Buenas noches'; };
const SUGGEST = [
  ['Revisar mi correo', 'Revisa mis correos no leÃ­dos, resume los importantes y extrae confirmaciones y facturas.'],
  ['Crear una presentaciÃ³n', 'Quiero crear una presentaciÃ³n sobre '],
  ['Hoja de Excel', 'Crea una hoja de Excel con un presupuesto mensual con fÃ³rmulas de totales.'],
  ['Rutina mensual', 'Programa una rutina el dÃ­a 1 de cada mes a las 9:00 para auditar mis suscripciones revisando mi correo.']
];
async function viewChat() {
  main.innerHTML = `<div class="chat-scroll" id="scroll"><div class="chat-col" id="msgs"></div></div>
  <div class="composer-wrap"><div class="composer">
    <div class="pending" id="pending"></div>
    <textarea id="input" rows="1" placeholder="PÃ­deme lo que necesites: correos, agenda, documentos, presentaciones, Excelâ€¦"></textarea>
    <div class="cbar"><button class="icon-btn" id="attach" title="Adjuntar archivo de texto">${ICON.clip}</button>
      <select class="model-pick" id="prov"><option value="gemini">Gemini</option><option value="deepseek">DeepSeek</option></select>
      <button class="icon-btn send" id="send" title="Enviar">${ICON.send}</button></div>
  </div></div>`;
  const s = state.settings = await spark.getSettings();
  $('#prov').value = s.provider;
  $('#prov').onchange = async () => { await spark.setSettings({ provider: $('#prov').value }); state.settings.provider = $('#prov').value; };
  const input = $('#input');
  input.oninput = () => { input.style.height = 'auto'; input.style.height = Math.min(input.scrollHeight, 200) + 'px'; };
  input.onkeydown = (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); sendMsg(); } };
  $('#send').onclick = sendMsg;
  $('#attach').onclick = async () => { state.pending.push(...await spark.attach()); renderPending(); };
  input.addEventListener('paste', () => { });
  renderPending(); await renderMsgs(); refreshRecent(); input.focus();
}
function renderPending() {
  const p = $('#pending'); if (!p) return;
  p.innerHTML = state.pending.map((a, i) => `<span>${esc(a.name)} <a href="#" data-rm="${i}" style="text-decoration:none">âœ•</a></span>`).join('');
  p.onclick = (e) => { const r = e.target.closest('[data-rm]'); if (r) { e.preventDefault(); state.pending.splice(+r.dataset.rm, 1); renderPending(); } };
}
async function renderMsgs() {
  const box = $('#msgs'); if (!box) return;
  const chat = state.chatId ? await spark.chat(state.chatId) : null;
  if (!chat || !chat.messages.length) {
    box.innerHTML = `<div class="hero"><h1>${greeting()}, ${esc(state.settings?.userName || '')}</h1><p>Â¿QuÃ© hacemos hoy? Trabajo con tu correo, agenda y archivos de Microsoft 365.</p>
    <div class="chips">${SUGGEST.map((s, i) => `<div class="chip" data-s="${i}"><b>${s[0]}</b><small>${esc(s[1].slice(0, 70))}${s[1].length > 70 ? 'â€¦' : ''}</small></div>`).join('')}</div></div>`;
    box.onclick = (e) => { const c = e.target.closest('[data-s]'); if (c) { $('#input').value = SUGGEST[c.dataset.s][1]; $('#input').focus(); } };
    return;
  }
  let html = ''; let tools = [];
  const flush = () => { if (tools.length) { html += `<div class="msg ai"><div class="av" style="opacity:0"></div><div class="tools">${tools.map(t => `<span class="tool-chip">âš™ ${esc(t)}</span>`).join('')}</div></div>`; tools = []; } };
  for (const m of chat.messages) {
    if (m.role === 'user') { flush(); html += `<div class="msg user"><div class="bubble">${esc(m.display ?? m.content).replace(/\n/g, '<br>')}${m.attachments?.length ? `<div class="att">ðŸ“Ž ${m.attachments.map(esc).join(', ')}</div>` : ''}</div></div>`; }
    else if (m.role === 'assistant') {
      for (const c of m.tool_calls || []) tools.push(c.name.replace(/_/g, ' '));
      if (m.content) { flush(); html += `<div class="msg ai"><div class="av"></div><div class="bubble">${md(m.content)}</div></div>`; }
    }
  }
  flush();
  if (state.busy.has(state.chatId)) html += `<div class="msg ai"><div class="av"></div><div class="typing"><i></i><i></i><i></i><span id="live" style="margin-left:6px">${esc(state.tools[state.chatId] || 'Pensandoâ€¦')}</span></div></div>`;
  box.innerHTML = html; box.onclick = null;
  const sc = $('#scroll'); sc.scrollTop = sc.scrollHeight;
}
async function sendMsg() {
  const input = $('#input'); const text = input.value.trim();
  if ((!text && !state.pending.length) || state.busy.has(state.chatId)) return;
  const attachments = state.pending; state.pending = []; input.value = ''; input.style.height = 'auto'; renderPending();
  // optimistic UI
  if (!state.chatId) { const box = $('#msgs'); box.innerHTML = ''; }
  const box = $('#msgs');
  if (box.querySelector('.hero')) box.innerHTML = '';
  box.insertAdjacentHTML('beforeend', `<div class="msg user"><div class="bubble">${esc(text).replace(/\n/g, '<br>')}</div></div><div class="msg ai"><div class="av"></div><div class="typing"><i></i><i></i><i></i></div></div>`);
  $('#scroll').scrollTop = 1e9;
  const startChat = state.chatId;
  const r = await spark.send({ chatId: state.chatId, text: text || '(adjuntos)', attachments });
  if (r.chatId && !startChat && state.view === 'chat' && !state.chatId) state.chatId = r.chatId;
  refreshRecent();
}
spark.on('chat:event', async (e) => {
  if (e.type === 'start') { state.busy.add(e.chatId); if (!state.chatId) state.chatId = e.chatId; }
  if (e.type === 'tool') { state.tools[e.chatId] = e.label + 'â€¦'; const l = $('#live'); if (l && e.chatId === state.chatId) l.textContent = e.label + 'â€¦'; return; }
  if (e.type === 'done') { state.busy.delete(e.chatId); delete state.tools[e.chatId]; }
  if (state.view === 'chat' && e.chatId === state.chatId) { await renderMsgs(); refreshRecent(); }
});

// ---------- files ----------
const KIND = { document: ['W', 'Documento'], presentation: ['P', 'PresentaciÃ³n'], spreadsheet: ['X', 'Excel'] };
async function viewFiles() {
  const files = await spark.files();
  const working = files.filter(f => f.status === 'working').length;
  const b = $('#filesBadge'); b.textContent = working; b.classList.toggle('hidden', !working);
  if (state.view !== 'files') return;
  main.innerHTML = `<div class="page"><h1>Archivos</h1><p class="sub">Lo que Spark genera en segundo plano aparece aquÃ­. Se guardan en OneDrive, o en el Escritorio si lo pides.</p>
  <div class="list">${files.length ? files.map(f => `<div class="card fi"><div class="ficon k-${f.kind}">${KIND[f.kind][0]}</div>
    <div class="fmeta"><b>${esc(f.name)}</b><small>${KIND[f.kind][1]} Â· ${f.location} Â· ${new Date(f.createdAt).toLocaleString()}</small>${f.error ? `<small style="color:#d13438;display:block">${esc(f.error)}</small>` : ''}</div>
    <span class="status st-${f.status}">${f.status === 'working' ? '<span class="spin"></span>Generando' : f.status === 'done' ? 'Listo' : 'Error'}</span>
    ${f.status === 'done' ? `<button class="btn sm primary" data-open="${esc(f.path)}">Abrir</button><button class="btn sm" data-reveal="${esc(f.path)}">Mostrar carpeta</button>` : ''}
    <button class="btn sm danger" data-rm="${f.id}">Quitar</button></div>`).join('') : '<div class="empty">AÃºn no hay archivos. PÃ­dele a Spark un documento, presentaciÃ³n o Excel.</div>'}</div></div>`;
  main.onclick = async (e) => {
    const t = e.target.closest('button'); if (!t) return;
    if (t.dataset.open) spark.openFile(t.dataset.open); if (t.dataset.reveal) spark.revealFile(t.dataset.reveal);
    if (t.dataset.rm) { await spark.removeFile(t.dataset.rm); viewFiles(); }
  };
}
spark.on('files:update', () => viewFiles());

// ---------- routines ----------
const DAYS = ['Domingo', 'Lunes', 'Martes', 'MiÃ©rcoles', 'Jueves', 'Viernes', 'SÃ¡bado'];
const when = (t) => ({ daily: `Todos los dÃ­as ${t.time}`, weekly: `Cada ${DAYS[t.weekday ?? 1].toLowerCase()} ${t.time}`, monthly: `DÃ­a ${t.day_of_month || 1} de cada mes ${t.time}`, on_app_start: 'Al abrir Spark' }[t.frequency]);
async function viewRoutines() {
  const tasks = await spark.tasks();
  if (state.view !== 'routines') return;
  main.innerHTML = `<div class="page"><div class="row" style="justify-content:space-between"><div><h1>Rutinas</h1><p class="sub">Tareas recurrentes que Spark ejecuta solo (la app debe estar abierta; si estaba cerrada, se ejecutan al abrirla). TambiÃ©n puedes pedirlas por chat.</p></div><button class="btn primary" id="addT">Nueva rutina</button></div>
  <div class="list">${tasks.length ? tasks.map(t => `<div class="card"><div class="tl-head"><div><h3>${esc(t.name)}</h3><span class="pill">ðŸ•’ ${when(t)}</span>${t.lastRun ? `<span class="pill">Ãšltima: ${new Date(t.lastRun).toLocaleString()}</span>` : ''}${t.running ? '<span class="pill"><span class="spin"></span>Ejecutando</span>' : ''}</div>
    <label class="switch"><input type="checkbox" data-en="${t.id}" ${t.enabled ? 'checked' : ''}><span></span></label></div>
    <div class="hint">${esc(t.prompt)}</div>${t.lastResult ? `<div class="result">${esc(t.lastResult)}</div>` : ''}
    <div class="row" style="margin-top:12px"><button class="btn sm" data-run="${t.id}">Ejecutar ahora</button><button class="btn sm" data-edit="${t.id}">Editar</button><button class="btn sm danger" data-del="${t.id}">Eliminar</button></div></div>`).join('') : '<div class="empty">No hay rutinas. Ej: â€œAudita mis suscripciones el dÃ­a 1 de cada mesâ€.</div>'}</div></div>`;
  $('#addT').onclick = () => taskModal();
  main.onclick = async (e) => {
    const t = e.target.closest('button'); if (!t) return;
    if (t.dataset.run) { await spark.runTask(t.dataset.run); toast('Rutina en ejecuciÃ³n'); setTimeout(viewRoutines, 300); }
    if (t.dataset.del && confirm('Â¿Eliminar rutina?')) { await spark.deleteTask(t.dataset.del); viewRoutines(); }
    if (t.dataset.edit) taskModal(tasks.find(x => x.id === t.dataset.edit));
  };
  main.onchange = async (e) => { const c = e.target.dataset.en; if (c) await spark.saveTask({ id: c, enabled: e.target.checked }); };
}
spark.on('tasks:update', () => { if (state.view === 'routines') viewRoutines(); });
function modal(html) { const m = document.createElement('div'); m.className = 'modal-bg'; m.innerHTML = `<div class="card modal">${html}</div>`; document.body.appendChild(m); m.onclick = (e) => { if (e.target === m) m.remove(); }; return m; }
function taskModal(t = {}) {
  const m = modal(`<h2>${t.id ? 'Editar' : 'Nueva'} rutina</h2>
  <label class="l">Nombre</label><input type="text" id="tn" value="${esc(t.name || '')}">
  <label class="l">InstrucciÃ³n</label><textarea class="f" id="tp" rows="4" placeholder="QuÃ© debe hacer Spark">${esc(t.prompt || '')}</textarea>
  <label class="l">Frecuencia / disparador</label><select id="tf"><option value="daily">Diaria</option><option value="weekly">Semanal</option><option value="monthly">Mensual</option><option value="on_app_start">Al abrir Spark</option></select>
  <div class="row" id="tw"><div style="flex:1"><label class="l">DÃ­a de la semana</label><select id="td">${DAYS.map((d, i) => `<option value="${i}">${d}</option>`).join('')}</select></div>
  <div style="flex:1"><label class="l">DÃ­a del mes</label><input type="number" id="tm" min="1" max="31" value="${t.day_of_month || 1}"></div>
  <div style="flex:1"><label class="l">Hora</label><input type="time" id="tt" value="${t.time || '09:00'}"></div></div>
  <div class="row" style="margin-top:20px;justify-content:flex-end"><button class="btn" id="c">Cancelar</button><button class="btn primary" id="s">Guardar</button></div>`);
  $('#tf', m).value = t.frequency || 'monthly'; $('#td', m).value = t.weekday ?? 5;
  const upd = () => { const f = $('#tf', m).value; $('#td', m).parentElement.style.display = f === 'weekly' ? '' : 'none'; $('#tm', m).parentElement.style.display = f === 'monthly' ? '' : 'none'; $('#tt', m).parentElement.style.display = f === 'on_app_start' ? 'none' : ''; };
  $('#tf', m).onchange = upd; upd();
  $('#c', m).onclick = () => m.remove();
  $('#s', m).onclick = async () => {
    const name = $('#tn', m).value.trim(), prompt = $('#tp', m).value.trim(); if (!name || !prompt) return toast('Completa nombre e instrucciÃ³n');
    await spark.saveTask({ id: t.id, name, prompt, frequency: $('#tf', m).value, weekday: +$('#td', m).value, day_of_month: +$('#tm', m).value, time: $('#tt', m).value || '09:00' });
    m.remove(); viewRoutines();
  };
}

// ---------- skills ----------
async function viewSkills() {
  const skills = await spark.skills();
  main.innerHTML = `<div class="page"><div class="row" style="justify-content:space-between"><div><h1>Skills</h1><p class="sub">Instrucciones o estilos reutilizables (tu forma de redactar correos, una plantilla visualâ€¦). Se aplican solos cuando corresponde. TambiÃ©n dile en el chat: â€œguarda esto como skillâ€.</p></div><button class="btn primary" id="addS">Nueva skill</button></div>
  <div class="grid">${skills.length ? skills.map(s => `<div class="card"><div class="tl-head"><h3>âœ¨ ${esc(s.name)}</h3><label class="switch"><input type="checkbox" data-en="${s.id}" ${s.enabled !== false ? 'checked' : ''}><span></span></label></div>
  ${s.description ? `<div class="hint">${esc(s.description)}</div>` : ''}<div class="result" style="max-height:110px">${esc(s.instructions)}</div>
  <div class="row" style="margin-top:12px"><button class="btn sm" data-edit="${s.id}">Editar</button><button class="btn sm danger" data-del="${s.id}">Eliminar</button></div></div>`).join('') : '<div class="empty" style="grid-column:1/-1">Sin skills todavÃ­a.</div>'}</div></div>`;
  $('#addS').onclick = () => skillModal();
  main.onclick = async (e) => {
    const t = e.target.closest('button'); if (!t) return;
    if (t.dataset.del && confirm('Â¿Eliminar skill?')) { await spark.deleteSkill(t.dataset.del); viewSkills(); }
    if (t.dataset.edit) skillModal(skills.find(x => x.id === t.dataset.edit));
  };
  main.onchange = async (e) => { const c = e.target.dataset.en; if (c) await spark.saveSkill({ id: c, enabled: e.target.checked }); };
}
function skillModal(s = {}) {
  const m = modal(`<h2>${s.id ? 'Editar' : 'Nueva'} skill</h2><label class="l">Nombre</label><input type="text" id="sn" value="${esc(s.name || '')}">
  <label class="l">CuÃ¡ndo aplicarla</label><input type="text" id="sd" value="${esc(s.description || '')}" placeholder="Ej. Al redactar correos">
  <label class="l">Instrucciones</label><textarea class="f" id="si" rows="7" placeholder="Tono, estructura, colores, tipografÃ­asâ€¦">${esc(s.instructions || '')}</textarea>
  <div class="row" style="margin-top:20px;justify-content:flex-end"><button class="btn" id="c">Cancelar</button><button class="btn primary" id="s">Guardar</button></div>`);
  $('#c', m).onclick = () => m.remove();
  $('#s', m).onclick = async () => {
    const name = $('#sn', m).value.trim(), instructions = $('#si', m).value.trim(); if (!name || !instructions) return toast('Completa nombre e instrucciones');
    await spark.saveSkill({ id: s.id, name, description: $('#sd', m).value.trim(), instructions }); m.remove(); viewSkills();
  };
}
spark.on('skills:update', () => { if (state.view === 'skills') viewSkills(); });

// ---------- settings ----------
async function viewSettings() {
  const s = await spark.getSettings();
  const keyBlock = (p, label, has, ph) => `<div class="card" style="margin-bottom:14px"><h3>${label}</h3>
    <label class="l">API key ${has ? '<span class="status st-done">Guardada</span>' : '<span class="status st-error">Falta</span>'}</label>
    <div class="row"><input type="password" id="${p}Key" placeholder="${has ? 'â€¢â€¢â€¢â€¢â€¢â€¢â€¢â€¢ (dÃ©jalo vacÃ­o para conservarla)' : ph}" autocomplete="off">${has ? `<button class="btn sm danger" id="${p}Clear">Quitar</button>` : ''}</div>
    ${p === 'deepseek' ? `<label class="l">URL base</label><input type="text" id="deepseekBase" value="${esc(s.deepseekBase)}">` : ''}
    <label class="l">Modelo</label><div class="row"><input type="text" id="${p}Model" list="${p}List" value="${esc(s[p + 'Model'])}"><datalist id="${p}List"></datalist><button class="btn sm" id="${p}Load">Cargar modelos</button></div>
    <div class="hint" id="${p}Msg">Escribe el nombre del modelo mÃ¡s reciente o usa â€œCargar modelosâ€ para listar los disponibles en tu cuenta.</div></div>`;
  main.innerHTML = `<div class="page" style="max-width:760px"><h1>ConfiguraciÃ³n</h1><p class="sub">Las API keys se guardan cifradas con Windows (DPAPI) en este equipo.</p>
  <label class="l" style="margin-top:0">Modelo activo</label><div class="tabs"><button class="tab ${s.provider === 'gemini' ? 'on' : ''}" data-p="gemini">Gemini</button><button class="tab ${s.provider === 'deepseek' ? 'on' : ''}" data-p="deepseek">DeepSeek</button></div>
  ${keyBlock('gemini', 'Google Gemini', s.hasGeminiKey, 'AIzaâ€¦ (Google AI Studio)')}${keyBlock('deepseek', 'DeepSeek', s.hasDeepseekKey, 'sk-â€¦')}
  <div class="card" style="margin-bottom:14px"><h3>General</h3><label class="l">Tu nombre</label><input type="text" id="userName" value="${esc(s.userName)}">
  <div class="row" style="margin-top:14px"><label class="switch"><input type="checkbox" id="startWin" ${s.startWithWindows ? 'checked' : ''}><span></span></label><span>Iniciar con Windows en segundo plano (recomendado: así las rutinas siempre se ejecutan)</span></div>
  <div class="hint" style="margin-top:12px">Carpeta predeterminada de archivos: ${esc(s.oneDrive)}<br>Escritorio: ${esc(s.desktop)}</div></div>
  <button class="btn primary" id="save">Guardar cambios</button></div>`;
  let provider = s.provider;
  main.onclick = async (e) => {
    const tab = e.target.closest('.tab'); if (tab) { provider = tab.dataset.p; document.querySelectorAll('.tab').forEach(t => t.classList.toggle('on', t === tab)); }
    for (const p of ['gemini', 'deepseek']) {
      if (e.target.id === p + 'Load') {
        await collect(false); const m = $('#' + p + 'Msg'); m.textContent = 'Consultandoâ€¦';
        const r = await spark.listModels(p);
        if (r.ok) { $('#' + p + 'List').innerHTML = r.models.map(x => `<option value="${esc(x)}">`).join(''); m.textContent = `${r.models.length} modelos disponibles: ${r.models.slice(0, 8).join(', ')}${r.models.length > 8 ? 'â€¦' : ''} (haz clic en el campo para elegir)`; }
        else m.textContent = 'âš ï¸ ' + r.error;
      }
      if (e.target.id === p + 'Clear' && confirm('Â¿Quitar la API key?')) { await spark.setSettings({ [p === 'gemini' ? 'clearGemini' : 'clearDeepseek']: true }); viewSettings(); }
    }
    if (e.target.id === 'save') { await collect(true); toast('ConfiguraciÃ³n guardada'); viewSettings(); }
  };
  async function collect() {
    await spark.setSettings({ provider, geminiKey: $('#geminiKey').value.trim(), deepseekKey: $('#deepseekKey').value.trim(), geminiModel: $('#geminiModel').value.trim(), deepseekModel: $('#deepseekModel').value.trim(), deepseekBase: $('#deepseekBase').value.trim() || 'https://api.deepseek.com', userName: $('#userName').value.trim(), startWithWindows: $('#startWin').checked });
    $('#geminiKey').value = ''; $('#deepseekKey').value = '';
  }
}

(async () => { state.settings = await spark.getSettings(); show('chat'); viewFiles.call && spark.files().then(f => { const w = f.filter(x => x.status === 'working').length; const b = $('#filesBadge'); b.textContent = w; b.classList.toggle('hidden', !w); }); })();
spark.on('nav:newchat', () => { state.chatId = null; state.pending = []; show('chat'); });

