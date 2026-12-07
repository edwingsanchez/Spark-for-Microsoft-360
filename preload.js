const { contextBridge, ipcRenderer } = require('electron');
const inv = (c) => (...a) => ipcRenderer.invoke(c, ...a);
contextBridge.exposeInMainWorld('spark', {
  getSettings: inv('settings:get'), setSettings: inv('settings:set'), listModels: inv('models:list'),
  chats: inv('chat:list'), chat: inv('chat:get'), deleteChat: inv('chat:delete'), send: inv('chat:send'),
  files: inv('files:list'), openFile: inv('files:open'), revealFile: inv('files:reveal'), removeFile: inv('files:remove'),
  tasks: inv('tasks:list'), saveTask: inv('tasks:save'), deleteTask: inv('tasks:delete'), runTask: inv('tasks:run'),
  skills: inv('skills:list'), saveSkill: inv('skills:save'), deleteSkill: inv('skills:delete'),
  attach: inv('dialog:attach'),
  on: (ch, cb) => ipcRenderer.on(ch, (_, d) => cb(d))
});
