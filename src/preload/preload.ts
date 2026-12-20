import { contextBridge, ipcRenderer, webUtils, type IpcRendererEvent } from "electron";
import type { AiEvent, Api, MenuCommand } from "../shared/types";

function listen<T>(channel: string, cb: (v: T) => void) {
  const handler = (_e: IpcRendererEvent, v: T) => cb(v);
  ipcRenderer.on(channel, handler);
  return () => {
    ipcRenderer.removeListener(channel, handler);
  };
}

const api: Api = {
  platform: process.platform,
  openFile: (path) => ipcRenderer.invoke("file:open", path),
  saveFile: (req) => ipcRenderer.invoke("file:save", req),
  exportPdf: (req) => ipcRenderer.invoke("file:exportPdf", req),
  print: (page) => ipcRenderer.invoke("file:print", page),
  pickImage: () => ipcRenderer.invoke("file:pickImage"),
  getSettings: () => ipcRenderer.invoke("settings:get"),
  setSettings: (patch) => ipcRenderer.invoke("settings:set", patch),
  setApiKey: (key) => ipcRenderer.invoke("settings:setApiKey", key),
  listOllamaModels: (url) => ipcRenderer.invoke("ai:ollamaModels", url),
  aiStart: (req) => ipcRenderer.send("ai:start", req),
  aiCancel: (id) => ipcRenderer.send("ai:cancel", id),
  onAiEvent: (cb) => listen<AiEvent>("ai:event", cb),
  onMenu: (cb) => listen<MenuCommand>("menu", cb),
  onOpenPath: (cb) => listen<string>("open-path", cb),
  setDirty: (dirty, title) => ipcRenderer.send("doc:dirty", dirty, title),
  confirmDiscard: () => ipcRenderer.invoke("doc:confirmDiscard"),
  addRecent: (path) => ipcRenderer.invoke("doc:addRecent", path),
  getRecent: () => ipcRenderer.invoke("doc:getRecent"),
  pickDataFile: () => ipcRenderer.invoke("file:pickData"),
  writeRecovery: (json) => ipcRenderer.invoke("recovery:write", json),
  readRecovery: () => ipcRenderer.invoke("recovery:read"),
  addVersion: (key, json) => ipcRenderer.invoke("versions:add", key, json),
  listVersions: (key) => ipcRenderer.invoke("versions:list", key),
  getVersion: (key, id) => ipcRenderer.invoke("versions:get", key, id),
  toggleFullscreen: () => ipcRenderer.send("win:fullscreen"),
  pathForFile: (file) => webUtils.getPathForFile(file),
  closeWindow: () => ipcRenderer.send("win:close"),
  openExternal: (url) => ipcRenderer.send("shell:openExternal", url),
};

contextBridge.exposeInMainWorld("api", api);
