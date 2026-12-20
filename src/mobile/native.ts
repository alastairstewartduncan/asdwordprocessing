// The Android side of the app (android/app/src/main/java/.../AsdNativePlugin.java).
import { registerPlugin, type PluginListenerHandle } from "@capacitor/core";

export interface NativeFile {
  uri?: string;
  name?: string;
  mimeType?: string;
  /** Base64. */
  data?: string;
}

export interface AsdNativePlugin {
  takeLaunchUri(): Promise<{ uri?: string | null }>;
  openDocument(opts: { mimeTypes?: string[] }): Promise<NativeFile>;
  readDocument(opts: { uri: string }): Promise<NativeFile>;
  createDocument(opts: { name: string; mimeType: string; data: string }): Promise<{ uri?: string; name?: string }>;
  writeDocument(opts: { uri: string; data: string }): Promise<{ uri: string; name: string }>;
  share(opts: { name: string; mimeType: string; data: string }): Promise<void>;
  openExternal(opts: { url: string }): Promise<void>;
  minimize(): Promise<void>;
  print(opts: { name: string; size: string; orientation: string }): Promise<void>;
  httpStart(opts: { id: string; url: string; method: string; headers: Record<string, string>; body?: string; timeout?: number }): Promise<{ status: number; headers: Record<string, string> }>;
  httpCancel(opts: { id: string }): Promise<void>;
  addListener(event: "httpChunk", cb: (e: { id: string; data: string }) => void): Promise<PluginListenerHandle>;
  addListener(event: "httpEnd", cb: (e: { id: string; error?: string }) => void): Promise<PluginListenerHandle>;
  addListener(event: "openUri", cb: (e: { uri: string }) => void): Promise<PluginListenerHandle>;
  addListener(event: "backButton", cb: () => void): Promise<PluginListenerHandle>;
}

// In a web browser (and in tests) a stand-in does the same jobs with web features.
export const Native = registerPlugin<AsdNativePlugin>("AsdNative", {
  web: () => import("./native-web").then((m) => new m.AsdNativeWeb()),
});
