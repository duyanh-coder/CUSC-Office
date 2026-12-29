// Native Windows Desktop Bridge (WebView2 PostMessage IPC)
// Eliminates HTTP server / browser download bars when running inside CUSC-OFFICE.exe

interface WebView2Host {
  postMessage: (msg: string) => void;
  addEventListener: (type: 'message', listener: (ev: { data: unknown }) => void) => void;
  removeEventListener: (type: 'message', listener: (ev: { data: unknown }) => void) => void;
}

declare global {
  interface Window {
    chrome?: {
      webview?: WebView2Host;
    };
  }
}

export function isNativeDesktop(): boolean {
  return Boolean(window.chrome?.webview);
}

function requestNative<T = Record<string, unknown>>(action: string, payload: Record<string, unknown> = {}): Promise<T> {
  return new Promise((resolve, reject) => {
    const wv = window.chrome?.webview;
    if (!wv) {
      reject(new Error('Not running inside CUSC-OFFICE native shell'));
      return;
    }
    const reqId = `req_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const handler = (ev: { data: unknown }) => {
      try {
        const msg = typeof ev.data === 'string' ? JSON.parse(ev.data) : (ev.data as Record<string, unknown>);
        if (msg && msg.reqId === reqId) {
          wv.removeEventListener('message', handler);
          if (msg.error) reject(new Error(String(msg.error)));
          else resolve(msg as T);
        }
      } catch {
        // ignore unrelated messages
      }
    };
    wv.addEventListener('message', handler);
    wv.postMessage(JSON.stringify({ reqId, action, ...payload }));
  });
}

export async function nativeOpenFile(filter: string): Promise<{ name: string; path: string; base64: string } | null> {
  const res = await requestNative<{ cancelled?: boolean; name?: string; path?: string; base64?: string }>('openFile', { filter });
  if (res.cancelled || !res.base64 || !res.name) return null;
  return { name: res.name, path: res.path || res.name, base64: res.base64 };
}

export async function nativeSaveFile(defaultName: string, base64: string, currentPath?: string): Promise<string | null> {
  const res = await requestNative<{ cancelled?: boolean; path?: string }>('saveFile', {
    defaultName,
    base64,
    currentPath: currentPath || '',
  });
  return res.cancelled ? null : res.path || defaultName;
}

export async function nativeExportPdf(defaultName: string, orientation: 'portrait' | 'landscape'): Promise<string | null> {
  const res = await requestNative<{ cancelled?: boolean; path?: string }>('exportPdf', {
    defaultName,
    orientation,
  });
  return res.cancelled ? null : res.path || defaultName;
}

export async function nativePrintSystem(): Promise<void> {
  await requestNative('printSystem');
}

export async function nativeGetPrinters(): Promise<{ printers: string[]; defaultPrinter: string }> {
  const res = await requestNative<{ printers?: string[]; defaultPrinter?: string }>('getPrinters');
  return { printers: res.printers || [], defaultPrinter: res.defaultPrinter || '' };
}

export interface NativePrintSettingsPayload {
  printerName?: string;
  orientation: 'portrait' | 'landscape';
  paperSize: 'A4' | 'A3' | 'Letter' | 'Legal';
  marginTop: number;
  marginBottom: number;
  marginLeft: number;
  marginRight: number;
  scaleFactor: number;
  headerText?: string;
  footerText?: string;
}

export async function nativePrintWithSettings(settings: NativePrintSettingsPayload): Promise<string> {
  const res = await requestNative<{ status?: string; error?: string }>('printWithSettings', settings as unknown as Record<string, unknown>);
  if (res.error) throw new Error(res.error);
  return res.status || 'Succeeded';
}

export function nativeWindowAction(action: 'minimize' | 'maximize' | 'close' | 'drag'): void {
  const wv = window.chrome?.webview;
  if (!wv) return;
  wv.postMessage(JSON.stringify({ reqId: '', action: 'window_' + action }));
}

export function onNativeWindowState(cb: (maximized: boolean) => void): () => void {
  const wv = window.chrome?.webview;
  if (!wv) return () => {};
  const handler = (ev: { data: unknown }) => {
    try {
      const msg = typeof ev.data === 'string' ? JSON.parse(ev.data) : (ev.data as Record<string, unknown>);
      if (msg && msg.action === 'window_state') {
        cb(Boolean(msg.maximized));
      }
    } catch {
      // ignore
    }
  };
  wv.addEventListener('message', handler);
  return () => wv.removeEventListener('message', handler);
}
