/**
 * AccessWebview JavaScript Bridge (ES Module)
 *
 * Wraps `window.chrome.webview.hostObjects.<name>`, `hostObjects.sync.<name>`,
 * and `window.chrome.webview.postMessage` / `message` events behind a concise
 * Proxy API with automatic JSON parsing, VBA error-envelope throwing, and
 * browser dev-mode mocking.
 *
 * Inside Access WebView2, `clsWv2Host` / `Wv2Pane.View_InstallJsBridge`
 * automatically injects `window.vba` before any page script executes, so
 * importing this module is optional. Importing it gives you:
 *   - Explicit ES module imports + IDE autocomplete (`import { vba } from './access-webview.js'`)
 *   - Identical API + `vba.mock(...)` fallback when opening the SPA directly in Chrome/Edge
 */

const globalObj = typeof window !== 'undefined' ? window : globalThis;

/**
 * Error thrown when a VBA host method fails or returns a JSON error envelope
 * (`{ "error": "..." }` or `{ "ok": false, "error": "..." }`).
 */
export const VbaBridgeError =
  globalObj.VbaBridgeError ||
  class VbaBridgeError extends Error {
    /**
     * @param {string} message
     * @param {{ cause?: unknown, method?: string, payload?: unknown }} [options]
     */
    constructor(message, options) {
      super(message, options);
      this.name = 'VbaBridgeError';
      if (options && options.method) this.method = options.method;
      if (options && 'payload' in options) this.payload = options.payload;
    }
  };
if (!globalObj.VbaBridgeError) {
  globalObj.VbaBridgeError = VbaBridgeError;
}

function tryParseJson(val) {
  if (typeof val !== 'string') return val;
  const trimmed = val.trim();
  if (!trimmed || (trimmed[0] !== '{' && trimmed[0] !== '[')) return val;
  try {
    return JSON.parse(trimmed);
  } catch {
    return val;
  }
}

function unwrapResponse(method, val) {
  const parsed = tryParseJson(val);
  if (
    parsed &&
    typeof parsed === 'object' &&
    !Array.isArray(parsed) &&
    typeof parsed.error === 'string' &&
    parsed.error.length > 0 &&
    (parsed.ok === false || Object.keys(parsed).length === 1)
  ) {
    throw new VbaBridgeError(parsed.error, { method, payload: parsed });
  }
  return parsed;
}

/**
 * Create (or attach to) a simplified Access WebView2 bridge for `hostName`.
 *
 * @param {string} [hostName='vba'] Host object name registered via `View_AddHostObjectToScript`.
 * @returns {any}
 */
export function createVbaBridge(hostName = 'vba') {
  if (typeof globalObj.__wv2CreateBridge === 'function') {
    if (globalObj[hostName] && globalObj[hostName].hostName === hostName) {
      return globalObj[hostName];
    }
    return globalObj.__wv2CreateBridge(hostName);
  }

  const mocks = Object.create(null);
  let mockPost = null;
  const msgListeners = new Set();
  let nativeWired = false;

  const getWebView = () => globalObj.chrome?.webview ?? null;
  const getAsyncHost = () => getWebView()?.hostObjects?.[hostName] ?? null;
  const getSyncHost = () => getWebView()?.hostObjects?.sync?.[hostName] ?? null;
  const isAccess = () => Boolean(getAsyncHost());

  function dispatchIncoming(rawData, rawEvent) {
    const data = tryParseJson(rawData);
    for (const fn of Array.from(msgListeners)) {
      try {
        fn(data, rawEvent);
      } catch (err) {
        console.error('[vba.onMessage]', err);
      }
    }
  }

  function ensureNativeListener() {
    if (nativeWired) return;
    const wv = getWebView();
    if (!wv || typeof wv.addEventListener !== 'function') return;
    nativeWired = true;
    wv.addEventListener('message', (ev) => dispatchIncoming(ev.data, ev));
  }

  function post(payload) {
    const msg = typeof payload === 'string' ? payload : JSON.stringify(payload);
    const wv = getWebView();
    if (wv && typeof wv.postMessage === 'function') {
      wv.postMessage(msg);
      return;
    }
    if (typeof mockPost === 'function') {
      mockPost(tryParseJson(msg), msg);
      return;
    }
    console.info(`[${hostName}.post mock]`, payload);
  }

  function onMessage(fn) {
    ensureNativeListener();
    msgListeners.add(fn);
    return () => {
      msgListeners.delete(fn);
    };
  }

  function on(eventType, fn) {
    return onMessage((data, ev) => {
      if (data && typeof data === 'object' && (data.type === eventType || data.event === eventType)) {
        fn(data, ev);
      }
    });
  }

  function once(eventType, fn) {
    const off = on(eventType, (data, ev) => {
      off();
      fn(data, ev);
    });
    return off;
  }

  function mock(handlers) {
    if (!handlers || typeof handlers !== 'object') return;
    for (const key of Object.keys(handlers)) {
      if (key === '$onPost') {
        mockPost = handlers[key];
      } else {
        mocks[key] = handlers[key];
      }
    }
  }

  function resetMocks() {
    for (const key of Object.keys(mocks)) delete mocks[key];
    mockPost = null;
  }

  function emit(payload) {
    dispatchIncoming(payload, { data: payload, synthetic: true });
  }

  function invokeMockSync(prop, args, isRaw) {
    if (!(prop in mocks)) {
      throw new VbaBridgeError(
        `Access WebView2 host "${hostName}" is unavailable. Register a mock via ${hostName}.mock({ ${prop}: ... }).`,
        { method: prop },
      );
    }
    const handler = mocks[prop];
    const res = typeof handler === 'function' ? handler(...args) : handler;
    if (isRaw) return typeof res === 'string' ? res : JSON.stringify(res);
    return unwrapResponse(prop, res);
  }

  function makeInvoker(isSync, isRaw, extras) {
    return new Proxy(Object.create(null), {
      get(_, prop) {
        if (
          typeof prop === 'symbol' ||
          prop === 'then' ||
          prop === 'toJSON' ||
          prop === 'valueOf' ||
          prop === 'toString'
        ) {
          return undefined;
        }
        if (extras && Object.hasOwn(extras, prop)) {
          const desc = Object.getOwnPropertyDescriptor(extras, prop);
          return desc?.get ? desc.get() : extras[prop];
        }

        if (isSync) {
          return (...args) => {
            const host = getSyncHost();
            if (!host) return invokeMockSync(prop, args, isRaw);
            let res;
            try {
              res = host[prop](...args);
            } catch (err) {
              throw new VbaBridgeError(`VBA sync call ${prop} failed: ${err?.message ?? err}`, {
                cause: err,
                method: prop,
              });
            }
            return isRaw ? res : unwrapResponse(prop, res);
          };
        }

        return async (...args) => {
          const host = getAsyncHost();
          if (!host) {
            if (!(prop in mocks)) {
              throw new VbaBridgeError(
                `Access WebView2 host "${hostName}" is unavailable. Register a mock via ${hostName}.mock({ ${prop}: ... }).`,
                { method: prop },
              );
            }
            const handler = mocks[prop];
            const res = typeof handler === 'function' ? await handler(...args) : handler;
            if (isRaw) return typeof res === 'string' ? res : JSON.stringify(res);
            return unwrapResponse(prop, res);
          }
          let res;
          try {
            res = await host[prop](...args);
          } catch (err) {
            throw new VbaBridgeError(`VBA call ${prop} failed: ${err?.message ?? err}`, {
              cause: err,
              method: prop,
            });
          }
          return isRaw ? res : unwrapResponse(prop, res);
        };
      },
    });
  }

  const syncRaw = makeInvoker(true, true, null);
  const syncProxy = makeInvoker(true, false, { raw: syncRaw });
  const asyncRaw = makeInvoker(false, true, null);
  const extras = {
    raw: asyncRaw,
    sync: syncProxy,
    post,
    onMessage,
    on,
    once,
    mock,
    resetMocks,
    emit,
    hostName,
    Error: VbaBridgeError,
  };
  Object.defineProperty(extras, 'isAccess', { get: isAccess, enumerable: true });

  return makeInvoker(false, false, extras);
}

/**
 * Default bridge instance bound to `hostObjects.vba` (reuses the auto-injected
 * `window.vba` when running inside Access WebView2).
 */
export const vba = globalObj.vba ?? createVbaBridge('vba');
if (!globalObj.vba) {
  globalObj.vba = vba;
}

export default vba;
