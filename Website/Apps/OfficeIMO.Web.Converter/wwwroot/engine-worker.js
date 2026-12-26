// Hosts the OfficeIMO .NET engine off the page's main thread.
// Request:  { id, type, ...args }      Response: { id, ok, value | error }      Progress: { type: "progress", bytes }
// Types: prepare {kind, assemblies}, stage {slot, bytes, name}, clear, run {kind, target, action, options},
//        artifact {index}, probe {slot}, pages {source, index}, render {source, index, page, size}.
import { dotnet } from "./_framework/dotnet.js";

let runtime = null;
let engine = null;
let booting = null;
let downloaded = 0;
const loaded = new Set();
const prefetched = new Map(); // fingerprinted asset name -> Promise<Response>
let wanted = new Set();       // logical assembly names the current tool needs ("OfficeIMO.Word.wasm")
let lazyAssets = [];

const post = (message, transfer) => self.postMessage(message, transfer || []);

// .NET exits without settling create() when a startup download fails, so the downloads report the failure themselves.
let failStart;
const startFailed = new Promise((_, reject) => { failStart = reject; });
startFailed.catch(() => {}); // a later download can fail when nobody is waiting for the start

async function download(uri, init) {
  for (let attempt = 1; ; attempt++) {
    let failure;
    try {
      const response = await fetch(uri, init);
      if (response.ok) return response;
      failure = new Error(`${response.status} for ${uri}`);
    } catch (error) { failure = error; }
    if (attempt === 3) { failStart(failure); throw failure; }
    await new Promise(resolve => setTimeout(resolve, attempt * 400));
  }
}

function counted(responsePromise) {
  return responsePromise.then(response => {
    if (!response.body) return response;
    const reader = response.body.getReader();
    const body = new ReadableStream({
      async pull(controller) {
        const { done, value } = await reader.read().catch(error => { failStart(error); throw error; });
        if (done) { controller.close(); return; }
        downloaded += value.byteLength;
        post({ type: "progress", bytes: downloaded });
        controller.enqueue(value);
      },
      cancel(reason) { reader.cancel(reason); }
    });
    return new Response(body, { status: response.status, statusText: response.statusText, headers: response.headers });
  });
}

const fetchAsset = (uri, integrity) => counted(download(uri, integrity ? { integrity, credentials: "omit" } : { credentials: "omit" }));

function prefetchWanted() {
  for (const asset of lazyAssets) {
    const logical = asset.virtualPath || asset.name;
    if (!wanted.has(logical) || loaded.has(logical) || prefetched.has(asset.name)) continue;
    const response = fetchAsset(new URL("./_framework/" + asset.name, import.meta.url).href, asset.integrity || asset.hash);
    prefetched.set(asset.name, response);
    // The loader reports a failure it picked up. One it never reached is dropped, so a later request downloads the file again.
    response.catch(() => { if (prefetched.get(asset.name) === response) prefetched.delete(asset.name); });
  }
}

// The runtime can't start twice in one worker. After a failed start the page replaces the worker.
function boot() {
  booting ??= (async () => {
    const started = performance.now();
    const created = dotnet
      .withModuleConfig({
        onConfigLoaded(config) {
          lazyAssets = config.resources?.lazyAssembly || [];
          prefetchWanted(); // start the tool's engine download alongside the runtime
        }
      })
      .withResourceLoader((type, name, defaultUri, integrity) => {
        if (type === "dotnetjs") return defaultUri;
        const early = prefetched.get(name);
        if (early) { prefetched.delete(name); return early; }
        return fetchAsset(defaultUri, integrity);
      })
      .create();
    runtime = await Promise.race([created, startFailed]);
    const config = runtime.getConfig();
    engine = (await runtime.getAssemblyExports(config.mainAssemblyName)).OfficeIMO.Web.Converter.Engine.EngineExports;
    return { ms: Math.round(performance.now() - started), bytes: downloaded };
  })();
  return booting;
}

async function prepare(kind, assemblies) {
  for (const name of assemblies || []) wanted.add(name);
  if (lazyAssets.length) prefetchWanted();
  await boot();
  const started = performance.now();
  for (const name of assemblies || []) {
    if (loaded.has(name)) continue;
    await runtime.INTERNAL.loadLazyAssembly(name);
    loaded.add(name);
  }
  if (kind) engine.Warmup(kind);
  return { ms: Math.round(performance.now() - started), bytes: downloaded };
}

// JSON rejects lone surrogates in .NET strings. Preserve code units instead of normalizing
// them: the hidden-character inspector must see and selectively remove the original input.
function encodeOptions(options) {
  const encoded = {};
  for (const [key, value] of Object.entries(options || {})) {
    if (key.startsWith("_utf16:")) throw new Error("Reserved engine option name.");
    let unpaired = false;
    if (typeof value === "string") for (let index = 0; index < value.length; index++) {
      const unit = value.charCodeAt(index);
      if (unit >= 0xD800 && unit <= 0xDBFF && index + 1 < value.length && value.charCodeAt(index + 1) >= 0xDC00 && value.charCodeAt(index + 1) <= 0xDFFF) { index++; continue; }
      if (unit >= 0xD800 && unit <= 0xDFFF) { unpaired = true; break; }
    }
    if (!unpaired) { encoded[key] = value; continue; }
    let bytes = "";
    for (let index = 0; index < value.length; index++) {
      const unit = value.charCodeAt(index);
      bytes += String.fromCharCode(unit & 255, unit >>> 8);
    }
    encoded["_utf16:" + key] = btoa(bytes);
  }
  return JSON.stringify(encoded);
}

function decodeResult(json) {
  const result = JSON.parse(json);
  if (result.preview?.textUtf16 != null) {
    const bytes = atob(result.preview.textUtf16);
    if (bytes.length % 2) throw new Error("Incomplete preview code unit.");
    let text = "";
    for (let index = 0; index < bytes.length; index += 2) text += String.fromCharCode(bytes.charCodeAt(index) | (bytes.charCodeAt(index + 1) << 8));
    result.preview.text = text;
    delete result.preview.textUtf16;
  }
  return result;
}

const handlers = {
  prepare: ({ kind, assemblies }) => prepare(kind, assemblies),
  stage: async ({ slot, bytes, name }) => { await boot(); engine.Stage(slot, new Uint8Array(bytes), name); return true; },
  clear: async () => { await boot(); engine.ClearInputs(); return true; },
  run: async ({ kind, target, action, options }) => {
    await boot();
    const optionsJson = encodeOptions(options);
    const call = () => decodeResult(engine.Run(kind, target || "", action, optionsJson));
    let result = call();
    // Some documents need more than the tool preloads (for example Japanese or symbol fonts): load it, then run again.
    if (result.needs && result.needs.length) {
      await prepare(null, result.needs);
      result = call();
    }
    return result;
  },
  artifact: async ({ index }) => { await boot(); return engine.Artifact(index); },
  probe: async ({ slot }) => { await boot(); return JSON.parse(engine.Probe(slot)); },
  pages: async ({ source, index }) => { await boot(); return engine.PageCount(source, index); },
  render: async ({ source, index, page, size }) => {
    // PDF previews may contain unembedded Japanese, Arabic or symbol fonts even when
    // the operation itself only edits PDF structure and never requests conversion fonts.
    await prepare(null, ["OfficeIMO.Web.Fonts.wasm", "OfficeIMO.Web.Fonts.Fallback.wasm"]);
    return engine.RenderPage(source, index, page, size || 1280);
  },
  // WebAssembly memory only grows, so its size is the engine's peak footprint (used by the CI performance budget).
  memory: async () => { await boot(); return runtime.Module && runtime.Module.HEAPU8 ? runtime.Module.HEAPU8.byteLength : 0; }
};

// One call at a time: the .NET session is single-threaded and later calls depend on earlier ones.
let queue = Promise.resolve();
self.onmessage = ({ data }) => {
  const { id, type } = data;
  const handler = handlers[type];
  queue = queue.then(async () => {
    if (!handler) { post({ id, ok: false, error: `Unknown request '${type}'.` }); return; }
    try {
      const value = await handler(data);
      if (value instanceof Uint8Array) post({ id, ok: true, value: value.buffer }, [value.buffer]);
      else post({ id, ok: true, value });
    } catch (error) {
      post({ id, ok: false, error: String(error?.message || error) });
    }
  });
};
