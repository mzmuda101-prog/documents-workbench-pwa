// @ts-check
// Optional EmbeddingGemma 2 runtime. This worker is never created during normal app startup.
// The model and all document text stay in the browser; only model files are fetched from HF.

const MODEL_ID = "onnx-community/embeddinggemma-2-ONNX";
// This is Transformers.js' existing persistent browser cache. Keep it stable independently
// of the PWA shell version, including for users who downloaded the q4 model before this fix.
const MODEL_CACHE_KEY = "transformers-cache";
const MODEL_VARIANTS = {
  q4: { dtype: "q4", cacheKey: MODEL_CACHE_KEY, files: ["model_q4.onnx", "model_q4.onnx_data", "tokenizer.json", "tokenizer_config.json"] },
  // `q8` loads model_quantized.onnx: about twice the weights, but still a practical local option.
  q8: { dtype: "q8", cacheKey: "dwb-embeddinggemma-2-q8-v1", files: ["model_quantized.onnx", "model_quantized.onnx_data", "tokenizer.json", "tokenizer_config.json"] },
};
const DIMENSIONS = new Set([256, 512]);
const QUERY_PREFIX = "task: search result | query: ";

let embedder = null;
let runtime = null;
let textOnlyConfig = null;
let activeVariant = "q4";
let activeDimensions = 256;

function post(type, payload = {}, transfer = []) {
  /** @type {any} */ (self).postMessage({ type, ...payload }, transfer);
}

async function variantIsCached(name) {
  const variant = MODEL_VARIANTS[name] || MODEL_VARIANTS.q4;
  if (!self.caches) return false;
  const cache = await caches.open(variant.cacheKey);
  const requests = await cache.keys();
  return variant.files.every((file) => requests.some((request) => request.url.includes(`/${file}`)));
}

function truncateAndNormalize(values) {
  const out = new Float32Array(activeDimensions);
  let norm = 0;
  for (let i = 0; i < activeDimensions; i++) {
    const v = Number(values[i] || 0);
    out[i] = v;
    norm += v * v;
  }
  norm = Math.sqrt(norm) || 1;
  for (let i = 0; i < activeDimensions; i++) out[i] /= norm;
  return out;
}

// Biblioteka z lib/transformers (documents-workbench-pwa/scripts/vendor-libs.mjs), nie z CDN:
// kod workera nie może się zmienić bez wydania aplikacji (dawniej esm.sh + wasm z jsdelivr,
// bez sprawdzenia treści, z dostępem do IndexedDB aplikacji — audyt bezpieczeństwa 2026-11-06).
const TRANSFORMERS_URL = new URL("../lib/transformers/transformers.min.mjs?v=4.3.1", import.meta.url).href;
const ORT_WASM_PATHS = {
  mjs: new URL("../lib/transformers/ort-wasm-simd-threaded.asyncify.mjs?v=4.3.1", import.meta.url).href,
  wasm: new URL("../lib/transformers/ort-wasm-simd-threaded.asyncify.wasm?v=4.3.1", import.meta.url).href,
};

async function getEmbedder() {
  if (embedder) return embedder;
  if (!navigator.gpu) throw new Error("WebGPU is unavailable");
  // Dynamic import means a load failure is reported back to the panel instead of killing the
  // module worker before it can explain what happened.
  // Loaded only when the feature is used (not precached); onnxruntime-web/webgpu is bundled in.
  runtime ||= import(TRANSFORMERS_URL);
  const { AutoTokenizer, EmbeddingGemma2Model, env, mean_pooling } = await runtime;
  env.backends.onnx.wasm.wasmPaths = { ...ORT_WASM_PATHS };
  if (!textOnlyConfig) {
    // kopia obok wag: model budzony po zejściu w tło ma ruszyć także bez sieci
    const url = `https://huggingface.co/${MODEL_ID}/raw/main/config.json`;
    const cache = await self.caches?.open(MODEL_CACHE_KEY).catch(() => null);
    let response = await fetch(url).catch(() => null);
    if (response?.ok) await cache?.put(url, response.clone()).catch(() => {});
    else response = await cache?.match(url) || response;
    if (!response) throw new Error("Could not load model configuration (offline)");
    if (!response.ok) throw new Error(`Could not load model configuration (${response.status})`);
    textOnlyConfig = await response.json();
    // Transformers.js uses these keys to decide which ONNX sessions to download. Omitting
    // both prevents the 170M vision and 300M audio encoders from ever entering this feature.
    textOnlyConfig.vision_config = null;
    textOnlyConfig.audio_config = null;
  }
  env.allowLocalModels = false;
  // Cache model weights and ONNX Runtime persistently in the browser. Releasing app UI updates
  // must not make a user download the same q4 model again.
  env.useBrowserCache = true;
  env.useWasmCache = true;
  const variant = MODEL_VARIANTS[activeVariant] || MODEL_VARIANTS.q4;
  env.cacheKey = variant.cacheKey;
  // WebGPU avoids a very slow WASM fallback and keeps UI work off the main thread.
  const progress_callback = (event) => {
      if (event.status === "progress") post("progress", { loaded: event.loaded, total: event.total, file: event.file });
      else if (event.status === "initiate" || event.status === "download") post("status", { message: "Pobieranie modelu…" });
    };
  // Do not use the generic pipeline here: it detects the multimodal model and eagerly loads
  // its vision/audio sessions. The text model's forward path accepts token inputs directly.
  const [tokenizer, model] = await Promise.all([
    AutoTokenizer.from_pretrained(MODEL_ID, { progress_callback }),
    EmbeddingGemma2Model.from_pretrained(MODEL_ID, {
      config: textOnlyConfig,
      device: "webgpu",
      dtype: variant.dtype,
      progress_callback,
    }),
  ]);
  embedder = async (inputs) => {
    const modelInputs = tokenizer(inputs, { padding: true, truncation: true });
    const outputs = await model(modelInputs);
    return mean_pooling(outputs.last_hidden_state, modelInputs.attention_mask).normalize(2, -1);
  };
  return embedder;
}

async function embed(texts, kind) {
  const model = await getEmbedder();
  const input = texts.map((entry) => {
    if (kind === "query") return QUERY_PREFIX + entry;
    const title = String(entry?.title || "document").replace(/\s+/g, " ").trim();
    const text = String(entry?.text || "").replace(/\s+/g, " ").trim();
    return `title: ${title} | text: ${text}`;
  });
  const tensor = await model(input);
  const vectors = [];
  const stride = tensor.dims[tensor.dims.length - 1];
  for (let i = 0; i < input.length; i++) vectors.push(truncateAndNormalize(tensor.data.subarray(i * stride, (i + 1) * stride)));
  return vectors;
}

self.onmessage = async ({ data }) => {
  try {
    if (data.type === "cache-status") {
      const variant = MODEL_VARIANTS[data.variant] ? data.variant : "q4";
      post("cache-status", { variant, cached: await variantIsCached(variant) });
      return;
    }
    if (data.type === "warmup") {
      activeVariant = MODEL_VARIANTS[data.variant] ? data.variant : "q4";
      activeDimensions = DIMENSIONS.has(Number(data.dimensions)) ? Number(data.dimensions) : 256;
      await getEmbedder();
      post("ready");
      return;
    }
    if (data.type === "set-dimensions") {
      activeDimensions = DIMENSIONS.has(Number(data.dimensions)) ? Number(data.dimensions) : 256;
      post("dimensions-set", { dimensions: activeDimensions });
      return;
    }
    if (data.type === "embed-documents") {
      const vectors = await embed(data.passages || [], "document");
      const buffers = vectors.map((v) => v.buffer);
      post("document-vectors", { requestId: data.requestId, vectors: buffers }, buffers);
      return;
    }
    if (data.type === "embed-query") {
      const [vector] = await embed([data.query || ""], "query");
      post("query-vector", { requestId: data.requestId, vector: vector.buffer }, [vector.buffer]);
      return;
    }
    if (data.type === "release") {
      embedder = null;
      post("released");
    }
  } catch (error) {
    post("error", { requestId: data.requestId, message: error?.message || "EmbeddingGemma 2 failed to start." });
  }
};
