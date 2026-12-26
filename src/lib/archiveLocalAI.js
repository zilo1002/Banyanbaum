let pipeline = null;
async function loadTransformers() {
  if (pipeline) return pipeline;
  const mod = await import("@xenova/transformers");
  mod.env.allowLocalModels = false;
  mod.env.useBrowserCache = true;
  pipeline = mod.pipeline;
  return pipeline;
}
let embeddingPipeline = null;
let embeddings = [];
let isModelLoading = false;
let modelLoadError = null;
let currentProgressCallback = null;
const GEMINI_API_URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent";
const GEMINI_DAILY_LIMIT = 1500;
const GEMINI_MINUTE_LIMIT = 15;
let geminiRequestCount = 0;
let geminiDailyCount = 0;
let lastRequestTime = 0;
let lastDailyReset = (/* @__PURE__ */ new Date()).toDateString();
const setProgressCallback = (callback) => {
  currentProgressCallback = callback;
};
const checkRateLimit = () => {
  const now = Date.now();
  const today = (/* @__PURE__ */ new Date()).toDateString();
  if (today !== lastDailyReset) {
    geminiDailyCount = 0;
    lastDailyReset = today;
  }
  if (geminiDailyCount >= GEMINI_DAILY_LIMIT) {
    return { allowed: false, reason: "\u5DF2\u8FBE\u5230\u6BCF\u65E5API\u8C03\u7528\u4E0A\u9650 (1500\u6B21/\u5929)" };
  }
  if (now - lastRequestTime < 6e4 / GEMINI_MINUTE_LIMIT) {
    return { allowed: false, reason: "\u8BF7\u6C42\u8FC7\u4E8E\u9891\u7E41\uFF0C\u8BF7\u7A0D\u540E\u518D\u8BD5" };
  }
  return { allowed: true };
};
const recordApiCall = () => {
  geminiRequestCount++;
  geminiDailyCount++;
  lastRequestTime = Date.now();
};
const sendProgress = (status, progress, file) => {
  if (currentProgressCallback) {
    currentProgressCallback({ status, progress, file });
  }
};
const initEmbeddingModel = async () => {
  if (embeddingPipeline) return true;
  if (isModelLoading) return false;
  isModelLoading = true;
  modelLoadError = null;
  try {
    sendProgress("\u51C6\u5907\u4E0B\u8F7D\u6A21\u578B...", 0);
    embeddingPipeline = await (await loadTransformers())(
      "feature-extraction",
      "Xenova/gte-small",
      {
        device: "webgpu",
        // 优先使用WebGPU加速
        progress_callback: (progress) => {
          let percent = 0;
          let status = progress.status || "\u52A0\u8F7D\u4E2D";
          if (progress.status === "initiate") {
            status = "\u5F00\u59CB\u4E0B\u8F7D\u6A21\u578B\u6587\u4EF6...";
            percent = 5;
          } else if (progress.status === "progress") {
            const loaded = progress.loaded || 0;
            const total = progress.total || 1;
            percent = Math.min(5 + loaded / total * 85, 90);
            const file = progress.file ? ` (${progress.file})` : "";
            status = `\u4E0B\u8F7D\u4E2D${file}`;
          } else if (progress.status === "done") {
            status = "\u6A21\u578B\u52A0\u8F7D\u5B8C\u6210\uFF0C\u51C6\u5907\u521D\u59CB\u5316...";
            percent = 95;
          }
          sendProgress(status, Math.round(percent), progress.file);
        }
      }
    );
    sendProgress("\u6A21\u578B\u5C31\u7EEA", 100);
    isModelLoading = false;
    return true;
  } catch (error) {
    try {
      console.log("WebGPU\u4E0D\u53EF\u7528\uFF0C\u5C1D\u8BD5WASM\u540E\u7AEF...");
      embeddingPipeline = await (await loadTransformers())(
        "feature-extraction",
        "Xenova/gte-small",
        { device: "wasm" }
      );
      isModelLoading = false;
      return true;
    } catch (wasmError) {
      console.error("WASM\u52A0\u8F7D\u5931\u8D25:", wasmError);
      modelLoadError = wasmError.message || "\u6A21\u578B\u52A0\u8F7D\u5931\u8D25";
      isModelLoading = false;
      return false;
    }
  }
};
const getModelStatus = () => ({
  loading: isModelLoading,
  error: modelLoadError,
  ready: !!embeddingPipeline
});
const generateEmbedding = async (text) => {
  if (!embeddingPipeline) {
    const loaded = await initEmbeddingModel();
    if (!loaded) return null;
  }
  try {
    const result = await embeddingPipeline(text, {
      pooling: "mean",
      normalize: true
    });
    return Array.from(result.data);
  } catch (error) {
    console.error("\u751F\u6210Embedding\u5931\u8D25:", error);
    return null;
  }
};
const cosineSimilarity = (a, b) => {
  if (a.length !== b.length) return 0;
  let dotProduct = 0;
  let normA = 0;
  let normB = 0;
  for (let i = 0; i < a.length; i++) {
    dotProduct += a[i] * b[i];
    normA += a[i] * a[i];
    normB += b[i] * b[i];
  }
  return dotProduct / (Math.sqrt(normA) * Math.sqrt(normB));
};
const generateFileEmbedding = async (fileId, fileName, content) => {
  const text = `${fileName} ${content}`.substring(0, 512);
  const embedding = await generateEmbedding(text);
  if (!embedding) return false;
  embeddings = embeddings.filter((e) => e.fileId !== fileId);
  embeddings.push({
    fileId,
    fileName,
    embedding,
    text,
    timestamp: Date.now()
  });
  return true;
};
const semanticSearch = async (query, topK = 10) => {
  const queryEmbedding = await generateEmbedding(query);
  if (!queryEmbedding) {
    return await semanticSearchWithGemini(query, topK);
  }
  const results = embeddings.map((file) => ({
    ...file,
    score: cosineSimilarity(queryEmbedding, file.embedding)
  }));
  return results.sort((a, b) => b.score - a.score).slice(0, topK).map((r) => ({
    fileId: r.fileId,
    fileName: r.fileName,
    score: r.score,
    matchedField: "\u8BED\u4E49\u76F8\u4F3C",
    snippet: r.text.substring(0, 100) + "..."
  }));
};
const semanticSearchWithGemini = async (query, topK) => {
  const rateLimit = checkRateLimit();
  if (!rateLimit.allowed) {
    console.warn(rateLimit.reason);
    return [];
  }
  try {
    const context = embeddings.slice(0, 50).map(
      (e) => `\u6587\u4EF6: ${e.fileName}
\u5185\u5BB9\u6458\u8981: ${e.text}`
    ).join("\n\n");
    const apiKey = localStorage.getItem("gemini_api_key");
    if (!apiKey) {
      console.warn("\u672A\u914D\u7F6EGemini API Key");
      return [];
    }
    const response = await fetch(
      `${GEMINI_API_URL}?key=${apiKey}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [{
            parts: [{
              text: `\u4F60\u662F\u4E00\u4E2A\u6863\u6848\u68C0\u7D22\u52A9\u624B\u3002\u7528\u6237\u67E5\u8BE2: "${query}"

\u6839\u636E\u4EE5\u4E0B\u6863\u6848\u6587\u4EF6\uFF0C\u627E\u51FA\u6700\u76F8\u5173\u7684\u6587\u4EF6\uFF0C\u5E76\u6309\u76F8\u5173\u5EA6\u6392\u5E8F\u8FD4\u56DEJSON\u6570\u7EC4\u683C\u5F0F\uFF1A
${context}

\u53EA\u8FD4\u56DEJSON\u6570\u7EC4\uFF0C\u683C\u5F0F\uFF1A[{"fileId":"xxx","fileName":"xxx","score":0.95,"reason":"xxx"}]
\u53EA\u8FD4\u56DE\u6700\u591A${topK}\u4E2A\u7ED3\u679C\u3002`
            }]
          }],
          generationConfig: {
            temperature: 0.3,
            maxOutputTokens: 2048
          }
        })
      }
    );
    recordApiCall();
    if (!response.ok) {
      throw new Error(`API\u9519\u8BEF: ${response.status}`);
    }
    const data = await response.json();
    const resultText = data.candidates?.[0]?.content?.parts?.[0]?.text || "[]";
    try {
      const parsed = JSON.parse(resultText);
      return parsed.map((item) => ({
        fileId: item.fileId,
        fileName: item.fileName,
        score: item.score,
        matchedField: "Gemini\u8BED\u4E49\u5206\u6790",
        snippet: item.reason || ""
      }));
    } catch {
      return [];
    }
  } catch (error) {
    console.error("Gemini\u641C\u7D22\u5931\u8D25:", error);
    return [];
  }
};
const generateLocalSummary = async (text, maxLength = 200) => {
  const sentences = text.split(/[。！？\n]+/).filter((s) => s.trim());
  if (sentences.length === 0) return null;
  if (sentences.length <= 3) return sentences.join("\u3002") + "\u3002";
  const keywords = ["\u9879\u76EE", "\u5DE5\u7A0B", "\u5408\u540C", "\u9A8C\u6536", "\u5B8C\u6210", "\u65BD\u5DE5", "\u8BBE\u8BA1", "\u8D22\u52A1"];
  const scored = sentences.map((s) => {
    const score = keywords.filter((kw) => s.includes(kw)).length;
    return { text: s, score };
  });
  scored.sort((a, b) => b.score - a.score);
  const selected = scored.slice(0, 3).map((s) => s.text);
  let summary = selected.join("\u3002");
  if (summary.length > maxLength) {
    summary = summary.substring(0, maxLength - 3) + "...";
  }
  return summary + "\u3002";
};
const generateSummaryWithGemini = async (text, maxLength = 200) => {
  const rateLimit = checkRateLimit();
  if (!rateLimit.allowed) {
    return generateLocalSummary(text, maxLength);
  }
  try {
    const apiKey = localStorage.getItem("gemini_api_key");
    if (!apiKey) {
      return generateLocalSummary(text, maxLength);
    }
    const truncatedText = text.substring(0, 4e3);
    const response = await fetch(
      `${GEMINI_API_URL}?key=${apiKey}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [{
            parts: [{
              text: `\u8BF7\u4E3A\u4EE5\u4E0B\u6863\u6848\u5185\u5BB9\u751F\u6210\u7B80\u6D01\u6458\u8981\uFF0C\u4E0D\u8D85\u8FC7${maxLength}\u4E2A\u5B57\u7B26\uFF1A

${truncatedText}

\u53EA\u8FD4\u56DE\u6458\u8981\u5185\u5BB9\uFF0C\u4E0D\u8981\u5176\u4ED6\u89E3\u91CA\u3002`
            }]
          }],
          generationConfig: {
            temperature: 0.3,
            maxOutputTokens: maxLength * 2
          }
        })
      }
    );
    recordApiCall();
    if (!response.ok) {
      throw new Error(`API\u9519\u8BEF: ${response.status}`);
    }
    const data = await response.json();
    return data.candidates?.[0]?.content?.parts?.[0]?.text || null;
  } catch (error) {
    console.error("Gemini\u6458\u8981\u751F\u6210\u5931\u8D25:", error);
    return generateLocalSummary(text, maxLength);
  }
};
const generateSmartSummary = async (text, maxLength = 200) => {
  const localSummary = await generateLocalSummary(text, maxLength);
  if (localSummary) return localSummary;
  return generateSummaryWithGemini(text, maxLength);
};
const extractKeywords = async (text, topK = 5) => {
  const words = text.split(/[\s,，。、；""''（）()]+/).filter((w) => w.length >= 2 && w.length <= 10);
  const stopWords = /* @__PURE__ */ new Set([
    "\u8FD9\u4E2A",
    "\u90A3\u4E2A",
    "\u4EC0\u4E48",
    "\u5982\u4F55",
    "\u53EF\u4EE5",
    "\u5DF2\u7ECF",
    "\u4F46\u662F",
    "\u56E0\u4E3A",
    "\u6240\u4EE5",
    "\u5982\u679C",
    "\u6216\u8005",
    "\u800C\u4E14",
    "\u5C31\u662F",
    "\u4E0D\u662F",
    "\u6CA1\u6709",
    "\u6211\u4EEC",
    "\u4F60\u4EEC",
    "\u4ED6\u4EEC",
    "\u7684\u662F",
    "\u5728",
    "\u7684",
    "\u4E86",
    "\u548C",
    "\u662F",
    "\u6709",
    "\u6211",
    "\u4F60",
    "\u4ED6",
    "\u5979",
    "\u5B83"
  ]);
  const filtered = words.filter((w) => !stopWords.has(w));
  const freq = {};
  filtered.forEach((w) => {
    freq[w] = (freq[w] || 0) + 1;
  });
  return Object.entries(freq).sort((a, b) => b[1] - a[1]).slice(0, topK).map(([word]) => word);
};
const clearAllEmbeddings = () => {
  embeddings = [];
};
const getEmbeddingsStats = () => {
  if (embeddings.length === 0) {
    return { count: 0, oldest: null, newest: null };
  }
  const timestamps = embeddings.map((e) => e.timestamp);
  return {
    count: embeddings.length,
    oldest: Math.min(...timestamps),
    newest: Math.max(...timestamps)
  };
};
const getGeminiUsageStats = () => {
  const today = (/* @__PURE__ */ new Date()).toDateString();
  if (today !== lastDailyReset) {
    geminiDailyCount = 0;
    lastDailyReset = today;
  }
  return {
    daily: geminiDailyCount,
    dailyLimit: GEMINI_DAILY_LIMIT,
    minuteLimit: GEMINI_MINUTE_LIMIT,
    canUse: geminiDailyCount < GEMINI_DAILY_LIMIT
  };
};
const setGeminiApiKey = (key) => {
  localStorage.setItem("gemini_api_key", key);
};
const hasGeminiApiKey = () => {
  return !!localStorage.getItem("gemini_api_key");
};
export {
  clearAllEmbeddings,
  extractKeywords,
  generateFileEmbedding,
  generateLocalSummary,
  generateSmartSummary,
  generateSummaryWithGemini,
  getEmbeddingsStats,
  getGeminiUsageStats,
  getModelStatus,
  hasGeminiApiKey,
  initEmbeddingModel,
  semanticSearch,
  setGeminiApiKey,
  setProgressCallback
};
