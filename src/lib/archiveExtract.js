import * as XLSX from "xlsx";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.js?url";
const MAX_TEXT = 2e5;
const extOf = (name) => name.toLowerCase().split(".").pop() || "";
async function ocrImage(source) {
  const Tesseract = (await import("tesseract.js")).default;
  const { data } = await Tesseract.recognize(source, "chi_sim+eng");
  return (data.text || "").trim();
}
async function extractPdf(file) {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
  const buf = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data: buf }).promise;
  const pages = pdf.numPages;
  let text = "";
  for (let i = 1; i <= pages; i++) {
    const page = await pdf.getPage(i);
    const tc = await page.getTextContent();
    let line = "";
    for (const item of tc.items) {
      line += item.str;
      if (item.hasEOL) {
        text += line + "\n";
        line = "";
      } else line += " ";
    }
    if (line.trim()) text += line + "\n";
    if (text.length > MAX_TEXT) break;
  }
  text = text.trim();
  if (text.replace(/\s/g, "").length >= 20) {
    return { text: text.slice(0, MAX_TEXT), note: "", pages };
  }
  const ocrPages = Math.min(pages, 10);
  let ocrText = "";
  for (let i = 1; i <= ocrPages; i++) {
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale: 2 });
    const canvas = document.createElement("canvas");
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    const ctx = canvas.getContext("2d");
    await page.render({ canvasContext: ctx, viewport }).promise;
    ocrText += await ocrImage(canvas) + "\n";
    if (ocrText.length > MAX_TEXT) break;
  }
  ocrText = ocrText.trim();
  if (ocrText) {
    return {
      text: ocrText.slice(0, MAX_TEXT),
      note: pages > ocrPages ? `\u626B\u63CF\u4EF6 OCR\uFF08\u4EC5\u524D ${ocrPages}/${pages} \u9875\uFF09` : "\u626B\u63CF\u4EF6 OCR",
      pages
    };
  }
  return { text: "", note: "PDF \u65E0\u6587\u5B57\u5C42\uFF0COCR \u4E5F\u672A\u8BC6\u522B\u51FA\u6587\u5B57", pages };
}
async function extractText(file) {
  const ext = extOf(file.name);
  try {
    if (["txt", "md", "csv", "json", "log", "xml"].includes(ext)) {
      const text = await file.text();
      return { text: text.slice(0, MAX_TEXT), note: text.trim() ? "" : "\u6587\u4EF6\u4E3A\u7A7A" };
    }
    if (["html", "htm"].includes(ext)) {
      const raw = await file.text();
      const doc = new DOMParser().parseFromString(raw, "text/html");
      return { text: (doc.body?.innerText || "").slice(0, MAX_TEXT), note: "" };
    }
    if (ext === "docx") {
      const mammoth = (await import("mammoth")).default;
      const { value } = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
      return { text: value.slice(0, MAX_TEXT), note: value.trim() ? "" : "\u6587\u6863\u65E0\u6B63\u6587" };
    }
    if (ext === "doc") {
      return { text: "", note: "\u8001\u7248 .doc \u65E0\u6CD5\u5728\u6D4F\u89C8\u5668\u89E3\u6790\uFF0C\u8BF7\u53E6\u5B58\u4E3A .docx \u540E\u518D\u4E0A\u4F20" };
    }
    if (["xls", "xlsx"].includes(ext)) {
      const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
      let text = "";
      for (const sheetName of wb.SheetNames) {
        text += `\u3010\u5DE5\u4F5C\u8868\uFF1A${sheetName}\u3011
` + XLSX.utils.sheet_to_csv(wb.Sheets[sheetName]) + "\n";
        if (text.length > MAX_TEXT) break;
      }
      return { text: text.slice(0, MAX_TEXT), note: text.trim() ? "" : "\u8868\u683C\u4E3A\u7A7A" };
    }
    if (ext === "pdf") return await extractPdf(file);
    if (["jpg", "jpeg", "png", "bmp", "webp", "gif"].includes(ext)) {
      const text = await ocrImage(file);
      return { text: text.slice(0, MAX_TEXT), note: text ? "\u56FE\u7247 OCR" : "OCR \u672A\u8BC6\u522B\u51FA\u6587\u5B57" };
    }
    return { text: "", note: `\u6682\u4E0D\u652F\u6301\u89E3\u6790 .${ext} \u7684\u6B63\u6587\uFF0C\u4EC5\u6309\u6587\u4EF6\u540D\u8457\u5F55` };
  } catch (e) {
    return { text: "", note: `\u6B63\u6587\u63D0\u53D6\u5931\u8D25\uFF1A${e?.message || e}` };
  }
}
function firstMatch(text, patterns) {
  for (const p of patterns) {
    const m = text.match(p);
    if (m && m[1] && m[1].trim()) return m[1].trim();
  }
  return "";
}
function extractDocNumber(text) {
  return firstMatch(text, [
    /([一-龥A-Za-z]{1,12}〔\d{4}〕\d{1,6}号)/,
    /([一-龥A-Za-z]{1,12}\[\d{4}\]\d{1,6}号)/,
    /([一-龥A-Za-z]{1,12}（\d{4}）\d{1,6}号)/,
    /(?:文号|发文字号|合同编号|编号)[:：]\s*([^\s，。；,;]{3,30})/
  ]);
}
function extractDate(text) {
  const labeled = firstMatch(text, [
    /(?:发文日期|签订日期|签署日期|成文日期|日期|时间)[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/
  ]);
  const lm = text.match(/(?:发文日期|签订日期|签署日期|成文日期|日期|时间)[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (lm) return `${lm[1]}-${lm[2].padStart(2, "0")}-${lm[3].padStart(2, "0")}`;
  void labeled;
  const cn = text.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (cn) return `${cn[1]}-${cn[2].padStart(2, "0")}-${cn[3].padStart(2, "0")}`;
  const iso = text.match(/\b(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b/);
  if (iso) return `${iso[1]}-${iso[2].padStart(2, "0")}-${iso[3].padStart(2, "0")}`;
  return "";
}
function extractDepartment(text) {
  const labeled = firstMatch(text, [
    /(?:发文单位|形成单位|主办单位|编制单位|报送单位|建设单位)[:：]\s*([^\n，。；]{2,40})/
  ]);
  if (labeled) return labeled;
  const partyA = firstMatch(text, [/甲方[:：]\s*([^\n，。；]{2,40})/]);
  if (partyA) return partyA;
  const lines = text.split("\n").map((s) => s.trim()).filter(Boolean);
  const tail = lines.slice(-15);
  for (let i = tail.length - 1; i >= 0; i--) {
    const line = tail[i];
    if (line.length >= 4 && line.length <= 40 && /(委员会|人民政府|办公室|研究院|研究所|设计院|大学|学院|公司|集团|管理局|局|厅|部|院|厂|中心)$/.test(line) && !/[，。；：、]/.test(line)) {
      return line;
    }
  }
  return "";
}
function extractAuthor(text) {
  return firstMatch(text, [
    /(?:责任人|拟稿人|经办人|作者|编制人|审核人)[:：]\s*([一-龥]{2,4})/
  ]);
}
function extractTitle(fileName, text) {
  const lines = text.split("\n").map((s) => s.trim()).filter(Boolean);
  for (const line of lines.slice(0, 10)) {
    if (line.length >= 4 && line.length <= 60 && !/^\d+$/.test(line) && !/^\d{4}[-/年]/.test(line) && !/^(文号|编号|日期|发文单位|形成单位)[:：]/.test(line) && !/〔\d{4}〕/.test(line)) {
      return line;
    }
  }
  return fileName.replace(/\.[^/.]+$/, "");
}
function extractiveSummary(text, maxLength = 200) {
  const sentences = text.split(/[。！？\n]+/).map((s) => s.trim()).filter((s) => s.length >= 8);
  if (sentences.length === 0) return "";
  if (sentences.length <= 3) return sentences.join("\u3002").slice(0, maxLength);
  const keywords = ["\u9879\u76EE", "\u5DE5\u7A0B", "\u5408\u540C", "\u9A8C\u6536", "\u5B8C\u6210", "\u65BD\u5DE5", "\u8BBE\u8BA1", "\u8D22\u52A1", "\u51B3\u5B9A", "\u901A\u77E5", "\u8981\u6C42", "\u7ED3\u8BBA"];
  const scored = sentences.map((s, idx) => ({
    s,
    idx,
    score: keywords.filter((k) => s.includes(k)).length + (idx < 3 ? 1 : 0)
  }));
  const picked = [...scored].sort((a, b) => b.score - a.score).slice(0, 3).sort((a, b) => a.idx - b.idx);
  return picked.map((p) => p.s).join("\u3002").slice(0, maxLength);
}
function analyzeContent(fileName, text, rules) {
  const hasText = text.replace(/\s/g, "").length >= 10;
  const title = extractTitle(fileName, text);
  let best = null;
  for (const rule of rules) {
    let score = 0;
    const hits = [];
    for (const kw of rule.keywords) {
      if (title.includes(kw) || fileName.includes(kw)) {
        score += 3;
        hits.push(kw);
      }
      if (hasText) {
        const count = Math.min(text.split(kw).length - 1, 5);
        if (count > 0) {
          score += count;
          if (!hits.includes(kw)) hits.push(kw);
        }
      }
    }
    if (score > 0 && (!best || score > best.score)) best = { rule, score, hits };
  }
  const category = best ? best.rule.category : "/\u672A\u5206\u7C7B";
  let confidence = 0;
  if (best) {
    confidence = Math.min(0.95, 0.45 + best.score * 0.05);
    if (!hasText) confidence = Math.min(confidence, 0.5);
  }
  return {
    title,
    docNumber: hasText ? extractDocNumber(text) : "",
    date: hasText ? extractDate(text) : "",
    department: hasText ? extractDepartment(text) : "",
    author: hasText ? extractAuthor(text) : "",
    category,
    keywords: best ? best.hits : [],
    summary: hasText ? extractiveSummary(text) : "",
    confidence
  };
}
function extractContract(text) {
  const party = (label) => firstMatch(text, [
    new RegExp(`${label}(?:\uFF08[^\uFF09]*\uFF09)?[:\uFF1A]\\s*([^\\n\uFF0C\u3002\uFF1B,;]{2,50})`),
    new RegExp(`${label}\\s+([^\\n\uFF0C\u3002\uFF1B,;]{2,50})`)
  ]);
  const amountM = text.match(/(?:合同金额|合同总价|总价款|价款|金额)[^0-9¥￥]{0,12}[¥￥]?\s*([0-9][0-9,，.]*)\s*(万元|元)/);
  return {
    partyA: party("\u7532\u65B9"),
    partyB: party("\u4E59\u65B9"),
    amount: amountM ? `${amountM[1]}${amountM[2]}` : "",
    date: extractDate(text),
    content: extractiveSummary(text, 300)
  };
}
function parseMeeting(text) {
  const lines = text.split("\n").map((s) => s.trim()).filter(Boolean);
  const attendeesRaw = firstMatch(text, [
    /(?:参会人员|出席人员|参加人员|与会人员|参会|出席)[:：]\s*([^\n]{2,120})/
  ]);
  const attendees = attendeesRaw ? attendeesRaw.split(/[、，,；;\s]+/).map((s) => s.trim()).filter((s) => s.length >= 2 && s.length <= 10) : [];
  const decisions = lines.filter((l) => /(决定|决议|通过|同意|明确|要求)/.test(l) && l.length >= 8 && l.length <= 200 && !/(参会|出席|主持|记录)/.test(l)).slice(0, 10);
  const actions = [];
  for (const line of lines) {
    if (!/(负责|牵头|完成|落实|截止|期限|前完成)/.test(line) || line.length > 200) continue;
    const personM = line.match(/([一-龥]{2,4})(?:负责|牵头)/);
    const deadlineM = line.match(/(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?|\d{1,2}月\d{1,2}日)前?/);
    actions.push({
      person: personM ? personM[1] : "",
      task: line.replace(/^\d+[.、)]\s*/, ""),
      deadline: deadlineM ? deadlineM[1] : ""
    });
    if (actions.length >= 10) break;
  }
  return { attendees, date: extractDate(text), decisions, actions };
}
function answerFromArchives(files, question) {
  const terms = [...new Set(
    question.replace(/[？?，。！!、\s]/g, " ").split(" ").flatMap((w) => {
      const out = [];
      const clean = w.replace(/^(请问|帮我|找一下|查找|关于|有没有|哪些|什么|怎么|如何)/, "");
      if (clean.length >= 2) out.push(clean);
      for (let i = 0; i + 2 <= clean.length; i++) out.push(clean.slice(i, i + 2));
      return out;
    }).filter((t) => t.length >= 2 && !/^(文件|档案|内容|相关|这个|那个|一下|请问)$/.test(t))
  )];
  if (terms.length === 0) return "\u95EE\u9898\u592A\u77ED\u4E86\uFF0C\u6362\u4E2A\u8BF4\u6CD5\u518D\u95EE\u6211\uFF0C\u6BD4\u5982\u5E26\u4E0A\u9879\u76EE\u540D\u6216\u5173\u952E\u8BCD\u3002";
  const scored = files.map((f) => {
    const hay = `${f.name}
${f.contentText || ""}`;
    let score = 0;
    let bestSnippet = "";
    for (const t of terms) {
      const idx = hay.indexOf(t);
      if (idx >= 0) {
        score += t.length >= 3 ? 3 : 1;
        if (!bestSnippet && f.contentText) {
          const ci = f.contentText.indexOf(t);
          if (ci >= 0) {
            bestSnippet = f.contentText.slice(Math.max(0, ci - 40), ci + 80).replace(/\s+/g, " ");
          }
        }
      }
    }
    return { f, score, bestSnippet };
  }).filter((r) => r.score > 0).sort((a, b) => b.score - a.score).slice(0, 3);
  if (scored.length === 0) {
    return `\u5728\u5DF2\u4E0A\u4F20\u7684 ${files.length} \u4E2A\u6587\u4EF6\u6B63\u6587\u91CC\u6CA1\u627E\u5230\u548C\u300C${question}\u300D\u76F8\u5173\u7684\u5185\u5BB9\u3002\u53EF\u80FD\u662F\u6587\u4EF6\u8FD8\u6CA1\u4E0A\u4F20\uFF0C\u6216\u6B63\u6587\u6CA1\u63D0\u53D6\u51FA\u6765\uFF08\u770B\u6587\u4EF6\u5361\u7247\u4E0A\u7684\u63D0\u793A\uFF09\u3002`;
  }
  return "\u5728\u8FD9\u4E9B\u6587\u4EF6\u91CC\u627E\u5230\u76F8\u5173\u5185\u5BB9\uFF1A\n" + scored.map(
    (r) => `\u300A${r.f.name}\u300B${r.f.path ? `\uFF08${r.f.path}\uFF09` : ""}${r.bestSnippet ? `
\u2026${r.bestSnippet}\u2026` : ""}`
  ).join("\n");
}
export {
  analyzeContent,
  answerFromArchives,
  extractAuthor,
  extractContract,
  extractDate,
  extractDepartment,
  extractDocNumber,
  extractText,
  extractTitle,
  extractiveSummary,
  parseMeeting
};
