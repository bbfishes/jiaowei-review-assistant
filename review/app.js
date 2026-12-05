// 交維計畫 AI 初審網頁：讀 PDF → 分段請 Claude 審查 → 彙整 → 產生初審意見表 .docx
// AI 呼叫走檢視者自己的 Claude 方案（claude.use("sample")），不需 API 金鑰。
{
  const $ = (s) => document.querySelector(s);
  const enc = new TextEncoder();
  const bytes = (s) => enc.encode(s).length;
  const MAX_BYTES = 262144;
  const KB_FILES = {
    items: ["kb/items.md", "../02_審查項目.md"],
    rules: ["kb/rules.md", "../03_審查原則.md"],
    defects: ["kb/defects.md", "../04_常見缺失清單.md"],
    drawing: ["kb/drawing.md", "../05_佈設圖檢查要點.md"],
  };
  const FATAL = new Set(["not_granted", "sampling_disabled", "not_declared", "capability_disabled",
    "capability_removed", "rate_limited", "session_expired", "cancelled"]);
  const ERR_COPY = {
    not_granted: "您沒有允許這個網頁使用 Claude，無法進行 AI 審查。重新整理頁面後可再次選擇允許。",
    sampling_disabled: "您的帳號或組織目前無法在網頁中使用 Claude。",
    rate_limited: "已達 Claude 使用額度或頻率上限，請稍後再試。",
    session_expired: "Claude 登入已過期，請重新登入後再試。",
    prompt_too_large: "內容超過單次上限，請改上傳較短的檔案（例如只匯出本文）。",
    refused: "Claude 拒絕處理這段內容。",
    invalid_json: "Claude 回覆格式不正確。",
    empty_completion: "Claude 沒有回覆內容。",
    upstream_error: "連線或服務暫時異常。",
  };
  const S = { kb: null, sections: [], items: [], pdf: null, pages: [], file: null,
    sample: null, downloads: null, limits: null, ctl: null, result: null, running: false };

  // ---------- 小工具 ----------
  const errText = (e) => ERR_COPY[e?.code] || e?.message || String(e);
  const uniq = (a) => [...new Set(a)];
  const today = () => { const d = new Date(); return `中華民國${d.getFullYear() - 1911}年${d.getMonth() + 1}月${d.getDate()}日`; };
  function el(tag, attrs = {}, ...kids) {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === "class") n.className = v; else if (k === "text") n.textContent = v; else n.setAttribute(k, v);
    }
    for (const k of kids) if (k != null) n.append(k);
    return n;
  }
  function notice(msg, kind = "warn") {
    const box = $("#notice");
    box.hidden = !msg; box.textContent = msg || ""; box.dataset.kind = kind;
  }
  function setStep(key, status, detail) {
    const li = document.querySelector(`#steps [data-step="${key}"]`);
    if (!li) return;
    li.dataset.status = status;
    if (detail !== undefined) li.querySelector(".detail").textContent = detail;
  }

  // ---------- 審查知識 ----------
  async function loadKb() {
    const kb = {};
    for (const [k, list] of Object.entries(KB_FILES)) {
      for (const url of list) {
        try { const r = await fetch(encodeURI(url)); if (r.ok) { kb[k] = await r.text(); break; } } catch (_) { /* 換下一個路徑 */ }
      }
      if (!kb[k]) throw new Error("無法載入審查知識檔：" + list[0]);
    }
    return kb;
  }
  function parseItems(md) {
    const sections = []; let cur = null;
    for (const line of md.split(/\r?\n/)) {
      const h = line.match(/^##\s+(.+)/);
      if (h) { cur = { title: h[1].trim(), items: [] }; sections.push(cur); continue; }
      const r = line.match(/^\|\s*(\d+(?:-\d+)+)\s*\|\s*([^|]+?)\s*\|\s*([^|]*?)\s*\|/);
      if (r && cur) cur.items.push({ id: r[1], name: r[2], point: r[3] });
    }
    return sections.filter((s) => s.items.length);
  }

  // ---------- 讀 PDF ----------
  // 頁尾頁碼：取頁面下方 12% 範圍，依行組字，找出像頁碼的字串（8、2-5、- 8 -、iii、第 8 頁）
  const PAGE_TOKEN = /^[-–—]?(\d{1,2}-\d{1,3}|\d{1,3}|[ivxlc]{1,6})[-–—]?$/i;
  function pageLabel(items) {
    const lines = [];
    for (const it of items.sort((a, b) => a.y - b.y || a.x - b.x)) {
      const ln = lines.find((l) => Math.abs(l.y - it.y) < 3);
      if (ln) ln.items.push(it); else lines.push({ y: it.y, items: [it] });
    }
    for (const ln of lines) {
      ln.items.sort((a, b) => a.x - b.x);
      let str = ""; let end = null;
      for (const it of ln.items) {
        if (end !== null && it.x - end > 2.5) str += " ";
        str += it.s; end = it.x + it.w;
      }
      const joined = str.replace(/\s+/g, "");
      const m = joined.match(/第(\d{1,3})頁/);
      if (m) return m[1];
      const tok = str.split(/\s+/).map((t) => t.replace(/[()（）]/g, "")).find((t) => PAGE_TOKEN.test(t));
      if (tok) return tok.match(PAGE_TOKEN)[1];
    }
    return "";
  }
  async function readPdf(file, onProgress) {
    const data = new Uint8Array(await file.arrayBuffer());
    const pdf = await pdfjsLib.getDocument({ data, isEvalSupported: false }).promise;
    const pages = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const [x0, y0, x1, y1] = page.view;
      const h = y1 - y0;
      const tc = await page.getTextContent();
      let text = ""; const bottom = [];
      for (const it of tc.items) {
        if (typeof it.str !== "string") continue;
        text += it.str + (it.hasEOL ? "\n" : "");
        const y = it.transform[5] - y0;
        if (y < h * 0.12 && it.str.trim()) bottom.push({ x: it.transform[4], y, w: it.width || 0, s: it.str });
      }
      const vp = page.getViewport({ scale: 1 });
      text = text.replace(/[ \t　]{2,}/g, " ").replace(/\n{3,}/g, "\n\n").trim();
      pages.push({ n, label: pageLabel(bottom), text,
        landscape: vp.width > vp.height });
      page.cleanup();
      onProgress?.(n, pdf.numPages);
    }
    fixLabels(pages);
    return { pdf, pages };
  }
  // 附件（會議紀錄、公文）常有自己的「第1頁」，會和本文頁碼混淆：
  // 純數字頁碼只保留「接續本文頁碼」或「後面連續遞增」者，其餘改用 PDF 頁序引用。
  function fixLabels(pages) {
    const num = pages.map((p) => (/^\d+$/.test(p.label) ? +p.label : null));
    const idx = num.map((v, i) => (v === null ? -1 : i)).filter((i) => i >= 0);
    let last = null;
    idx.forEach((i, k) => {
      const v = num[i];
      const next = [num[idx[k + 1]], num[idx[k + 2]]];
      const run = next[0] === v + 1 && next[1] === v + 2;
      if ((last !== null && v === last + 1) || run) last = v;
      else pages[i].label = "";
    });
  }
  const tag = (p) => (p.label ? `P${p.label}` : `PDF第${p.n}頁`);

  // ---------- 日期星期核算（程式計算，不靠 AI） ----------
  const WD = "日一二三四五六";
  function checkWeekdays(pages) {
    const out = []; const seen = new Set();
    const D = "(?<!\\d)(\\d{2,3}|(?:19|20)\\d{2})[年./](\\d{1,2})[月./](\\d{1,2})日?";
    const res = [new RegExp(D + "[（(](?:星期|週|周|禮拜)?([一二三四五六日天])[)）]", "g"),
      new RegExp(D + "(?:星期|週|周|禮拜)([一二三四五六日天])", "g")];
    for (const p of pages) {
      const t = p.text.replace(/[ \t　]+/g, "");
      for (const re of res) {
        for (const m of t.matchAll(re)) {
          let y = +m[1]; const mo = +m[2], d = +m[3], w = m[4] === "天" ? "日" : m[4];
          if (y < 1000) y += 1911;
          const key = `${y}-${mo}-${d}-${w}-${p.n}`;
          if (seen.has(key)) continue; seen.add(key);
          const dt = new Date(y, mo - 1, d);
          const roc = `${y - 1911}年${mo}月${d}日`;
          const quote = t.slice(Math.max(0, m.index - 8), m.index + m[0].length + 6).replace(/\n/g, " ");
          if (dt.getMonth() !== mo - 1 || dt.getDate() !== d) {
            out.push({ id: "其他", page: tag(p), quote, opinion: `${roc}並不存在，請確認日期。`, confidence: "高", source: "日期核算" });
          } else if (WD[dt.getDay()] !== w) {
            out.push({ id: "其他", page: tag(p), quote, opinion: `${roc}實為星期${WD[dt.getDay()]}，文中誤植為星期${w}，請修正。`, confidence: "高", source: "日期核算" });
          }
        }
      }
    }
    return out;
  }

  // ---------- 分段 ----------
  function chunkPrompt(i, n, from, to, docText) {
    return `你是桃園市政府交通局「道路交通維持計畫」初審承辦人的助理。以下提供審查知識，以及一份廠商送審的交通維持計畫書。計畫書較長，分段提供，這是第 ${i}/${n} 段（PDF 第 ${from}–${to} 頁）。每頁開頭有標記【P印刷頁碼｜PDF 頁序】，引用頁碼時用印刷頁碼（如 P26）；標記為「PDF第N頁」者表示沒有頁尾頁碼，照寫即可。

<審查項目>
${S.kb.items}
</審查項目>

<審查原則>
${S.kb.rules}
</審查原則>

<常見缺失清單>
${S.kb.defects}
</常見缺失清單>

<計畫書內容 段="${i}/${n}">
${docText}
</計畫書內容>

# 任務（只根據本段內容判斷，不臆測）
1. coverage：本段有涉及的審查項目。廠商章節編排與審查項目不同（例如用第1～8章、把施工影響範圍併入第1章），請依內容語意對應，不要只比對標題。status 填「完整」或「不足」；不足時 note 說明缺什麼。明確寫「無」的項目（如周邊無捷運）算「完整」。
2. issues：本段應提出的審查意見：內容不足、數據前後不一致、違反審查原則、命中常見缺失（情境確實發生且計畫書未處理）。不要檢查日期星期（另由程式核算），不要評論佈設圖圖面（另行處理）。同一問題只寫一次。opinion 用局內公文語氣（請補充…、請修正…、請確認…、請於施工前…），寫出本案路名等具體內容，80 字內。
3. meta：project 為案名（封面「交通維持計畫」字樣前的工程名稱）；本段若有前次「審查意見／辦理情形」對照表，is_revision 填 true，並在 prior 逐條摘要前次意見與廠商所稱辦理頁碼。沒有就留空。
4. facts：本段的關鍵數據，供跨段比對前後一致：工期、開完工日期、施工時段、施工路段與長度、佔用寬度、保留車道數與寬度等，每條 40 字內附頁碼，最多 12 條。

只回一個 JSON 物件，不要其他文字：
{"coverage":[{"id":"1-4","pages":"P5","status":"完整","note":""}],"issues":[{"id":"3-4-3","page":"P20","quote":"原文 50 字內","opinion":"請補充…","confidence":"高","source":"常見缺失D12"}],"meta":{"project":"","is_revision":false,"prior":[{"no":"1","comment":"","claimed":"詳P.13"}]},"facts":[{"page":"P5","text":"工期 120 日曆天"}]}
confidence 填「高」「中」「低」；source 填「完整性」「合理性」「審查原則」或「常見缺失Dxx」；issues 的 id 對不到審查項目時填「其他」。`;
  }
  function buildChunks(pages) {
    const overhead = bytes(chunkPrompt(99, 99, 999, 999, ""));
    const budget = MAX_BYTES - overhead - 8000;
    const blocks = pages.filter((p) => p.text).map((p) => {
      let text = p.text;
      const head = `【${tag(p)}｜PDF ${p.n}】\n`;
      while (bytes(head + text) > budget) text = text.slice(0, Math.floor(text.length * 0.8));
      return { p, block: `${head}${text}\n\n` };
    });
    const total = blocks.reduce((s, b) => s + bytes(b.block), 0);
    const n = Math.max(1, Math.ceil(total / budget));
    const target = Math.min(budget, Math.ceil((total / n) * 1.06));
    const chunks = []; let cur = []; let size = 0;
    for (const b of blocks) {
      const sz = bytes(b.block);
      if (cur.length && size + sz > target) { chunks.push(cur); cur = []; size = 0; }
      cur.push(b); size += sz;
    }
    if (cur.length) chunks.push(cur);
    return chunks.map((c) => ({ from: c[0].p.n, to: c.at(-1).p.n, text: c.map((x) => x.block).join("") }));
  }

  // ---------- 佈設圖 ----------
  function drawingCandidates(pages, max) {
    const kw = /佈設|佈置圖|交維圖|交通維持.{0,6}圖|配置圖|改道|導引圖|管制圖/;
    return pages.map((p) => {
      let s = 0;
      if (kw.test(p.text)) s += 2;
      if (p.landscape) s += 1;
      if (p.text.length < 500) s += 1;
      return { p, s };
    }).filter((x) => x.s >= 2 && (x.p.landscape || x.p.text.length < 500))
      .sort((a, b) => b.s - a.s || a.p.n - b.p.n).slice(0, max).map((x) => x.p)
      .sort((a, b) => a.n - b.n);
  }
  async function renderPage(n) {
    const page = await S.pdf.getPage(n);
    const vp1 = page.getViewport({ scale: 1 });
    const scale = 1800 / Math.max(vp1.width, vp1.height);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return new Promise((ok) => canvas.toBlob(ok, "image/jpeg", 0.85));
  }

  // ---------- 彙整 ----------
  const MARK = (m) => {
    const s = String(m || "").trim();
    if (/^[ˇvV✓√✔]/.test(s)) return "ˇ";
    if (/^[△▵Δ]/.test(s)) return "△";
    if (/^[✗xX×✕]/.test(s)) return "✗";
    return "";
  };
  function mergeCoverage(parts) {
    const cov = {};
    parts.forEach((r, i) => (r?.coverage || []).forEach((c) => {
      if (!c?.id) return;
      (cov[c.id] ||= []).push({ seg: i + 1, pages: String(c.pages || ""), status: String(c.status || ""), note: String(c.note || "") });
    }));
    return cov;
  }
  function localSynth(cov, issues) {
    const ids = new Set(S.items.map((it) => it.id));
    const rows = S.items.map((it) => {
      const c = cov[it.id] || [];
      const mark = !c.length ? "✗" : c.some((x) => x.status === "完整") ? "ˇ" : "△";
      const pages = uniq(c.map((x) => x.pages).filter(Boolean)).join("、");
      const ops = issues.filter((i) => i.id === it.id).map((i) => `${i.page}，${i.opinion}`);
      const opinion = ops.length ? ops.join("\n") : mark === "✗" ? "未提供，請補充。" : pages;
      return { id: it.id, mark, opinion };
    });
    const others = issues.filter((i) => !ids.has(i.id)).map((i) => `${i.opinion}（${i.page}）`);
    return { rows, others, highlights: [] };
  }
  function synthPrompt(cov, issues, metas, facts, failed) {
    const itemList = S.items.map((it) => `${it.id}｜${it.name}`).join("\n");
    const issueList = issues.map((x, k) => `[${k + 1}] 項目${x.id}｜${x.page}｜信心${x.confidence}｜${x.source}｜原文：${x.quote}｜意見：${x.opinion}`).join("\n") || "（無）";
    const prior = metas.flatMap((m) => m?.prior || []).filter((p) => p?.comment);
    const priorList = prior.map((p) => `第${p.no}點：${p.comment}｜廠商稱：${p.claimed}`).join("\n");
    const factList = facts.map((f) => `${f.page} ${f.text}`).join("\n") || "（無）";
    return `你是桃園市政府交通局「道路交通維持計畫」初審承辦人的助理。程式已把一份交維計畫書分段逐段初審，以下是各段結果的彙整，請整併成正式的初審意見表內容。

<審查項目>
${itemList}
</審查項目>

<各段涵蓋情形 說明="依審查項目列出各段所見；沒有出現的項目代表各段都沒找到">
${JSON.stringify(cov)}
</各段涵蓋情形>

<各段意見>
${issueList}
</各段意見>

<跨段關鍵數據>
${factList}
</跨段關鍵數據>
${prior.length ? `\n<前次審查意見 說明="本案為修正版">\n${priorList}\n</前次審查意見>\n` : ""}${failed.length ? `\n注意：${failed.join("、")} 分析失敗，這些頁面的內容沒有被審查到，判定涵蓋情形時不要因此判 ✗，改判 △ 並註明需人工確認。\n` : ""}
# 任務
1. 每個審查項目給 mark：ˇ（已提供）、△（有提及但內容不足）、✗（各段都沒有）。
2. opinion：頁碼加意見，格式如「P7，請補充各路段施工管徑。」；同一項目多條意見換行分列；沒有意見時只寫頁碼（如「P7-9」）；沒有資料時寫「未提供，請補充○○。」。
3. 比對跨段關鍵數據，前後不一致者新增意見並寫出兩處頁碼。
4. 合併重複意見，刪掉沒有根據或過度苛求的意見，保留具體可辦的意見。
5. others：無法對應審查項目的意見（包括日期星期錯誤），每條句尾附（頁碼）。
6. 若為修正版，逐條判斷前次意見是否已確實落實；未落實者列入 others，開頭寫「前次意見第N點」。施工時才需遵守的承諾事項不必列。
7. highlights：最需要承辦人注意的 3～5 點，每點 40 字內。

只回一個 JSON 物件，不要其他文字。rows 必須依審查項目順序包含全部 ${S.items.length} 項：
{"project":"案名","doc_type":"初次送審","rows":[{"id":"1-1","mark":"ˇ","opinion":"P1"}],"others":["…（P20）"],"highlights":["…"]}`;
  }

  // ---------- 主流程 ----------
  async function pool(tasks, limit) {
    const out = new Array(tasks.length); let i = 0;
    await Promise.all(Array.from({ length: Math.min(limit, tasks.length) }, async () => {
      while (i < tasks.length) { const k = i++; out[k] = await tasks[k](); }
    }));
    return out;
  }
  async function run() {
    if (S.running) return;
    S.running = true; S.result = null;
    S.ctl = new AbortController();
    const signal = S.ctl.signal;
    $("#result").hidden = true; notice("");
    $("#start").disabled = true; $("#runbar").hidden = false; $("#steps").hidden = false;
    for (const li of document.querySelectorAll("#steps li")) { li.dataset.status = "wait"; li.querySelector(".detail").textContent = ""; }
    setStep("read", "done", `${S.pages.length} 頁`);
    try {
      // 1. 日期核算
      const wd = checkWeekdays(S.pages);
      setStep("dates", "done", wd.length ? `發現 ${wd.length} 處星期錯誤` : "未發現錯誤");

      // 2. 分段審查
      const chunks = buildChunks(S.pages);
      let done = 0; const failed = [];
      setStep("chunks", "run", `0 / ${chunks.length} 段`);
      const parts = await pool(chunks.map((c, k) => async () => {
        if (signal.aborted) return null;
        try {
          const r = await S.sample.json(chunkPrompt(k + 1, chunks.length, c.from, c.to, c.text), { signal, modelTier: "default" });
          return r && typeof r === "object" ? r : null;
        } catch (e) {
          if (FATAL.has(e?.code)) { S.ctl.abort(); throw e; }
          failed.push(`第 ${k + 1} 段（PDF 第 ${c.from}–${c.to} 頁）`);
          return null;
        } finally {
          done++; setStep("chunks", "run", `${done} / ${chunks.length} 段`);
        }
      }), 2);
      if (parts.every((p) => !p)) throw { code: "all_failed", message: "所有分段都分析失敗，請稍後再試。" };
      setStep("chunks", failed.length ? "warn" : "done", `${chunks.length} 段完成${failed.length ? `，${failed.length} 段失敗` : ""}`);

      const ids = new Set(S.items.map((it) => it.id));
      let issues = parts.flatMap((r) => (r?.issues || []).filter((x) => x?.opinion).map((x) => ({
        id: ids.has(String(x.id)) ? String(x.id) : "其他", page: String(x.page || ""), quote: String(x.quote || ""),
        opinion: String(x.opinion), confidence: String(x.confidence || "中"), source: String(x.source || "AI 審查"),
      })));
      issues = issues.concat(wd);

      // 3. 佈設圖
      const wantDraw = $("#drawopt").checked && S.limits?.images;
      if (wantDraw) {
        const cands = drawingCandidates(S.pages, Math.min(S.limits.images.maxCount || 5, 6));
        if (!cands.length) setStep("draw", "skip", "找不到佈設圖頁面");
        else {
          setStep("draw", "run", `判讀 ${cands.length} 張圖面`);
          try {
            const imgs = [];
            for (const p of cands) imgs.push(await renderPage(p.n));
            const list = cands.map((p, k) => `圖${k + 1}＝${tag(p)}（PDF ${p.n}）`).join("、");
            const prompt = `你是桃園市政府交通局交通維持計畫初審承辦人的助理。附上 ${cands.length} 張交通維持計畫書中的圖面，依序為：${list}。請依下列檢查要點判讀交維佈設圖，只列出圖面上確實看得出的缺漏或疑義；看不清楚就不要列，不是佈設圖的圖面略過。

<佈設圖檢查要點>
${S.kb.drawing}
</佈設圖檢查要點>

只回 JSON 陣列，沒有問題回 []：
[{"page":"P45","item":"5-3","quote":"圖面位置簡述 30 字內","opinion":"請補充…（公文語氣，60 字內）"}]
item 填最相關的審查項目編號（佈設圖多為 4-1、5-1、5-3 或 10-1）。`;
            const arr = await S.sample.json(prompt, { signal, images: imgs, modelTier: "default" });
            const found = (Array.isArray(arr) ? arr : []).filter((x) => x?.opinion).map((x) => ({
              id: ids.has(String(x.item)) ? String(x.item) : "10-1", page: String(x.page || ""), quote: String(x.quote || ""),
              opinion: `${String(x.opinion).replace(/[。]?$/, "")}（需人工確認）。`, confidence: "需人工確認", source: "佈設圖",
            }));
            issues = issues.concat(found);
            setStep("draw", "done", `${found.length} 條意見`);
          } catch (e) {
            if (FATAL.has(e?.code)) throw e;
            setStep("draw", "warn", "判讀失敗，已略過：" + errText(e));
          }
        }
      } else setStep("draw", "skip", $("#drawopt").checked ? "此環境不能傳送圖片" : "未勾選");

      // 4. 彙整
      setStep("synth", "run", "整併意見中");
      const cov = mergeCoverage(parts);
      const metas = parts.map((r) => r?.meta).filter(Boolean);
      const facts = parts.flatMap((r) => r?.facts || []).filter((f) => f?.text).slice(0, 60);
      const local = localSynth(cov, issues);
      let final = null;
      try {
        final = await S.sample.json(synthPrompt(cov, issues, metas, facts, failed), { signal, modelTier: "complex" });
      } catch (e) {
        if (FATAL.has(e?.code) && e.code !== "rate_limited") throw e;
      }
      const byId = new Map((final?.rows || []).map((r) => [String(r.id), r]));
      const rows = S.items.map((it, k) => {
        const r = byId.get(it.id); const fb = local.rows[k];
        const mark = MARK(r?.mark) || fb.mark;
        return { id: it.id, mark, opinion: String(r?.opinion ?? fb.opinion) };
      });
      const project = String(final?.project || metas.find((m) => m.project)?.project || S.file.name.replace(/\.pdf$/i, ""));
      const isRev = metas.some((m) => m.is_revision);
      S.result = {
        project, docType: final?.doc_type || (isRev ? "修正版" : "初次送審"), rows,
        others: (Array.isArray(final?.others) ? final.others : local.others).map(String),
        highlights: (Array.isArray(final?.highlights) ? final.highlights : []).map(String),
        details: issues, failed, synthFallback: !final,
      };
      setStep("synth", final ? "done" : "warn", final ? "完成" : "彙整失敗，改用程式合併各段結果");
      setStep("word", "done", "可下載");
      renderResult();
    } catch (e) {
      if (e?.code === "cancelled") notice("已停止審查。", "info");
      else notice(errText(e), "error");
      for (const li of document.querySelectorAll('#steps li[data-status="run"]')) li.dataset.status = "warn";
    } finally {
      S.running = false; $("#start").disabled = false; $("#runbar").hidden = true;
    }
  }

  // ---------- 顯示結果 ----------
  function renderResult() {
    const R = S.result;
    const count = (m) => R.rows.filter((r) => r.mark === m).length;
    $("#r-project").textContent = R.project;
    $("#r-type").textContent = R.docType;
    $("#c-ok").textContent = count("ˇ"); $("#c-part").textContent = count("△"); $("#c-no").textContent = count("✗");
    $("#c-op").textContent = R.details.length;
    $("#hl").replaceChildren(...(R.highlights.length ? R.highlights : ["（未產生重點摘要）"]).map((h) => el("li", { text: h })));
    const warn = [];
    if (R.failed.length) warn.push(`${R.failed.join("、")} 分析失敗，未納入審查，請人工檢視。`);
    if (R.synthFallback) warn.push("最後彙整步驟失敗，意見表是由各段結果直接合併，可能有重複意見。");
    $("#r-warn").hidden = !warn.length; $("#r-warn").textContent = warn.join(" ");
    $("#p-project").textContent = `案名：「${R.project}」`;
    const tb = $("#form tbody"); tb.replaceChildren();
    let k = 0;
    for (const sec of S.sections) {
      tb.append(el("tr", { class: "sec" }, el("td", { colspan: "3", text: sec.title })));
      for (const it of sec.items) {
        const r = R.rows[k++];
        tb.append(el("tr", {}, el("td", { text: `${it.id}　${it.name}` }),
          el("td", { class: `mark m${r.mark === "ˇ" ? "ok" : r.mark === "△" ? "part" : "no"}`, text: r.mark }),
          el("td", { class: "op", text: r.opinion })));
      }
    }
    $("#others").replaceChildren(...(R.others.length ? R.others : ["（無）"]).map((o) => el("li", { text: o })));
    $("#d-count").textContent = R.details.length;
    const dt = $("#detail tbody"); dt.replaceChildren();
    R.details.forEach((d, i) => dt.append(el("tr", {}, el("td", { text: String(i + 1) }), el("td", { text: d.id }),
      el("td", { text: d.page }), el("td", { text: d.quote }), el("td", { text: d.opinion }),
      el("td", { text: d.confidence }), el("td", { text: d.source }))));
    $("#save").disabled = false; $("#save-msg").textContent = "";
    $("#result").hidden = false;
    $("#result").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
  }
  function plainText() {
    const R = S.result; const lines = ["桃園市政府交通維持計畫初審意見表", `案名：「${R.project}」`, "", "審查重點\t是否有提供資料\t審查意見"];
    let k = 0;
    for (const sec of S.sections) {
      lines.push(sec.title);
      for (const it of sec.items) { const r = R.rows[k++]; lines.push(`${it.id} ${it.name}\t${r.mark}\t${r.opinion.replace(/\n/g, "；")}`); }
    }
    lines.push("", "其他意見：", ...R.others.map((o, i) => `${i + 1}、${o}`));
    return lines.join("\n");
  }

  // ---------- 產生 .docx ----------
  const X = (s) => String(s ?? "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  function runs(text, o = {}) {
    const rpr = o.b || o.sz ? `<w:rPr>${o.b ? "<w:b/>" : ""}${o.sz ? `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>` : ""}</w:rPr>` : "";
    return String(text ?? "").split("\n").map((line, i) =>
      `${i ? `<w:r>${rpr}<w:br/></w:r>` : ""}<w:r>${rpr}<w:t xml:space="preserve">${X(line)}</w:t></w:r>`).join("");
  }
  const para = (text, o = {}) => `<w:p><w:pPr>${o.pb ? "<w:pageBreakBefore/>" : ""}<w:spacing w:before="${o.before ?? 0}" w:after="${o.after ?? 80}"/>${o.jc ? `<w:jc w:val="${o.jc}"/>` : ""}</w:pPr>${runs(text, o)}</w:p>`;
  const cell = (text, w, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.span ? `<w:gridSpan w:val="${o.span}"/>` : ""}${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ""}<w:vAlign w:val="${o.v || "top"}"/></w:tcPr>${para(text, { jc: o.jc, b: o.b, sz: o.sz, after: 0 })}</w:tc>`;
  const row = (cells, header) => `<w:tr>${header ? "<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>" : ""}${cells}</w:tr>`;
  function table(widths, rowsXml) {
    const b = ["top", "left", "bottom", "right", "insideH", "insideV"].map((k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join("");
    return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, c) => a + c, 0)}" w:type="dxa"/><w:tblBorders>${b}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${rowsXml}</w:tbl>`;
  }
  function documentXml() {
    const R = S.result; const W = [3700, 1500, 4438];
    let body = para("桃園市政府交通維持計畫初審意見表", { jc: "center", b: true, sz: 32, after: 200 });
    body += para(`案名：「${R.project}」`, { after: 60 });
    body += para(`文件類型：${R.docType}　　初審日期：${today()}`, { after: 60 });
    body += para("本表由 AI 初篩產生，請承辦人確認後使用。", { sz: 20, after: 160 });
    let rows = row(cell("審查重點", W[0], { jc: "center", b: true, fill: "D9D9D9", v: "center" }) +
      cell("是否有提供資料", W[1], { jc: "center", b: true, fill: "D9D9D9", v: "center" }) +
      cell("審查意見", W[2], { jc: "center", b: true, fill: "D9D9D9", v: "center" }), true);
    let k = 0;
    for (const sec of S.sections) {
      rows += row(cell(sec.title, W[0] + W[1] + W[2], { span: 3, b: true, fill: "F2F2F2" }));
      for (const it of sec.items) {
        const r = R.rows[k++];
        rows += row(cell(`${it.id}　${it.name}`, W[0]) + cell(r.mark, W[1], { jc: "center", v: "center" }) + cell(r.opinion, W[2]));
      }
    }
    body += table(W, rows);
    body += para("其他意見：", { b: true, before: 240, after: 80 });
    (R.others.length ? R.others : ["無。"]).forEach((o, i) => { body += para(R.others.length ? `${i + 1}、${o}` : o, { after: 60 }); });
    if (R.failed.length) body += para(`※ ${R.failed.join("、")} 分析失敗，未納入本次 AI 初審，請人工檢視。`, { sz: 20, before: 120 });
    const D = [520, 900, 900, 2300, 3018, 1000, 1000];
    body += para("附件　AI 審查明細（供承辦人核對，可刪除）", { pb: true, b: true, after: 120 });
    let drows = row(["編號", "審查項目", "頁碼", "原文引用", "意見", "信心度", "來源"].map((h, i) =>
      cell(h, D[i], { jc: "center", b: true, fill: "D9D9D9", sz: 20 })).join(""), true);
    R.details.forEach((d, i) => {
      const conf = d.confidence === "低" ? "需人工確認" : d.confidence;
      drows += row([String(i + 1), d.id, d.page, d.quote, d.opinion, conf, d.source].map((t, j) => cell(t, D[j], { sz: 20, jc: j === 0 ? "center" : undefined })).join(""));
    });
    body += R.details.length ? table(D, drows) : para("（無）");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  }
  async function buildDocx() {
    const zip = new JSZip();
    zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
    zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    zip.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    zip.file("word/styles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="標楷體" w:eastAsia="標楷體" w:hAnsi="標楷體" w:cs="標楷體"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-TW"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
    zip.file("word/document.xml", documentXml());
    return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }
  async function saveDocx() {
    const btn = $("#save"); const msg = $("#save-msg");
    if (!S.downloads) { msg.textContent = "這個環境無法下載檔案，請改用「複製意見文字」貼到 Word。"; return; }
    btn.disabled = true; msg.textContent = "產生 Word 檔中…";
    try {
      const blob = await buildDocx();
      const name = `${S.result.project.replace(/[\\/:*?"<>|\n]/g, "").slice(0, 80)}_初審意見表_AI初稿.docx`;
      await S.downloads.save({ filename: name, data: blob });
      msg.textContent = "已下載：" + name;
    } catch (e) {
      msg.textContent = e?.code === "declined" ? "已取消下載。" : "下載失敗：" + (e?.message || e?.code || e);
    } finally { btn.disabled = false; }
  }

  // ---------- 上傳 ----------
  async function handleFile(file) {
    if (S.running) return;
    if (!file || !/\.pdf$/i.test(file.name)) { notice("請選擇 PDF 檔。", "error"); return; }
    if (typeof pdfjsLib === "undefined") { notice("PDF 讀取元件載入失敗，請重新整理頁面。", "error"); return; }
    S.file = file; S.pdf = null; S.pages = []; notice(""); $("#result").hidden = true; $("#steps").hidden = true;
    $("#f-plan").textContent = "";
    $("#fileinfo").hidden = false; $("#start").disabled = true;
    $("#f-name").textContent = file.name;
    $("#f-meta").textContent = "讀取中…";
    try {
      const { pdf, pages } = await readPdf(file, (n, t) => { $("#f-meta").textContent = `讀取中… ${n} / ${t} 頁`; });
      S.pdf = pdf; S.pages = pages;
      const chars = pages.reduce((s, p) => s + p.text.length, 0);
      if (chars < 1500) { $("#f-meta").textContent = `${pages.length} 頁，幾乎沒有文字`; notice("這份 PDF 讀不到文字，可能是掃描檔。請向廠商索取可選取文字的 PDF。", "error"); return; }
      const labeled = pages.filter((p) => p.label).length;
      const nChunks = buildChunks(pages).length;
      const draw = $("#drawopt").checked && S.limits?.images ? 1 : 0;
      $("#f-meta").textContent = `${pages.length} 頁．約 ${Math.round(chars / 1000)} 千字．辨識到頁尾頁碼 ${labeled} 頁`;
      $("#f-plan").textContent = `將分 ${nChunks} 段審查，約呼叫 Claude ${nChunks + 1 + draw} 次，需時約 ${Math.max(2, nChunks * 2)}～${nChunks * 3 + 4} 分鐘，會用到您 Claude 方案的使用額度。`;
      $("#start").disabled = !S.sample;
      if (!S.sample) notice("要在 Claude（claude.ai 或 Claude App）中開啟這個網頁，才能進行 AI 審查。", "warn");
    } catch (e) {
      $("#f-meta").textContent = "讀取失敗";
      notice("無法讀取這份 PDF：" + (e?.message || e), "error");
    }
  }

  // ---------- 啟動 ----------
  async function boot() {
    try {
      S.kb = await loadKb();
      S.sections = parseItems(S.kb.items);
      S.items = S.sections.flatMap((s) => s.items);
    } catch (e) { notice(e.message, "error"); return; }
    $("#kb-count").textContent = `${S.items.length} 個審查項目`;
    if (window.claude?.use) {
      [S.sample, S.downloads] = await Promise.all([window.claude.use("sample"), window.claude.use("downloads")]);
      if (S.sample) S.limits = await S.sample.limits().catch(() => null);
    }
    $("#drawrow").hidden = !S.limits?.images;
    if (!S.sample) notice("要在 Claude（claude.ai 或 Claude App）中開啟這個網頁，才能進行 AI 審查。目前仍可讀取 PDF 預覽。", "warn");
    if (S.pages.length) $("#start").disabled = !S.sample;
  }

  const drop = $("#drop");
  $("#file").addEventListener("change", (e) => handleFile(e.target.files[0]));
  drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", (e) => { e.preventDefault(); drop.classList.remove("over"); handleFile(e.dataTransfer.files[0]); });
  $("#start").addEventListener("click", run);
  $("#stop").addEventListener("click", () => S.ctl?.abort());
  $("#save").addEventListener("click", saveDocx);
  $("#copy").addEventListener("click", async (e) => {
    try { await navigator.clipboard.writeText(plainText()); e.currentTarget.textContent = "已複製"; }
    catch (_) { e.currentTarget.textContent = "無法複製"; }
    const b = e.currentTarget; setTimeout(() => { b.textContent = "複製意見文字"; }, 1600);
  });
  $("#again").addEventListener("click", () => { $("#result").hidden = true; $("#file").value = ""; $("#fileinfo").hidden = true; $("#steps").hidden = true; scrollTo({ top: 0 }); });

  window.__jw = { boot, handleFile, S, buildDocx, checkWeekdays, buildChunks };
  boot();
}
