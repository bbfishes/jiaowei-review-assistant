// 讀取資料夾中的 Markdown 檔並顯示；常見缺失清單另做搜尋與篩選。
const SECTIONS = {
  "1": "壹、工程計畫概要", "2": "貳、施工影響範圍界定", "3": "參、週邊道路交通現況",
  "4": "肆、交通衝擊分析", "5": "伍、交通維持方案", "6": "陸、宣導措施",
  "7": "柒、復舊計畫", "8": "捌、須協助事項", "9": "玖、緊急應變及聯絡窗口",
  "10": "拾、附錄", "其他": "其他",
};

async function loadText(name) {
  const res = await fetch(encodeURI(name));
  if (!res.ok) throw new Error(`無法載入 ${name}`);
  return res.text();
}

function stripTitle(md) {
  return md.replace(/^# .*\r?\n/, "");
}

async function copyText(text, button) {
  await navigator.clipboard.writeText(text);
  const label = button.textContent;
  button.textContent = "已複製";
  button.classList.add("done");
  setTimeout(() => { button.textContent = label; button.classList.remove("done"); }, 1500);
}

function addCopyButtons(root) {
  root.querySelectorAll("pre").forEach((pre) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn small copy";
    btn.textContent = "複製";
    btn.addEventListener("click", () => copyText(pre.innerText, btn));
    pre.classList.add("has-copy");
    pre.appendChild(btn);
  });
}

async function renderMarkdownBlocks() {
  const blocks = document.querySelectorAll(".md[data-src]");
  await Promise.all([...blocks].map(async (el) => {
    try {
      let md = await loadText(el.dataset.src);
      if (el.hasAttribute("data-strip-title")) md = stripTitle(md);
      el.innerHTML = marked.parse(md);
      addCopyButtons(el);
    } catch (err) {
      el.innerHTML = `<p class="error">${err.message}</p>`;
    }
  }));
}

async function renderInstructions() {
  const pre = document.getElementById("instructions-text");
  try {
    const md = await loadText("01_專案指示.md");
    const parts = md.split(/\r?\n---\r?\n/);
    const text = (parts.length > 1 ? parts.slice(1).join("\n---\n") : md).trim();
    pre.textContent = text;
    document.getElementById("copy-instructions")
      .addEventListener("click", (e) => copyText(text, e.currentTarget));
  } catch (err) {
    pre.textContent = err.message;
  }
}

function parseDefects(md) {
  const firstSection = md.search(/^## /m);
  const intro = stripTitle(firstSection > 0 ? md.slice(0, firstSection) : "");
  const field = (chunk, name) => {
    const m = chunk.match(new RegExp(`\\*\\*${name}\\*\\*[：:]\\s*(.+)`));
    return m ? m[1].trim() : "";
  };
  const defects = md.split(/^### /m).slice(1).map((chunk) => {
    const header = chunk.split(/\r?\n/)[0].trim();          // 例：D01｜1-2 負責人聯絡資料
    const [id, rest = ""] = header.split("｜");
    const itemId = rest.split(/\s+/)[0];
    const section = itemId === "其他" ? "其他" : itemId.split("-")[0];
    return {
      id: id.trim(), item: rest.trim(), section,
      situation: field(chunk, "適用情境"), check: field(chunk, "檢查重點"),
      sample: field(chunk, "範例意見"), source: field(chunk, "出處"),
    };
  });
  return { intro, defects };
}

function escapeHtml(s) {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

function defectCard(d) {
  const card = document.createElement("article");
  card.className = "defect";
  card.innerHTML = `
    <header><span class="badge">${escapeHtml(d.id)}</span><span class="item">${escapeHtml(d.item)}</span></header>
    <p class="situation">${escapeHtml(d.situation)}</p>
    <dl>
      <dt>檢查重點</dt><dd>${escapeHtml(d.check)}</dd>
      <dt>範例意見</dt><dd class="sample">${escapeHtml(d.sample)}</dd>
    </dl>
    <footer><span>出處：${escapeHtml(d.source)}</span><button type="button" class="btn small">複製範例意見</button></footer>`;
  card.querySelector("button").addEventListener("click", (e) => copyText(d.sample, e.currentTarget));
  return card;
}

async function renderDefects() {
  const list = document.getElementById("defect-list");
  try {
    const { intro, defects } = parseDefects(await loadText("04_常見缺失清單.md"));
    document.getElementById("defects-intro").innerHTML = marked.parse(intro);
    const select = document.getElementById("defect-section");
    [...new Set(defects.map((d) => d.section))].forEach((s) => {
      select.add(new Option(SECTIONS[s] || s, s));
    });
    const search = document.getElementById("defect-search");
    const count = document.getElementById("defect-count");
    const update = () => {
      const q = search.value.trim();
      const sec = select.value;
      const shown = defects.filter((d) =>
        (!sec || d.section === sec) &&
        (!q || Object.values(d).some((v) => v.includes(q))));
      list.replaceChildren(...shown.map(defectCard));
      count.textContent = `顯示 ${shown.length} / ${defects.length} 條`;
    };
    search.addEventListener("input", update);
    select.addEventListener("change", update);
    update();
  } catch (err) {
    list.innerHTML = `<p class="error">${err.message}</p>`;
  }
}

document.addEventListener("DOMContentLoaded", () => {
  renderMarkdownBlocks();
  renderInstructions();
  renderDefects();
});
