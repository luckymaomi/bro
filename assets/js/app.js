/** 首页只渲染 ALL_DOCS.md 大礼包；顶栏一键下载合集。 */
import { validateManifest } from "./catalog.mjs";
import { localPackPrompt } from "./knowledge-pack.mjs";

const MANIFEST_URL = new URL("../../manifest.json", import.meta.url);
const DEFAULT_PACK = "ALL_DOCS.md";

const els = {
  brand: document.querySelector("[data-brand]"),
  content: document.querySelector("[data-content]"),
  status: document.querySelector("[data-status]"),
  packPrompt: document.querySelector("[data-pack-prompt]"),
  pack: document.querySelector("[data-pack-download]"),
  packCopy: document.querySelector("[data-pack-copy]"),
  findInput: document.querySelector("[data-page-find]"),
};

let manifest = null;
const cache = new Map();

function setStatus(text) {
  if (els.status) els.status.textContent = text || "";
}

async function fetchText(path) {
  const url = new URL(path, document.baseURI);
  const res = await fetch(url);
  if (!res.ok) throw new Error(`加载失败：${res.status}`);
  return res.text();
}

async function loadRaw(path) {
  const cached = cache.get(path);
  if (cached !== undefined) return cached;
  const request = fetchText(path)
    .then((text) => {
      cache.set(path, text);
      return text;
    })
    .catch((err) => {
      cache.delete(path);
      throw err;
    });
  cache.set(path, request);
  return request;
}

function wrapTables(root) {
  root.querySelectorAll("table").forEach((table) => {
    if (table.parentElement?.classList.contains("table-wrap")) return;
    const wrapper = document.createElement("div");
    wrapper.className = "table-wrap";
    table.parentNode?.insertBefore(wrapper, table);
    wrapper.appendChild(table);
  });
}

function triggerDownload(filename, text) {
  const blob = new Blob([text], { type: "text/markdown;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

async function copyText(text) {
  if (navigator.clipboard?.writeText) {
    await navigator.clipboard.writeText(text);
    return;
  }
  const area = document.createElement("textarea");
  area.value = text;
  area.setAttribute("readonly", "");
  area.style.position = "fixed";
  area.style.left = "-9999px";
  document.body.appendChild(area);
  area.select();
  document.execCommand("copy");
  area.remove();
}

async function flashButton(button, okText, failText, restore) {
  const prev = restore || button.textContent;
  try {
    button.textContent = okText;
  } catch {
    button.textContent = failText;
  }
  window.setTimeout(() => {
    button.textContent = prev;
  }, 1200);
}

function syncThemeButtons() {
  if (!window.BroTheme) return;
  const isDark = window.BroTheme.getTheme() === "dark";
  const label = isDark ? "切换到白天模式" : "切换到暗夜模式";
  document.querySelectorAll("[data-theme-toggle]").forEach((button) => {
    button.setAttribute("aria-label", label);
    button.setAttribute("aria-pressed", String(isDark));
    button.title = label;
  });
}

function packPath() {
  const fromManifest = typeof manifest?.packFile === "string" ? manifest.packFile.trim() : "";
  return fromManifest || DEFAULT_PACK;
}

async function renderPack() {
  els.content.textContent = "正在加载大礼包...";
  const path = packPath();
  const markdown = await loadRaw(path);
  const body = document.createElement("div");
  body.className = "memo-body";
  body.innerHTML = DOMPurify.sanitize(marked.parse(markdown, { gfm: true, breaks: false }));
  els.content.replaceChildren(body);
  wrapTables(els.content);
  document.title = `${manifest?.name || "小弟"} · ${path}`;
}

function clearFindMarks(root) {
  root.querySelectorAll("mark[data-page-find-hit]").forEach((mark) => {
    const parent = mark.parentNode;
    if (!parent) return;
    parent.replaceChild(document.createTextNode(mark.textContent || ""), mark);
    parent.normalize();
  });
}

function findInPage(query) {
  const root = els.content;
  if (!root) return;
  clearFindMarks(root);
  const q = String(query || "").trim();
  if (!q) {
    setStatus("");
    return;
  }
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const needle = q.toLowerCase();
  let hits = 0;
  const nodes = [];
  while (walker.nextNode()) nodes.push(walker.currentNode);
  for (const node of nodes) {
    const text = node.nodeValue || "";
    const lower = text.toLowerCase();
    let from = 0;
    let idx = lower.indexOf(needle, from);
    if (idx === -1) continue;
    const frag = document.createDocumentFragment();
    while (idx !== -1) {
      if (idx > from) frag.appendChild(document.createTextNode(text.slice(from, idx)));
      const mark = document.createElement("mark");
      mark.dataset.pageFindHit = "1";
      mark.textContent = text.slice(idx, idx + q.length);
      frag.appendChild(mark);
      hits += 1;
      from = idx + q.length;
      idx = lower.indexOf(needle, from);
    }
    if (from < text.length) frag.appendChild(document.createTextNode(text.slice(from)));
    node.parentNode?.replaceChild(frag, node);
  }
  const first = root.querySelector("mark[data-page-find-hit]");
  if (first) first.scrollIntoView({ block: "center", behavior: "smooth" });
  setStatus(hits ? `页内找到 ${hits} 处` : "页内无匹配");
}

async function packDownload() {
  if (!els.pack) return;
  els.pack.disabled = true;
  els.pack.setAttribute("aria-busy", "true");
  try {
    const path = packPath();
    triggerDownload(path.split("/").at(-1) || "ALL_DOCS.md", await loadRaw(path));
    setStatus("");
  } catch (error) {
    setStatus(error instanceof Error ? error.message : "下载失败");
  } finally {
    els.pack.disabled = false;
    els.pack.removeAttribute("aria-busy");
  }
}

function fillPackPrompt() {
  if (!manifest || !els.packPrompt) return;
  els.packPrompt.value = localPackPrompt(manifest);
}

async function packCopyPrompt() {
  if (!manifest) return;
  try {
    await copyText(localPackPrompt(manifest));
    if (els.packPrompt) {
      els.packPrompt.focus();
      els.packPrompt.select();
    }
    if (els.packCopy) await flashButton(els.packCopy, "已复制", "失败", "复制");
    setStatus("");
  } catch (err) {
    console.error(err);
    setStatus("复制失败");
  }
}

async function boot() {
  try {
    const res = await fetch(MANIFEST_URL);
    if (!res.ok) throw new Error(`清单加载失败：${res.status}`);
    manifest = validateManifest(await res.json());
    if (els.brand) els.brand.textContent = manifest.name || "小弟";
    fillPackPrompt();
    await renderPack();
  } catch (err) {
    els.content.textContent = err instanceof Error ? err.message : String(err);
  }
}

document.querySelectorAll("[data-theme-toggle]").forEach((button) => {
  button.addEventListener("click", () => {
    window.BroTheme?.toggleTheme();
  });
});
window.addEventListener("bro:themechange", syncThemeButtons);
syncThemeButtons();

els.pack?.addEventListener("click", () => {
  void packDownload();
});
els.packCopy?.addEventListener("click", () => {
  void packCopyPrompt();
});
els.packPrompt?.addEventListener("focus", () => els.packPrompt.select());
els.packPrompt?.addEventListener("click", () => els.packPrompt.select());
els.findInput?.addEventListener("keydown", (event) => {
  if (event.key === "Enter") {
    event.preventDefault();
    findInPage(els.findInput.value);
  }
});
els.findInput?.addEventListener("input", () => {
  if (!els.findInput.value.trim()) {
    clearFindMarks(els.content);
    setStatus("");
  }
});

boot();
