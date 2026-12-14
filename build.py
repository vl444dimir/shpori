import html
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

DOCX_PATH = Path(__file__).parent / "Шпаргалки_Количественные_методы_полный_текст_компакт.docx"
OUT_PATH = Path(__file__).parent / "index.html"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
VAL_ATTR = f"{{{W_NS}}}val"
ASCII_ATTR = f"{{{W_NS}}}ascii"


def is_flag_on(rpr, tag: str) -> bool:
    if rpr is None:
        return False
    el = rpr.find(f"w:{tag}", NS)
    if el is None:
        return False
    val = el.attrib.get(VAL_ATTR, "1")
    return val.lower() not in ("0", "false")


def is_mono_run(rpr) -> bool:
    if rpr is None:
        return False
    rf = rpr.find("w:rFonts", NS)
    if rf is None:
        return False
    font = rf.attrib.get(ASCII_ATTR, "").lower()
    return any(k in font for k in ("consolas", "courier", "mono"))


def extract_pieces(p_el):
    """Return list of (text, bold, italic, is_br, is_mono) for a <w:p>."""
    pieces = []
    for r in p_el.findall("w:r", NS):
        rpr = r.find("w:rPr", NS)
        bold = is_flag_on(rpr, "b")
        italic = is_flag_on(rpr, "i")
        mono = is_mono_run(rpr)
        for sub in r:
            tag = sub.tag.split("}")[-1]
            if tag == "t" and sub.text:
                pieces.append((sub.text, bold, italic, False, mono))
            elif tag == "br":
                pieces.append(("\n", False, False, True, mono))
            elif tag == "tab":
                pieces.append(("\t", bold, italic, False, mono))
    return pieces


def render_styled_pieces(pieces) -> str:
    """Coalesce adjacent pieces with identical (bold, italic) and render to HTML."""
    merged = []
    for text, bold, italic, is_br in pieces:
        if is_br:
            merged.append(("\n", False, False, True))
            continue
        if not text:
            continue
        if merged and not merged[-1][3] and merged[-1][1] == bold and merged[-1][2] == italic:
            prev_t, pb, pi, _ = merged[-1]
            merged[-1] = (prev_t + text, pb, pi, False)
        else:
            merged.append((text, bold, italic, False))

    out = []
    for text, bold, italic, is_br in merged:
        if is_br:
            out.append("<br>")
            continue
        esc = html.escape(text)
        if bold and italic:
            out.append(f"<strong><em>{esc}</em></strong>")
        elif bold:
            out.append(f"<strong>{esc}</strong>")
        elif italic:
            out.append(f"<em>{esc}</em>")
        else:
            out.append(esc)
    return "".join(out).strip()


def trim_segment(seg):
    """Strip leading/trailing whitespace from a segment of (text, bold, italic, is_br)."""
    seg = list(seg)
    while seg and not seg[0][3] and seg[0][0].strip() == "":
        seg.pop(0)
    while seg and not seg[-1][3] and seg[-1][0].strip() == "":
        seg.pop()
    if seg and not seg[0][3]:
        t, b, i, br = seg[0]
        seg[0] = (t.lstrip(), b, i, br)
    if seg and not seg[-1][3]:
        t, b, i, br = seg[-1]
        seg[-1] = (t.rstrip(), b, i, br)
    return seg


def render_paragraph(p_el) -> str:
    pieces = extract_pieces(p_el)
    if not pieces:
        return ""

    # Check if monospace diagram paragraph
    non_ws = [p for p in pieces if not p[3] and p[0].strip()]
    if non_ws and sum(1 for p in non_ws if p[4]) >= len(non_ws) * 0.6:
        raw = "".join(p[0] for p in pieces).strip("\n")
        return f'<pre class="diagram">{html.escape(raw)}</pre>'

    # Split on inline bullet character '•' safely before HTML wrapping
    segments = [[]]
    for text, bold, italic, is_br, _mono in pieces:
        if is_br:
            segments[-1].append((text, bold, italic, True))
            continue
        if "•" in text:
            parts = text.split("•")
            if parts[0]:
                segments[-1].append((parts[0], bold, italic, False))
            for part in parts[1:]:
                segments.append([])
                if part:
                    segments[-1].append((part, bold, italic, False))
        else:
            segments[-1].append((text, bold, italic, False))

    html_blocks = []
    if len(segments) == 1:
        seg = trim_segment(segments[0])
        rendered = render_styled_pieces(seg)
        if rendered:
            html_blocks.append(f"<p>{rendered}</p>")
    else:
        intro = trim_segment(segments[0])
        intro_html = render_styled_pieces(intro)
        if intro_html:
            html_blocks.append(f"<p>{intro_html}</p>")
        items = []
        for s in segments[1:]:
            s_trimmed = trim_segment(s)
            item_html = render_styled_pieces(s_trimmed)
            if item_html:
                items.append(f"<li>{item_html}</li>")
        if items:
            html_blocks.append('<ul class="ans-list">' + "".join(items) + "</ul>")

    return "".join(html_blocks)


def render_nested_table(tbl_el) -> str:
    rows = tbl_el.findall("w:tr", NS)
    if not rows:
        return ""

    def render_cell(tc):
        parts = []
        for p in tc.findall("w:p", NS):
            pcs = [(t, b, i, br) for (t, b, i, br, _m) in extract_pieces(p)]
            r = render_styled_pieces(trim_segment(pcs))
            if r:
                parts.append(r)
        return "<br>".join(parts)

    thead_cells = [f"<th>{render_cell(tc)}</th>" for tc in rows[0].findall("w:tc", NS)]
    thead = "<thead><tr>" + "".join(thead_cells) + "</tr></thead>"

    body_rows = []
    for tr in rows[1:]:
        tds = [f"<td>{render_cell(tc)}</td>" for tc in tr.findall("w:tc", NS)]
        body_rows.append("<tr>" + "".join(tds) + "</tr>")
    tbody = "<tbody>" + "".join(body_rows) + "</tbody>"

    return f'<div class="table-wrap"><table>{thead}{tbody}</table></div>'


def parse_docx(path: Path):
    with zipfile.ZipFile(path) as z:
        xml_data = z.read("word/document.xml")
    root = ET.fromstring(xml_data)
    body = root.find("w:body", NS)

    questions = []
    for idx, tbl in enumerate(body.findall("w:tbl", NS), 1):
        tc = tbl.find(".//w:tc", NS)
        children = list(tc)
        title_p = None
        body_blocks = []
        plain_parts = []

        for ch in children:
            tag = ch.tag.split("}")[-1]
            if tag == "p":
                txt = "".join(ch.itertext()).strip()
                if title_p is None and txt:
                    title_p = txt
                    continue
                if txt:
                    plain_parts.append(txt)
                rendered = render_paragraph(ch)
                if rendered:
                    body_blocks.append(rendered)
            elif tag == "tbl":
                plain_parts.append(" ".join("".join(ch.itertext()).split()))
                rendered = render_nested_table(ch)
                if rendered:
                    body_blocks.append(rendered)

        m = re.match(r"^Вопрос\s+(\d+)\.\s*(.*)$", title_p or "", re.S)
        q_num = int(m.group(1)) if m else idx
        q_title = m.group(2).strip() if m else (title_p or f"Вопрос {idx}")

        questions.append(
            {
                "num": q_num,
                "title": q_title,
                "html": "".join(body_blocks),
                "plain": (q_title + " " + " ".join(plain_parts)).lower(),
            }
        )

    tickets = []
    for i in range(0, len(questions), 2):
        pair = questions[i : i + 2]
        tickets.append(
            {
                "id": i // 2 + 1,
                "questions": pair,
            }
        )
    return tickets


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#f5f5f7" id="meta-theme">
<title>Билеты · Количественные методы</title>
<style>
:root {
  --bg: #f5f5f7;
  --surface: #ffffff;
  --surface-2: #eceef2;
  --text: #111318;
  --muted: #5a6070;
  --border: #d8dce4;
  --accent: #1d4ed8;
  --accent-soft: #e8efff;
  --accent-text: #1e3a8a;
  --code-bg: #f0f2f7;
  --shadow: 0 2px 8px rgba(16, 24, 40, 0.06);
  --fs: 18px;
  --radius: 16px;
}

[data-theme="dark"] {
  --bg: #0e1116;
  --surface: #171c24;
  --surface-2: #222936;
  --text: #f1f5f9;
  --muted: #9aa4b5;
  --border: #2c3444;
  --accent: #60a5fa;
  --accent-soft: #1b2a44;
  --accent-text: #bfdbfe;
  --code-bg: #11161f;
  --shadow: 0 2px 10px rgba(0, 0, 0, 0.35);
}

*, *::before, *::after {
  box-sizing: border-box;
  -webkit-tap-highlight-color: transparent;
}

html {
  scroll-behavior: smooth;
}

body {
  margin: 0;
  background: var(--bg);
  color: var(--text);
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
  font-size: var(--fs);
  line-height: 1.55;
  min-height: 100vh;
  padding-bottom: env(safe-area-inset-bottom);
}

button, a, input {
  font: inherit;
  color: inherit;
  touch-action: manipulation;
}

.wrap {
  max-width: 920px;
  margin: 0 auto;
  padding: 14px 14px 40px;
}

/* Header */
.topbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-bottom: 14px;
}

.brand {
  font-size: 20px;
  font-weight: 800;
  letter-spacing: -0.02em;
  line-height: 1.2;
}

.brand small {
  display: block;
  font-size: 13px;
  font-weight: 500;
  color: var(--muted);
}

.controls {
  display: flex;
  gap: 8px;
  flex-shrink: 0;
}

.ctrl-btn {
  min-width: 52px;
  height: 52px;
  padding: 0 12px;
  border-radius: 14px;
  border: 1.5px solid var(--border);
  background: var(--surface);
  font-size: 17px;
  font-weight: 700;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  box-shadow: var(--shadow);
  user-select: none;
}

.ctrl-btn:active {
  transform: scale(0.96);
  background: var(--surface-2);
}

/* Search */
.search-box {
  position: relative;
  margin-bottom: 16px;
}

.search-input {
  width: 100%;
  height: 58px;
  padding: 0 56px 0 18px;
  border-radius: var(--radius);
  border: 2px solid var(--border);
  background: var(--surface);
  font-size: 18px;
  outline: none;
  box-shadow: var(--shadow);
}

.search-input:focus {
  border-color: var(--accent);
}

.search-clear {
  position: absolute;
  right: 6px;
  top: 50%;
  transform: translateY(-50%);
  width: 46px;
  height: 46px;
  border: none;
  border-radius: 12px;
  background: var(--surface-2);
  font-size: 24px;
  font-weight: 700;
  cursor: pointer;
  display: none;
  align-items: center;
  justify-content: center;
}

.search-clear.visible {
  display: flex;
}

.search-clear:active {
  transform: translateY(-50%) scale(0.94);
}

.search-status {
  margin: -6px 0 14px 4px;
  font-size: 15px;
  color: var(--muted);
}

/* Ticket grid */
.grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 14px;
}

@media (min-width: 680px) {
  .grid {
    grid-template-columns: repeat(4, minmax(0, 1fr));
  }
}

.grid.searching {
  grid-template-columns: 1fr;
}

.ticket-btn {
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  justify-content: center;
  gap: 4px;
  width: 100%;
  min-height: 92px;
  padding: 16px 18px;
  border-radius: var(--radius);
  border: 2px solid var(--border);
  background: var(--surface);
  text-align: left;
  cursor: pointer;
  box-shadow: var(--shadow);
  transition: border-color 0.12s ease, transform 0.08s ease;
}

.ticket-btn:hover {
  border-color: var(--accent);
}

.ticket-btn:active {
  transform: scale(0.97);
  background: var(--accent-soft);
  border-color: var(--accent);
}

.ticket-num {
  font-size: 24px;
  font-weight: 800;
  line-height: 1.15;
  letter-spacing: -0.02em;
}

.ticket-sub {
  font-size: 15px;
  font-weight: 600;
  color: var(--accent);
}

.ticket-preview {
  margin-top: 8px;
  padding-top: 8px;
  border-top: 1px solid var(--border);
  width: 100%;
  font-size: 15px;
  line-height: 1.4;
  color: var(--muted);
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.ticket-preview b {
  color: var(--text);
}

.empty-state {
  text-align: center;
  padding: 40px 20px;
  color: var(--muted);
  font-size: 18px;
  background: var(--surface);
  border-radius: var(--radius);
  border: 1.5px solid var(--border);
}

/* Ticket detail view */
.sticky-nav {
  position: sticky;
  top: 0;
  z-index: 20;
  background: var(--bg);
  padding: 10px 14px;
  border-bottom: 1.5px solid var(--border);
}

.sticky-inner {
  max-width: 920px;
  margin: 0 auto;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 10px;
}

.back-btn {
  height: 56px;
  padding: 0 20px;
  border-radius: 14px;
  border: 2px solid var(--accent);
  background: var(--accent);
  color: #ffffff;
  font-size: 18px;
  font-weight: 700;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

[data-theme="dark"] .back-btn {
  color: #0b1220;
}

.back-btn:active {
  transform: scale(0.97);
  opacity: 0.9;
}

.ticket-heading {
  font-size: 22px;
  font-weight: 800;
  margin-right: auto;
  padding: 0 4px;
}

.jump-group {
  display: flex;
  gap: 8px;
  flex: 1 1 auto;
  justify-content: flex-end;
}

.jump-btn {
  min-width: 76px;
  height: 52px;
  padding: 0 16px;
  border-radius: 14px;
  border: 1.5px solid var(--border);
  background: var(--surface);
  font-size: 17px;
  font-weight: 700;
  cursor: pointer;
  flex: 1 1 0;
  max-width: 140px;
}

.jump-btn:active {
  transform: scale(0.96);
  background: var(--accent-soft);
  border-color: var(--accent);
}

/* Question cards */
.q-card {
  background: var(--surface);
  border: 1.5px solid var(--border);
  border-radius: var(--radius);
  padding: 20px 18px;
  margin-bottom: 18px;
  box-shadow: var(--shadow);
  scroll-margin-top: 130px;
}

@media (min-width: 640px) {
  .q-card {
    padding: 26px 28px;
  }
}

.q-badge {
  display: inline-block;
  padding: 6px 14px;
  border-radius: 10px;
  background: var(--accent-soft);
  color: var(--accent-text);
  font-size: 15px;
  font-weight: 800;
  margin-bottom: 10px;
}

.q-title {
  margin: 0 0 16px;
  font-size: calc(var(--fs) * 1.18);
  font-weight: 800;
  line-height: 1.35;
  color: var(--text);
}

.q-body {
  font-size: var(--fs);
  line-height: 1.62;
  overflow-wrap: anywhere;
}

.q-body p {
  margin: 0 0 12px;
}

.q-body p:last-child {
  margin-bottom: 0;
}

.ans-list {
  margin: 10px 0 14px;
  padding-left: 22px;
}

.ans-list li {
  margin-bottom: 10px;
}

.ans-list li:last-child {
  margin-bottom: 0;
}

.diagram {
  margin: 14px 0;
  padding: 14px 16px;
  border-radius: 12px;
  background: var(--code-bg);
  border: 1px solid var(--border);
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: calc(var(--fs) * 0.82);
  line-height: 1.45;
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
}

.table-wrap {
  margin: 14px 0;
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
  border: 1px solid var(--border);
  border-radius: 12px;
}

.table-wrap table {
  width: 100%;
  border-collapse: collapse;
  font-size: calc(var(--fs) * 0.88);
  min-width: 460px;
}

.table-wrap th,
.table-wrap td {
  padding: 10px 12px;
  border-bottom: 1px solid var(--border);
  border-right: 1px solid var(--border);
  text-align: left;
  vertical-align: top;
}

.table-wrap th:last-child,
.table-wrap td:last-child {
  border-right: none;
}

.table-wrap tr:last-child td {
  border-bottom: none;
}

.table-wrap thead th {
  background: var(--surface-2);
  font-weight: 700;
}

/* Bottom navigation */
.bottom-nav {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 12px;
  margin-top: 20px;
}

.nav-big {
  min-height: 64px;
  padding: 12px 16px;
  border-radius: var(--radius);
  border: 2px solid var(--border);
  background: var(--surface);
  font-size: 18px;
  font-weight: 700;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  text-align: center;
  box-shadow: var(--shadow);
}

.nav-big:active {
  transform: scale(0.97);
  background: var(--accent-soft);
  border-color: var(--accent);
}

.nav-big:disabled {
  opacity: 0.35;
  cursor: default;
}

.top-btn {
  grid-column: 1 / -1;
  min-height: 58px;
  background: var(--surface-2);
}

.hidden {
  display: none !important;
}
</style>
</head>
<body>

<!-- HOME VIEW -->
<div id="home-view" class="wrap">
  <header class="topbar">
    <div class="brand">
      Билеты
      <small>Количественные методы · 20 билетов</small>
    </div>
    <div class="controls">
      <button type="button" class="ctrl-btn" id="btn-fs-dec" aria-label="Уменьшить шрифт">A−</button>
      <button type="button" class="ctrl-btn" id="btn-fs-inc" aria-label="Увеличить шрифт">A+</button>
      <button type="button" class="ctrl-btn" id="btn-theme" aria-label="Сменить тему">☀️</button>
    </div>
  </header>

  <div class="search-box">
    <input
      type="search"
      id="search-input"
      class="search-input"
      placeholder="Поиск: номер билета, вопроса или слово..."
      autocomplete="off"
      spellcheck="false"
    >
    <button type="button" id="search-clear" class="search-clear" aria-label="Очистить поиск">×</button>
  </div>

  <div id="search-status" class="search-status hidden"></div>
  <main id="ticket-grid" class="grid" aria-label="Список билетов"></main>
</div>

<!-- TICKET VIEW -->
<div id="ticket-view" class="hidden">
  <div class="sticky-nav">
    <div class="sticky-inner">
      <button type="button" class="back-btn" id="btn-back">← Все билеты</button>
      <div class="ticket-heading" id="ticket-heading"></div>
      <div class="jump-group">
        <button type="button" class="jump-btn" id="btn-jump-1"></button>
        <button type="button" class="jump-btn" id="btn-jump-2"></button>
      </div>
    </div>
  </div>

  <div class="wrap">
    <div id="ticket-content"></div>
    <nav class="bottom-nav" aria-label="Навигация по билетам">
      <button type="button" class="nav-big" id="btn-prev"></button>
      <button type="button" class="nav-big" id="btn-next"></button>
      <button type="button" class="nav-big top-btn" id="btn-top">↑ Наверх</button>
    </nav>
  </div>
</div>

<script>
const TICKETS = __DATA_JSON__;

(function () {
  const homeView = document.getElementById("home-view");
  const ticketView = document.getElementById("ticket-view");
  const grid = document.getElementById("ticket-grid");
  const searchInput = document.getElementById("search-input");
  const searchClear = document.getElementById("search-clear");
  const searchStatus = document.getElementById("search-status");

  const ticketHeading = document.getElementById("ticket-heading");
  const ticketContent = document.getElementById("ticket-content");
  const btnBack = document.getElementById("btn-back");
  const btnJump1 = document.getElementById("btn-jump-1");
  const btnJump2 = document.getElementById("btn-jump-2");
  const btnPrev = document.getElementById("btn-prev");
  const btnNext = document.getElementById("btn-next");
  const btnTop = document.getElementById("btn-top");

  const btnTheme = document.getElementById("btn-theme");
  const btnFsDec = document.getElementById("btn-fs-dec");
  const btnFsInc = document.getElementById("btn-fs-inc");
  const metaTheme = document.getElementById("meta-theme");

  // Preferences: Theme
  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    btnTheme.textContent = theme === "dark" ? "☀️" : "🌙";
    metaTheme.setAttribute("content", theme === "dark" ? "#0e1116" : "#f5f5f7");
    try { localStorage.setItem("shpori_theme", theme); } catch (_) {}
  }

  let savedTheme = null;
  try { savedTheme = localStorage.getItem("shpori_theme"); } catch (_) {}
  if (!savedTheme) {
    savedTheme = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  }
  applyTheme(savedTheme);

  btnTheme.addEventListener("click", () => {
    const cur = document.documentElement.getAttribute("data-theme");
    applyTheme(cur === "dark" ? "light" : "dark");
  });

  // Preferences: Font Size
  let fontSize = 18;
  try {
    const savedFs = parseInt(localStorage.getItem("shpori_fs"), 10);
    if (savedFs >= 15 && savedFs <= 26) fontSize = savedFs;
  } catch (_) {}

  function applyFs(px) {
    fontSize = Math.max(15, Math.min(26, px));
    document.documentElement.style.setProperty("--fs", fontSize + "px");
    try { localStorage.setItem("shpori_fs", String(fontSize)); } catch (_) {}
  }
  applyFs(fontSize);

  btnFsDec.addEventListener("click", () => applyFs(fontSize - 2));
  btnFsInc.addEventListener("click", () => applyFs(fontSize + 2));

  // Escape helper
  function escHtml(str) {
    return str.replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    })[c]);
  }

  // Render Grid
  function renderGrid(query) {
    const q = (query || "").trim().toLowerCase();
    const isSearching = q.length > 0;
    searchClear.classList.toggle("visible", isSearching);
    grid.classList.toggle("searching", isSearching);

    const filtered = isSearching
      ? TICKETS.filter((t) => {
          if (String(t.id) === q || ("билет " + t.id).includes(q)) return true;
          return t.questions.some(
            (item) => String(item.num) === q || ("вопрос " + item.num).includes(q) || item.plain.includes(q)
          );
        })
      : TICKETS;

    if (isSearching) {
      searchStatus.classList.remove("hidden");
      searchStatus.textContent = "Найдено билетов: " + filtered.length;
    } else {
      searchStatus.classList.add("hidden");
    }

    if (filtered.length === 0) {
      grid.innerHTML = '<div class="empty-state">Ничего не найдено. Попробуйте другое слово или номер.</div>';
      return;
    }

    const frag = document.createDocumentFragment();
    for (const t of filtered) {
      const q1 = t.questions[0];
      const q2 = t.questions[1];
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "ticket-btn";
      btn.dataset.id = String(t.id);

      let inner =
        '<span class="ticket-num">Билет ' + t.id + "</span>" +
        '<span class="ticket-sub">Вопросы ' + q1.num + (q2 ? " и " + q2.num : "") + "</span>";

      if (isSearching) {
        inner += '<span class="ticket-preview">';
        for (const item of t.questions) {
          inner += "<span><b>В. " + item.num + ".</b> " + escHtml(item.title) + "</span>";
        }
        inner += "</span>";
      }

      btn.innerHTML = inner;
      frag.appendChild(btn);
    }
    grid.innerHTML = "";
    grid.appendChild(frag);
  }

  grid.addEventListener("click", (e) => {
    const btn = e.target.closest(".ticket-btn");
    if (!btn) return;
    location.hash = "bilet-" + btn.dataset.id;
  });

  searchInput.addEventListener("input", () => renderGrid(searchInput.value));
  searchClear.addEventListener("click", () => {
    searchInput.value = "";
    renderGrid("");
    searchInput.focus();
  });

  // Render Ticket Detail
  let currentTicketId = null;

  function showTicket(id) {
    const ticket = TICKETS.find((t) => t.id === id);
    if (!ticket) {
      showHome();
      return;
    }
    currentTicketId = id;
    homeView.classList.add("hidden");
    ticketView.classList.remove("hidden");

    ticketHeading.textContent = "Билет " + ticket.id;

    const q1 = ticket.questions[0];
    const q2 = ticket.questions[1];
    btnJump1.textContent = "В. " + q1.num;
    btnJump1.onclick = () => {
      const el = document.getElementById("q-" + q1.num);
      if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
    };
    if (q2) {
      btnJump2.classList.remove("hidden");
      btnJump2.textContent = "В. " + q2.num;
      btnJump2.onclick = () => {
        const el = document.getElementById("q-" + q2.num);
        if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
      };
    } else {
      btnJump2.classList.add("hidden");
    }

    let htmlStr = "";
    for (const q of ticket.questions) {
      htmlStr +=
        '<article class="q-card" id="q-' + q.num + '">' +
        '<div class="q-badge">Вопрос ' + q.num + "</div>" +
        '<h2 class="q-title">' + escHtml(q.title) + "</h2>" +
        '<div class="q-body">' + q.html + "</div>" +
        "</article>";
    }
    ticketContent.innerHTML = htmlStr;

    btnPrev.disabled = id <= 1;
    btnPrev.textContent = id > 1 ? "← Билет " + (id - 1) : "← Начало";
    btnNext.disabled = id >= TICKETS.length;
    btnNext.textContent = id < TICKETS.length ? "Билет " + (id + 1) + " →" : "Конец →";

    window.scrollTo({ top: 0, behavior: "instant" });
  }

  function showHome() {
    currentTicketId = null;
    ticketView.classList.add("hidden");
    homeView.classList.remove("hidden");
    ticketContent.innerHTML = "";
  }

  btnBack.addEventListener("click", () => {
    if (location.hash) {
      history.pushState("", document.title, window.location.pathname + window.location.search);
    }
    showHome();
    window.scrollTo({ top: 0, behavior: "instant" });
  });

  btnPrev.addEventListener("click", () => {
    if (currentTicketId > 1) location.hash = "bilet-" + (currentTicketId - 1);
  });

  btnNext.addEventListener("click", () => {
    if (currentTicketId < TICKETS.length) location.hash = "bilet-" + (currentTicketId + 1);
  });

  btnTop.addEventListener("click", () => {
    window.scrollTo({ top: 0, behavior: "smooth" });
  });

  // Hash routing
  function handleRoute() {
    const m = /^#bilet-(\d+)$/.exec(location.hash);
    if (m) {
      showTicket(parseInt(m[1], 10));
    } else {
      showHome();
    }
  }

  window.addEventListener("hashchange", handleRoute);
  renderGrid("");
  handleRoute();
})();
</script>
</body>
</html>
"""


def main():
    tickets = parse_docx(DOCX_PATH)
    data_json = json.dumps(tickets, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    output_html = HTML_TEMPLATE.replace("__DATA_JSON__", data_json)
    OUT_PATH.write_text(output_html, encoding="utf-8")
    total_q = sum(len(t["questions"]) for t in tickets)
    print(f"Generated {OUT_PATH.name}: {len(tickets)} tickets, {total_q} questions, {len(output_html.encode('utf-8'))} bytes")


if __name__ == "__main__":
    main()
