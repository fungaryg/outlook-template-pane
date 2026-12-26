(() => {
  "use strict";

  const STORAGE_KEY_ITEMS = "otp_items_v1";
  const STORAGE_KEY_PREFS = "otp_prefs_v1";
  const STORAGE_KEY_VARS = "otp_vars_v1";

  const DEFAULT_PREFS = {
    useCustomStyle: true,
    fontFamily: "Calibri,Arial,Microsoft YaHei,sans-serif",
    customFont: "",
    fontSize: "11pt",
    color: "#000000",
    lineHeight: "1.3",
    paragraphGap: "0pt",
    insertMode: "cursor", // cursor | prepend | replace
    prependBlankLines: "1", // 0 | 1 | 2
    dateFormat: "YYYY-MM-DD",
    density: "normal", // normal | compact
    autoAppendSign: false,
    signItemId: "",
    fillSubject: true,
    fillCc: false,
    theme: "auto" // auto | light | dark
  };

  let isOutlookHost = false;
  let items = [];
  let prefs = { ...DEFAULT_PREFS };
  let lastVars = {}; // remembered variable values across templates
  let filterKind = "all";
  let filterTag = "ALL";
  let searchQuery = "";
  let currentView = "viewList";
  let kbIndex = -1;
  let editingItemId = null;
  let activeVarsSubmit = null;
  let lastDeleted = null; // { item, index }
  let pendingNewSeed = [];
  let toastTimer = null;
  let ctxMenuEl = null;

  const $ = (id) => document.getElementById(id);

  // ---------- Utilities ----------
  function uid() {
    return "tpl_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 7);
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatDate(date, fmt) {
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, "0");
    const d = String(date.getDate()).padStart(2, "0");
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    if (fmt === "DD MMM YYYY") return `${d} ${months[date.getMonth()]} ${y}`;
    if (fmt === "DD/MM/YYYY") return `${d}/${m}/${y}`;
    return `${y}-${m}-${d}`;
  }

  function formatTime(date) {
    const hh = String(date.getHours()).padStart(2, "0");
    const mm = String(date.getMinutes()).padStart(2, "0");
    return `${hh}:${mm}`;
  }

  function normalizeItem(raw, fallbackSource = "user") {
    return {
      id: raw.id || uid(),
      name: String(raw.name || "未命名").trim(),
      tag: String(raw.tag || "未分类").trim(),
      kind: raw.kind === "snip" ? "snip" : "tpl",
      subject: String(raw.subject || ""),
      cc: String(raw.cc || ""),
      body: String(raw.body || ""),
      isHtml: Boolean(raw.isHtml),
      starred: Boolean(raw.starred),
      useCount: Number(raw.useCount || 0),
      lastUsed: Number(raw.lastUsed || 0),
      source: raw.source || fallbackSource
    };
  }

  function seedToItems() {
    const seed = Array.isArray(window.SEED) ? window.SEED : [];
    return seed.map((s, idx) =>
      normalizeItem(
        {
          ...s,
          id: "seed_" + idx + "_" + String(s.name || "").replace(/\W+/g, "_").slice(0, 20),
          source: "seed"
        },
        "seed"
      )
    );
  }

  function loadState() {
    try {
      const savedPrefs = JSON.parse(localStorage.getItem(STORAGE_KEY_PREFS) || "null");
      if (savedPrefs && typeof savedPrefs === "object") {
        prefs = { ...DEFAULT_PREFS, ...savedPrefs };
        if (prefs.fontFamily && prefs.fontFamily !== "custom") {
          prefs.fontFamily = sanitizeFontStack(prefs.fontFamily);
        }
        if (prefs.customFont) {
          prefs.customFont = sanitizeFontStack(prefs.customFont);
        }
      }
    } catch (_) {
      prefs = { ...DEFAULT_PREFS };
    }

    try {
      const savedVars = JSON.parse(localStorage.getItem(STORAGE_KEY_VARS) || "null");
      if (savedVars && typeof savedVars === "object") {
        lastVars = savedVars;
      }
    } catch (_) {
      lastVars = {};
    }

    try {
      const savedItems = JSON.parse(localStorage.getItem(STORAGE_KEY_ITEMS) || "null");
      if (Array.isArray(savedItems) && savedItems.length > 0) {
        items = savedItems.map((it) => normalizeItem(it));
      } else {
        items = seedToItems();
        saveItems();
      }
    } catch (_) {
      items = seedToItems();
    }

    // Default signature picker if unset
    if (!prefs.signItemId) {
      const sig = items.find((it) => it.kind === "snip" && it.tag === "签字") ||
                  items.find((it) => it.kind === "snip");
      if (sig) prefs.signItemId = sig.id;
    }
  }

  function saveItems() {
    try {
      localStorage.setItem(STORAGE_KEY_ITEMS, JSON.stringify(items));
    } catch (err) {
      showToast("本地存储保存失败：" + err.message);
    }
  }

  function savePrefs() {
    try {
      localStorage.setItem(STORAGE_KEY_PREFS, JSON.stringify(prefs));
    } catch (_) {}
  }

  function saveVars() {
    try {
      localStorage.setItem(STORAGE_KEY_VARS, JSON.stringify(lastVars));
    } catch (_) {}
  }

  // ---------- Seed update detection ----------
  function checkSeedUpdates() {
    const defaults = seedToItems();
    const existingNames = new Set(items.map((it) => it.name));
    pendingNewSeed = defaults.filter((d) => !existingNames.has(d.name));
    const banner = $("seedUpdateBanner");
    if (pendingNewSeed.length > 0) {
      $("seedUpdateText").textContent = `发现 ${pendingNewSeed.length} 条新预设（来自 seed.js）`;
      banner.classList.remove("hidden");
    } else {
      banner.classList.add("hidden");
    }
  }

  function mergePendingSeed() {
    if (pendingNewSeed.length === 0) return;
    const count = pendingNewSeed.length;
    items.push(...pendingNewSeed);
    pendingNewSeed = [];
    saveItems();
    $("seedUpdateBanner").classList.add("hidden");
    renderTags();
    renderList();
    showToast(`已合并 ${count} 条新预设`);
  }

  // ---------- Placeholders ({VAR} & {{VAR}}) ----------
  function extractVars(text) {
    const vars = [];
    const seen = new Set();
    const re = /\{\{([^{}]+?)\}\}|\{([^{}]+?)\}/g;
    let m;
    while ((m = re.exec(String(text || ""))) !== null) {
      const key = (m[1] || m[2] || "").trim();
      if (key && !seen.has(key)) {
        seen.add(key);
        vars.push(key);
      }
    }
    return vars;
  }

  function replaceVars(text, values) {
    return String(text || "").replace(/\{\{([^{}]+?)\}\}|\{([^{}]+?)\}/g, (match, g1, g2) => {
      const key = (g1 || g2 || "").trim();
      if (Object.prototype.hasOwnProperty.call(values, key) && values[key] !== "") {
        return values[key];
      }
      return match;
    });
  }

  function getInitialVarValue(varName) {
    const upper = varName.toUpperCase();
    const now = new Date();
    if (upper === "DATE" || upper === "日期") {
      return { value: formatDate(now, prefs.dateFormat), reused: false };
    }
    if (upper === "TIME" || upper === "时间") {
      return { value: formatTime(now), reused: false };
    }
    if (lastVars[varName]) {
      return { value: String(lastVars[varName]), reused: true };
    }
    return { value: "", reused: false };
  }

  // ---------- HTML Style Builder (Outlook Classic safe inline CSS) ----------
  function sanitizeFontStack(raw) {
    return String(raw || "")
      .replace(/['"]/g, "")
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean)
      .join(",");
  }

  function getActiveFontFamily() {
    if (prefs.fontFamily === "custom" && prefs.customFont.trim()) {
      return sanitizeFontStack(prefs.customFont) || DEFAULT_PREFS.fontFamily;
    }
    if (prefs.fontFamily === "custom") return DEFAULT_PREFS.fontFamily;
    return sanitizeFontStack(prefs.fontFamily) || DEFAULT_PREFS.fontFamily;
  }

  function toPercentLineHeight(val) {
    const raw = String(val || "1.3").trim();
    if (raw.endsWith("%")) return raw;
    const num = parseFloat(raw);
    if (!Number.isFinite(num) || num <= 0) return "130%";
    return Math.round(num * 100) + "%";
  }

  function appendSignatureIfNeeded(item, bodyText) {
    if (!prefs.autoAppendSign || item.kind !== "tpl" || !prefs.signItemId) {
      return bodyText;
    }
    const sig = items.find((it) => it.id === prefs.signItemId);
    if (!sig || !sig.body) return bodyText;
    if (/best\s+regards/i.test(bodyText)) return bodyText;
    return bodyText.replace(/\s+$/, "") + "\n\n" + sig.body;
  }

  function buildStyledHtml(bodyText, isHtml, mode = "cursor") {
    const normalized = String(bodyText || "").replace(/\r\n/g, "\n");
    const fontFamily = getActiveFontFamily();
    const fontSize = prefs.fontSize || "11pt";
    const color = /^#[0-9a-fA-F]{6}$/.test(prefs.color) ? prefs.color : "#000000";
    const lineHeightPct = toPercentLineHeight(prefs.lineHeight);
    const gap = prefs.useCustomStyle ? (prefs.paragraphGap || "0pt") : "0pt";
    const marginDecl = gap !== "0pt" ? `margin:0 0 ${gap} 0;` : "margin:0;";

    // Word/Outlook Classic safe inline CSS: NO quotes in font-family, percentage line-height
    const pStyle = prefs.useCustomStyle
      ? ` style="${marginDecl}font-family:${fontFamily};font-size:${fontSize};color:${color};line-height:${lineHeightPct};"`
      : ` style="${marginDecl}"`;
    const spanStyle = ` style="font-family:${fontFamily};font-size:${fontSize};color:${color};"`;

    let outputHtml = "";

    if (isHtml) {
      outputHtml = prefs.useCustomStyle
        ? `<div style="font-family:${fontFamily};font-size:${fontSize};color:${color};line-height:${lineHeightPct};">${normalized}</div>`
        : normalized;
    } else {
      const lines = normalized.split("\n");
      outputHtml = lines
        .map((line) => {
          if (line.trim() === "") {
            return `<p${pStyle}>&nbsp;</p>`;
          }
          const safeText = escapeHtml(line);
          return prefs.useCustomStyle
            ? `<p${pStyle}><span${spanStyle}>${safeText}</span></p>`
            : `<p${pStyle}>${safeText}</p>`;
        })
        .join("");
    }

    if (mode === "prepend") {
      const extra = Number(prefs.prependBlankLines || 0);
      if (extra > 0) {
        const blankStyle = prefs.useCustomStyle
          ? ` style="margin:0;font-family:${fontFamily};font-size:${fontSize};color:${color};line-height:${lineHeightPct};"`
          : ` style="margin:0;"`;
        outputHtml += `<p${blankStyle}>&nbsp;</p>`.repeat(extra);
      }
    }

    return outputHtml;
  }

  function plainExcerpt(item) {
    const raw = item.isHtml ? item.body.replace(/<[^>]+>/g, " ") : item.body;
    return raw.replace(/\s+/g, " ").trim();
  }

  // ---------- Theme ----------
  function detectOfficeThemeIsDark() {
    try {
      const t = window.Office && Office.context && Office.context.officeTheme;
      if (!t || !t.bodyBackgroundColor) return false;
      const hex = t.bodyBackgroundColor.replace("#", "");
      if (hex.length !== 6) return false;
      const r = parseInt(hex.slice(0, 2), 16);
      const g = parseInt(hex.slice(2, 4), 16);
      const b = parseInt(hex.slice(4, 6), 16);
      const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      return lum < 0.45;
    } catch (_) {
      return false;
    }
  }

  function applyTheme() {
    let dark = false;
    if (prefs.theme === "dark") dark = true;
    else if (prefs.theme === "light") dark = false;
    else dark = detectOfficeThemeIsDark();
    document.body.setAttribute("data-theme", dark ? "dark" : "light");
  }

  // ---------- View Navigation ----------
  function showView(viewId, title) {
    currentView = viewId;
    ["viewList", "viewVars", "viewPreview", "viewEditor", "viewSettings"].forEach((id) => {
      $(id).classList.toggle("hidden", id !== viewId);
    });
    const isHome = viewId === "viewList";
    $("btnBack").classList.toggle("hidden", isHome);
    $("headerActions").classList.toggle("hidden", !isHome);
    $("headerTitle").textContent = title || "邮件模板";
    if (viewId !== "viewVars") activeVarsSubmit = null;
    closeCtxMenu();
  }

  function showToast(msg, duration = 2200, actionLabel = null, onAction = null) {
    const el = $("toast");
    $("toastText").textContent = msg;
    const btn = $("toastAction");
    if (actionLabel && typeof onAction === "function") {
      btn.textContent = actionLabel;
      btn.classList.remove("hidden");
      btn.onclick = () => {
        el.classList.add("hidden");
        clearTimeout(toastTimer);
        onAction();
      };
    } else {
      btn.classList.add("hidden");
      btn.onclick = null;
    }
    el.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add("hidden"), duration);
  }

  function showConfirm(title, message) {
    return new Promise((resolve) => {
      $("modalTitle").textContent = title;
      $("modalMessage").textContent = message;
      $("modalOverlay").classList.remove("hidden");

      const cleanup = (result) => {
        $("modalOverlay").classList.add("hidden");
        $("modalConfirm").onclick = null;
        $("modalCancel").onclick = null;
        resolve(result);
      };

      $("modalConfirm").onclick = () => cleanup(true);
      $("modalCancel").onclick = () => cleanup(false);
    });
  }

  // ---------- Status bar ----------
  function updateStatusBar(visibleCount) {
    $("statusCount").textContent =
      visibleCount === items.length
        ? `共 ${items.length} 项`
        : `显示 ${visibleCount} / ${items.length} 项`;
    $("statusStyleTag").textContent = prefs.useCustomStyle
      ? `样式：${prefs.fontSize} · ${prefs.color.toUpperCase()}`
      : "样式：跟随邮件默认";
    $("btnToggleDensity").classList.toggle("active", prefs.density === "compact");
  }

  // ---------- Filtering (Multi-keyword AND) ----------
  function getAvailableTags() {
    const set = new Set();
    items.forEach((it) => {
      if (filterKind !== "all" && it.kind !== filterKind) return;
      if (it.tag) set.add(it.tag);
    });
    return Array.from(set);
  }

  function renderTags() {
    const tags = getAvailableTags();
    if (filterTag !== "ALL" && !tags.includes(filterTag)) {
      filterTag = "ALL";
    }
    const strip = $("tagStrip");
    strip.innerHTML = "";

    const allChip = document.createElement("button");
    allChip.type = "button";
    allChip.className = "tag-chip" + (filterTag === "ALL" ? " active" : "");
    allChip.textContent = "全部标签";
    allChip.onclick = () => {
      filterTag = "ALL";
      kbIndex = -1;
      renderTags();
      renderList();
    };
    strip.appendChild(allChip);

    tags.forEach((tag) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tag-chip" + (filterTag === tag ? " active" : "");
      btn.textContent = tag;
      btn.onclick = () => {
        filterTag = tag;
        kbIndex = -1;
        renderTags();
        renderList();
      };
      strip.appendChild(btn);
    });

    const dl = $("tagDatalist");
    const allTags = Array.from(new Set(items.map((it) => it.tag).filter(Boolean)));
    dl.innerHTML = allTags.map((t) => `<option value="${escapeHtml(t)}"></option>`).join("");
  }

  function getFilteredItems() {
    const tokens = searchQuery.trim().toLowerCase().split(/\s+/).filter(Boolean);
    return items
      .filter((it) => {
        if (filterKind !== "all" && it.kind !== filterKind) return false;
        if (filterTag !== "ALL" && it.tag !== filterTag) return false;
        if (tokens.length === 0) return true;
        const hay = `${it.name} ${it.tag} ${it.subject} ${it.body}`.toLowerCase();
        return tokens.every((tk) => hay.includes(tk));
      })
      .sort((a, b) => {
        if (a.starred !== b.starred) return a.starred ? -1 : 1;
        if (a.lastUsed !== b.lastUsed) return b.lastUsed - a.lastUsed;
        return 0;
      });
  }

  // ---------- Render List (Card vs Compact) ----------
  function renderList() {
    const filtered = getFilteredItems();
    const container = $("listContainer");
    const isCompact = prefs.density === "compact";
    container.className = "card-list" + (isCompact ? " compact" : "");
    container.innerHTML = "";
    const noItems = items.length === 0;
    $("emptyState").classList.toggle("hidden", filtered.length > 0);
    $("emptyStateText").textContent = noItems
      ? "还没有模板或短语：点击右上角「+」新建，或到设置里导入 JSON / JS 文件"
      : "没有匹配的模板或短语";
    $("btnResetFilters").textContent = noItems ? "去设置导入" : "清除筛选";
    $("btnResetFilters").dataset.mode = noItems ? "import" : "filter";
    if (kbIndex >= filtered.length) kbIndex = filtered.length - 1;
    updateStatusBar(filtered.length);

    filtered.forEach((it, idx) => {
      const vars = extractVars(it.body + " " + it.subject);
      const card = document.createElement("article");
      card.className = "tpl-card" + (isCompact ? " compact-row" : "") + (idx === kbIndex ? " kb-active" : "");
      card.dataset.idx = String(idx);

      if (isCompact) {
        const info = document.createElement("div");
        info.className = "compact-info";
        if (it.starred) {
          const st = document.createElement("span");
          st.style.color = "var(--star)";
          st.style.fontSize = "11px";
          st.textContent = "★";
          info.appendChild(st);
        }
        const titleEl = document.createElement("div");
        titleEl.className = "card-title";
        titleEl.title = it.name;
        titleEl.textContent = it.name;
        info.appendChild(titleEl);

        const acts = document.createElement("div");
        acts.className = "compact-actions";

        const btnIns = document.createElement("button");
        btnIns.type = "button";
        btnIns.className = "btn btn-primary btn-xs";
        btnIns.textContent = vars.length > 0 ? "填写" : "插入";
        btnIns.onclick = () => handleItemInsertClick(it, prefs.insertMode);

        const btnMore = makeMoreBtn(it);
        acts.append(btnIns, btnMore);
        card.append(info, acts);
        container.appendChild(card);
        return;
      }

      // Full card mode (clean: Insert split + Star + Edit + More...)
      const head = document.createElement("div");
      head.className = "card-head";

      const titleWrap = document.createElement("div");
      titleWrap.className = "card-title-wrap";
      const titleEl = document.createElement("div");
      titleEl.className = "card-title";
      titleEl.textContent = it.name;
      titleWrap.appendChild(titleEl);

      const badges = document.createElement("div");
      badges.className = "card-badges";
      if (vars.length > 0) {
        const vb = document.createElement("span");
        vb.className = "badge badge-var";
        vb.title = "含占位符：" + vars.join(", ");
        vb.textContent = `${vars.length}变量`;
        badges.appendChild(vb);
      }
      const tb = document.createElement("span");
      tb.className = "badge" + (it.kind === "snip" ? " badge-snip" : "");
      tb.textContent = it.tag || (it.kind === "snip" ? "短语" : "模板");
      badges.appendChild(tb);

      head.append(titleWrap, badges);

      const excerpt = document.createElement("div");
      excerpt.className = "card-excerpt";
      excerpt.textContent = plainExcerpt(it);

      const actions = document.createElement("div");
      actions.className = "card-actions";

      const left = document.createElement("div");
      left.className = "card-actions-left";

      const split = document.createElement("div");
      split.className = "split-btn";
      const btnInsert = document.createElement("button");
      btnInsert.type = "button";
      btnInsert.textContent = vars.length > 0 ? "填写插入" : "插入";
      btnInsert.onclick = () => handleItemInsertClick(it, prefs.insertMode);

      const btnDrop = document.createElement("button");
      btnDrop.type = "button";
      btnDrop.className = "split-toggle";
      btnDrop.title = "选择插入位置";
      btnDrop.setAttribute("aria-label", "选择插入位置");
      btnDrop.innerHTML = `<svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 4.5l3 3 3-3"/></svg>`;
      btnDrop.onclick = (e) => {
        e.stopPropagation();
        openInsertMenu(e.currentTarget, it);
      };

      split.append(btnInsert, btnDrop);
      left.appendChild(split);

      const right = document.createElement("div");
      right.className = "card-actions-right";

      const btnStar = makeIconBtn(
        it.starred ? "取消置顶" : "置顶收藏",
        it.starred
          ? `<svg viewBox="0 0 16 16" width="14" height="14" fill="currentColor"><path d="M8 1.6l1.9 3.9 4.3.6-3.1 3 .7 4.3L8 11.4 4.2 13.4l.7-4.3-3.1-3 4.3-.6L8 1.6z"/></svg>`
          : `<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M8 1.8l1.9 3.8 4.2.6-3 3 .7 4.2L8 11.4l-3.8 2 .7-4.2-3-3 4.2-.6L8 1.8z"/></svg>`,
        () => {
          it.starred = !it.starred;
          saveItems();
          renderList();
        }
      );
      if (it.starred) btnStar.classList.add("starred");

      const btnEdit = makeIconBtn(
        "编辑",
        `<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M11.3 2.3l2.4 2.4L5 13.4H2.6V11l8.7-8.7z"/></svg>`,
        () => openEditor(it)
      );

      const btnMore = makeMoreBtn(it);

      right.append(btnStar, btnEdit, btnMore);
      actions.append(left, right);
      card.append(head, excerpt, actions);
      container.appendChild(card);
    });
  }

  function makeMoreBtn(item) {
    return makeIconBtn(
      "更多操作",
      `<svg viewBox="0 0 16 16" width="14" height="14" fill="currentColor"><circle cx="3.2" cy="8" r="1.25"/><circle cx="8" cy="8" r="1.25"/><circle cx="12.8" cy="8" r="1.25"/></svg>`,
      (e) => {
        e.stopPropagation();
        openMoreMenu(e.currentTarget, item);
      }
    );
  }

  function makeIconBtn(title, svg, onClick) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "icon-btn";
    b.title = title;
    b.setAttribute("aria-label", title);
    b.innerHTML = svg;
    b.onclick = onClick;
    return b;
  }

  // ---------- Context Menus ----------
  function closeCtxMenu() {
    if (ctxMenuEl) {
      ctxMenuEl.remove();
      ctxMenuEl = null;
    }
  }

  function placeCtxMenu(menu, anchor) {
    document.body.appendChild(menu);
    const rect = anchor.getBoundingClientRect();
    const menuW = 152;
    const menuH = menu.offsetHeight || 130;
    const left = Math.min(Math.max(8, rect.right - menuW), window.innerWidth - menuW - 8);
    const top = rect.bottom + 4 + menuH > window.innerHeight
      ? Math.max(8, rect.top - menuH - 4)
      : rect.bottom + 4;
    menu.style.left = left + "px";
    menu.style.top = top + "px";
    ctxMenuEl = menu;
  }

  function openInsertMenu(anchor, item) {
    closeCtxMenu();
    const menu = document.createElement("div");
    menu.className = "ctx-menu";
    [
      { mode: "cursor", label: "光标处插入" },
      { mode: "prepend", label: "插入到邮件开头" },
      { mode: "replace", label: "替换全文" }
    ].forEach((opt) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = opt.label + (prefs.insertMode === opt.mode ? "（默认）" : "");
      btn.onclick = () => {
        closeCtxMenu();
        handleItemInsertClick(item, opt.mode);
      };
      menu.appendChild(btn);
    });
    placeCtxMenu(menu, anchor);
  }

  function openMoreMenu(anchor, item) {
    closeCtxMenu();
    const menu = document.createElement("div");
    menu.className = "ctx-menu";

    const addBtn = (label, onClick, isDanger = false) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = label;
      if (isDanger) btn.classList.add("danger-item");
      btn.onclick = () => {
        closeCtxMenu();
        onClick();
      };
      menu.appendChild(btn);
    };

    if (prefs.density === "compact") {
      addBtn("插入到开头", () => handleItemInsertClick(item, "prepend"));
      addBtn(item.starred ? "取消置顶" : "置顶收藏", () => {
        item.starred = !item.starred;
        saveItems();
        renderList();
      });
      addBtn("编辑", () => openEditor(item));
      const sep0 = document.createElement("div");
      sep0.className = "ctx-sep";
      menu.appendChild(sep0);
    }

    addBtn("预览全文", () => openPreview(item));
    addBtn("复制为新模板", () => {
      const copy = normalizeItem({
        ...item,
        id: uid(),
        name: item.name + " (副本)",
        starred: false,
        useCount: 0,
        lastUsed: 0,
        source: "user"
      });
      items.unshift(copy);
      saveItems();
      renderTags();
      renderList();
      showToast("已复制模板");
    });

    const sep = document.createElement("div");
    sep.className = "ctx-sep";
    menu.appendChild(sep);

    addBtn("删除", () => deleteWithUndo(item), true);
    placeCtxMenu(menu, anchor);
  }

  function deleteWithUndo(item) {
    const idx = items.findIndex((x) => x.id === item.id);
    if (idx < 0) return;
    lastDeleted = { item, index: idx };
    items.splice(idx, 1);
    saveItems();
    renderTags();
    renderList();
    showToast(`已删除「${item.name}」`, 4500, "撤销", () => {
      if (!lastDeleted) return;
      const restoreAt = Math.min(lastDeleted.index, items.length);
      items.splice(restoreAt, 0, lastDeleted.item);
      lastDeleted = null;
      saveItems();
      renderTags();
      renderList();
      showToast("已恢复模板");
    });
  }

  // ---------- Insert Flow ----------
  function handleItemInsertClick(item, mode) {
    const vars = extractVars(item.body + " " + item.subject);
    if (vars.length > 0) {
      openVarsView(item, vars, mode);
    } else {
      executeInsert(item, item.body, item.subject, mode, null);
    }
  }

  function openVarsView(item, vars, mode, overrideValues = null) {
    $("varsTplName").textContent = item.name;
    $("varsInsertMode").value = mode || prefs.insertMode;

    const fieldsEl = $("varsFields");
    fieldsEl.innerHTML = "";
    const values = {};
    const inputsMap = {};

    vars.forEach((v) => {
      let initVal = "";
      let isReused = false;
      if (overrideValues && Object.prototype.hasOwnProperty.call(overrideValues, v)) {
        initVal = overrideValues[v];
      } else {
        const init = getInitialVarValue(v);
        initVal = init.value;
        isReused = init.reused;
      }
      values[v] = initVal;

      const wrap = document.createElement("div");
      wrap.className = "field";
      const lbl = document.createElement("label");
      lbl.textContent = v;
      if (isReused) {
        const rt = document.createElement("span");
        rt.className = "reused-tag";
        rt.textContent = "已沿用";
        lbl.appendChild(rt);
      }

      const row = document.createElement("div");
      row.className = "var-input-wrap";

      const isLong = v.toUpperCase().includes("DETAIL") || v.toUpperCase().includes("ADDRESS");
      const input = isLong ? document.createElement("textarea") : document.createElement("input");
      if (!isLong) input.type = "text";
      else input.rows = 3;
      input.value = initVal;
      input.placeholder = `输入 ${v}`;
      inputsMap[v] = input;

      input.addEventListener("input", () => {
        values[v] = input.value;
        updateVarsPreview();
      });

      const clr = document.createElement("button");
      clr.type = "button";
      clr.className = "var-clear-one";
      clr.title = "清空此项";
      clr.textContent = "×";
      clr.onclick = () => {
        input.value = "";
        values[v] = "";
        updateVarsPreview();
        input.focus();
      };

      row.append(input, clr);
      wrap.append(lbl, row);
      fieldsEl.appendChild(wrap);
    });

    const updateVarsPreview = () => {
      const filled = replaceVars(item.body, values);
      const withSign = appendSignatureIfNeeded(item, filled);
      $("varsPreview").innerHTML = buildStyledHtml(withSign, item.isHtml, $("varsInsertMode").value);
    };

    $("varsInsertMode").onchange = updateVarsPreview;
    updateVarsPreview();

    $("btnVarsClearAll").onclick = () => {
      vars.forEach((v) => {
        values[v] = "";
        inputsMap[v].value = "";
      });
      updateVarsPreview();
      if (vars[0]) inputsMap[vars[0]].focus();
    };

    const doConfirmInsert = () => {
      // Remember entered non-date/time variables for reuse
      vars.forEach((v) => {
        const up = v.toUpperCase();
        if (up !== "DATE" && up !== "日期" && up !== "TIME" && up !== "时间") {
          if (values[v] && values[v].trim()) {
            lastVars[v] = values[v].trim();
          }
        }
      });
      saveVars();

      const filledBody = replaceVars(item.body, values);
      const filledSubject = replaceVars(item.subject, values);
      executeInsert(item, filledBody, filledSubject, $("varsInsertMode").value, { ...values });
    };

    activeVarsSubmit = doConfirmInsert;
    $("btnVarsConfirmInsert").onclick = doConfirmInsert;
    $("btnVarsRawInsert").onclick = () => {
      executeInsert(item, item.body, item.subject, $("varsInsertMode").value, null);
    };

    showView("viewVars", "填写占位符");
    const firstInput = fieldsEl.querySelector("input, textarea");
    if (firstInput) firstInput.focus();
  }

  async function executeInsert(item, rawFinalBody, finalSubject, mode, usedVars) {
    if (mode === "replace") {
      const ok = await showConfirm("替换正文", "将覆盖当前邮件正文，确定继续？");
      if (!ok) return;
    }

    const finalBody = appendSignatureIfNeeded(item, rawFinalBody);
    const html = buildStyledHtml(finalBody, item.isHtml, mode);
    const reopenAction = usedVars
      ? () => openVarsView(item, extractVars(item.body + " " + item.subject), mode, usedVars)
      : null;

    if (!isOutlookHost) {
      try {
        if (navigator.clipboard && window.ClipboardItem) {
          const blobHtml = new Blob([html], { type: "text/html" });
          const blobText = new Blob([finalBody], { type: "text/plain" });
          await navigator.clipboard.write([
            new ClipboardItem({ "text/html": blobHtml, "text/plain": blobText })
          ]);
          showToast("预览模式：已复制带样式内容", 3600, usedVars ? "修改重填" : null, reopenAction);
        } else if (navigator.clipboard) {
          await navigator.clipboard.writeText(finalBody);
          showToast("预览模式：已复制纯文本", 3600, usedVars ? "修改重填" : null, reopenAction);
        } else {
          showToast("预览模式：请部署后在 Outlook 中插入");
        }
      } catch (_) {
        showToast("预览模式：已生成带样式 HTML");
      }
      recordUsage(item);
      if (usedVars) showView("viewList", "邮件模板");
      return;
    }

    const mailItem = Office.context.mailbox.item;
    if (!mailItem || !mailItem.body) {
      showToast("未检测到可编辑的邮件正文");
      return;
    }

    const callback = (asyncResult) => {
      if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
        recordUsage(item);
        if (prefs.fillSubject && finalSubject && finalSubject.trim() && mailItem.subject) {
          mailItem.subject.setAsync(finalSubject.trim(), () => {});
        }
        if (prefs.fillCc && item.cc && item.cc.trim() && mailItem.cc) {
          const list = item.cc.split(/[;,]/).map((e) => e.trim()).filter(Boolean);
          if (list.length > 0) mailItem.cc.addAsync(list, () => {});
        }
        showToast("已插入：" + item.name, 4000, usedVars ? "修改重填" : null, reopenAction);
        showView("viewList", "邮件模板");
      } else {
        showToast("插入失败：" + (asyncResult.error ? asyncResult.error.message : "未知错误"), 3200);
      }
    };

    const opts = { coercionType: Office.CoercionType.Html };
    if (mode === "prepend") {
      mailItem.body.prependAsync(html, opts, callback);
    } else if (mode === "replace") {
      mailItem.body.setAsync(html, opts, callback);
    } else {
      mailItem.body.setSelectedDataAsync(html, opts, callback);
    }
  }

  function recordUsage(item) {
    item.useCount = (item.useCount || 0) + 1;
    item.lastUsed = Date.now();
    saveItems();
    renderList();
  }

  // ---------- Preview ----------
  function openPreview(item) {
    $("previewKindBadge").textContent = item.kind === "snip" ? "短语 (snip)" : "模板 (tpl)";
    $("previewKindBadge").className = "badge" + (item.kind === "snip" ? " badge-snip" : "");
    $("previewTagBadge").textContent = item.tag || "未分类";

    const hasSubj = Boolean(item.subject && item.subject.trim());
    $("previewSubjectRow").classList.toggle("hidden", !hasSubj);
    $("previewSubject").textContent = item.subject || "";

    const hasCc = Boolean(item.cc && item.cc.trim());
    $("previewCcRow").classList.toggle("hidden", !hasCc);
    $("previewCc").textContent = item.cc || "";

    const bodyWithSign = appendSignatureIfNeeded(item, item.body);
    $("previewBody").innerHTML = buildStyledHtml(bodyWithSign, item.isHtml, "cursor");

    $("btnPreviewEdit").onclick = () => openEditor(item);
    $("btnPreviewInsert").onclick = () => handleItemInsertClick(item, prefs.insertMode);

    showView("viewPreview", item.name);
  }

  // ---------- Editor + Mini Toolbar ----------
  function openEditor(item) {
    editingItemId = item ? item.id : null;
    $("edName").value = item ? item.name : "";
    $("edKind").value = item ? item.kind : filterKind === "snip" ? "snip" : "tpl";
    $("edTag").value = item ? item.tag : filterTag !== "ALL" ? filterTag : "";
    $("edSubject").value = item ? item.subject : "";
    $("edCc").value = item ? item.cc : "";
    $("edBody").value = item ? item.body : "";
    $("edIsHtml").checked = item ? item.isHtml : false;

    showView("viewEditor", item ? "编辑模板" : "新建模板");
    $("edName").focus();
  }

  function wrapTextareaSelection(prefix, suffix, enableHtml) {
    const ta = $("edBody");
    const start = ta.selectionStart || 0;
    const end = ta.selectionEnd || 0;
    const selected = ta.value.slice(start, end) || "文字";
    ta.value = ta.value.slice(0, start) + prefix + selected + suffix + ta.value.slice(end);
    if (enableHtml) $("edIsHtml").checked = true;
    ta.focus();
    ta.setSelectionRange(start + prefix.length, start + prefix.length + selected.length);
  }

  function insertAtTextareaCursor(text) {
    const ta = $("edBody");
    const start = ta.selectionStart || 0;
    const end = ta.selectionEnd || 0;
    ta.value = ta.value.slice(0, start) + text + ta.value.slice(end);
    ta.focus();
    const pos = start + text.length;
    ta.setSelectionRange(pos, pos);
  }

  function handleEditorSubmit(e) {
    e.preventDefault();
    const name = $("edName").value.trim();
    const body = $("edBody").value;
    if (!name || !body.trim()) {
      showToast("请填写名称和正文");
      return;
    }

    const payload = {
      name,
      kind: $("edKind").value === "snip" ? "snip" : "tpl",
      tag: $("edTag").value.trim() || "未分类",
      subject: $("edSubject").value.trim(),
      cc: $("edCc").value.trim(),
      body,
      isHtml: $("edIsHtml").checked
    };

    if (editingItemId) {
      const idx = items.findIndex((x) => x.id === editingItemId);
      if (idx >= 0) items[idx] = normalizeItem({ ...items[idx], ...payload });
      showToast("已更新");
    } else {
      items.unshift(normalizeItem({ ...payload, id: uid(), source: "user" }));
      showToast("已新建");
    }

    saveItems();
    renderTags();
    renderList();
    showView("viewList", "邮件模板");
  }

  // ---------- Settings ----------
  function populateSignSelect() {
    const sel = $("stSignItemId");
    sel.innerHTML = "";
    const snips = items.filter((it) => it.kind === "snip").sort((a, b) => {
      if (a.tag === "签字" && b.tag !== "签字") return -1;
      if (b.tag === "签字" && a.tag !== "签字") return 1;
      return 0;
    });
    if (snips.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "（暂无短语）";
      sel.appendChild(opt);
      return;
    }
    snips.forEach((s) => {
      const opt = document.createElement("option");
      opt.value = s.id;
      opt.textContent = `${s.name}（${s.tag}）`;
      sel.appendChild(opt);
    });
    if (snips.some((s) => s.id === prefs.signItemId)) {
      sel.value = prefs.signItemId;
    }
  }

  function syncSettingsUI() {
    $("stUseCustomStyle").checked = prefs.useCustomStyle;
    $("styleControlsGroup").classList.toggle("disabled", !prefs.useCustomStyle);

    const fontSelect = $("stFontFamily");
    const knownFonts = Array.from(fontSelect.options).map((o) => o.value);
    if (knownFonts.includes(prefs.fontFamily)) {
      fontSelect.value = prefs.fontFamily;
    } else {
      fontSelect.value = "custom";
      $("stCustomFont").value = prefs.fontFamily;
    }
    if (prefs.fontFamily === "custom") {
      $("stCustomFont").value = prefs.customFont || "";
    }
    $("customFontRow").classList.toggle("hidden", fontSelect.value !== "custom");

    $("stFontSize").value = prefs.fontSize;
    $("stColor").value = prefs.color;
    $("stColorHex").value = prefs.color.toUpperCase();
    $("stLineHeight").value = prefs.lineHeight;
    $("stParagraphGap").value = prefs.paragraphGap;
    $("stInsertMode").value = prefs.insertMode;
    $("stPrependGap").value = String(prefs.prependBlankLines ?? "1");
    $("stDateFormat").value = prefs.dateFormat;
    $("stDensity").value = prefs.density || "normal";
    $("stAutoAppendSign").checked = Boolean(prefs.autoAppendSign);
    populateSignSelect();
    $("signSelectRow").classList.toggle("hidden", !prefs.autoAppendSign);
    $("stFillSubject").checked = prefs.fillSubject;
    $("stFillCc").checked = prefs.fillCc;
    $("stTheme").value = prefs.theme;

    renderSettingsStylePreview();
  }

  function readSettingsFromUI() {
    return {
      useCustomStyle: $("stUseCustomStyle").checked,
      fontFamily: $("stFontFamily").value,
      customFont: $("stCustomFont").value.trim(),
      fontSize: $("stFontSize").value,
      color: /^#[0-9a-fA-F]{6}$/.test($("stColorHex").value.trim())
        ? $("stColorHex").value.trim()
        : $("stColor").value,
      lineHeight: $("stLineHeight").value,
      paragraphGap: $("stParagraphGap").value,
      insertMode: $("stInsertMode").value,
      prependBlankLines: $("stPrependGap").value,
      dateFormat: $("stDateFormat").value,
      density: $("stDensity").value,
      autoAppendSign: $("stAutoAppendSign").checked,
      signItemId: $("stSignItemId").value,
      fillSubject: $("stFillSubject").checked,
      fillCc: $("stFillCc").checked,
      theme: $("stTheme").value
    };
  }

  function renderSettingsStylePreview() {
    const temp = readSettingsFromUI();
    const prev = prefs;
    prefs = { ...prefs, ...temp };
    const sample =
      "Dear Alex,\n\nHope this email finds you well.\n\nBest regards,\nYour Name";
    $("settingsStylePreview").innerHTML = buildStyledHtml(sample, false, "cursor");
    prefs = prev;
  }

  function openSettings() {
    syncSettingsUI();
    showView("viewSettings", "字体样式与设置");
  }

  // ---------- Import / Export / Restore ----------
  function exportJson() {
    const blob = new Blob([JSON.stringify({ version: 2, prefs, items, lastVars }, null, 2)], {
      type: "application/json"
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `outlook-templates-backup-${formatDate(new Date(), "YYYY-MM-DD")}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast("已导出 JSON 备份");
  }

  function parseImportText(text) {
    const raw = String(text || "").replace(/^\uFEFF/, "").trim();
    if (!raw) throw new Error("文件内容为空");
    try {
      return JSON.parse(raw);
    } catch (e) {
      // 兼容 JSON 之外，也兼容 seed.js 风格的 JS 文件
    }
    let expr = raw
      .replace(/^\s*(?:window\.)?(?:var\s+|let\s+|const\s+)?SEED\s*=\s*/i, "")
      .replace(/;\s*$/, "")
      .trim();
    try {
      return JSON.parse(expr);
    } catch (e) {
      // 允许单引号、尾逗号、无引号键等 JS 字面量写法
    }
    const parsed = new Function("return (" + expr + ");")();
    return parsed;
  }

  function handleImportFile(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = parseImportText(reader.result);
        const importedList = Array.isArray(parsed) ? parsed : parsed.items;
        if (!Array.isArray(importedList)) {
          throw new Error("格式不正确，缺少模板数组");
        }
        items = importedList.map((it) => normalizeItem(it));
        if (parsed && !Array.isArray(parsed)) {
          if (parsed.prefs) prefs = { ...DEFAULT_PREFS, ...parsed.prefs };
          if (parsed.lastVars && typeof parsed.lastVars === "object") lastVars = parsed.lastVars;
          savePrefs();
          saveVars();
          applyTheme();
          syncSettingsUI();
        }
        saveItems();
        checkSeedUpdates();
        renderTags();
        renderList();
        showToast(`已导入 ${items.length} 项`);
      } catch (err) {
        showToast("导入失败：" + err.message, 3200);
      } finally {
        e.target.value = "";
      }
    };
    reader.readAsText(file, "utf-8");
  }

  async function restoreSeed() {
    const defaults = seedToItems();
    if (defaults.length === 0) {
      showToast("当前没有默认预设（seed.js 为空），请使用「导入 JSON / JS」");
      return;
    }
    const existingNames = new Set(items.map((it) => it.name));
    const missing = defaults.filter((d) => !existingNames.has(d.name));
    if (missing.length > 0) {
      const ok = await showConfirm("合并默认预设", `发现 ${missing.length} 条未加载的预设，将追加到列表末尾（保留现有修改）。`);
      if (!ok) return;
      items.push(...missing);
      saveItems();
      checkSeedUpdates();
      renderTags();
      renderList();
      showToast(`已合并 ${missing.length} 项预设`);
      return;
    }
    const replace = await showConfirm("预设已全部存在", "是否完全重置为 seed.js 默认列表（会覆盖本地修改）？");
    if (!replace) return;
    items = defaults;
    saveItems();
    checkSeedUpdates();
    renderTags();
    renderList();
    showToast(`已重置为 ${items.length} 项预设`);
  }

  // ---------- Keyboard Shortcuts ----------
  function handleGlobalKeydown(e) {
    // Modal open: Escape cancels
    if (!$("modalOverlay").classList.contains("hidden")) {
      if (e.key === "Escape") $("modalCancel").click();
      return;
    }

    if (e.key === "Escape") {
      if (ctxMenuEl) {
        closeCtxMenu();
        return;
      }
      if (currentView !== "viewList") {
        showView("viewList", "邮件模板");
        return;
      }
      if (searchQuery) {
        searchQuery = "";
        $("searchInput").value = "";
        $("btnClearSearch").classList.add("hidden");
        kbIndex = -1;
        renderList();
      }
      return;
    }

    // Ctrl/Cmd+Enter inside viewVars confirms insert
    if (currentView === "viewVars" && (e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (activeVarsSubmit) activeVarsSubmit();
      return;
    }

    if (currentView !== "viewList") return;

    const tag = (document.activeElement && document.activeElement.tagName) || "";
    const inSearch = document.activeElement === $("searchInput");

    if (e.key === "/" && tag !== "INPUT" && tag !== "TEXTAREA") {
      e.preventDefault();
      $("searchInput").focus();
      return;
    }

    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      const filtered = getFilteredItems();
      if (filtered.length === 0) return;
      e.preventDefault();
      if (e.key === "ArrowDown") {
        kbIndex = kbIndex < filtered.length - 1 ? kbIndex + 1 : 0;
      } else {
        kbIndex = kbIndex > 0 ? kbIndex - 1 : filtered.length - 1;
      }
      renderList();
      const activeEl = $("listContainer").querySelector(".kb-active");
      if (activeEl) activeEl.scrollIntoView({ block: "nearest" });
      return;
    }

    if (e.key === "Enter" && (inSearch || tag === "BODY")) {
      const filtered = getFilteredItems();
      if (filtered.length === 0) return;
      const targetIdx = kbIndex >= 0 && kbIndex < filtered.length ? kbIndex : 0;
      e.preventDefault();
      handleItemInsertClick(filtered[targetIdx], prefs.insertMode);
    }
  }

  // ---------- Event Bindings ----------
  function bindEvents() {
    $("btnBack").onclick = () => showView("viewList", "邮件模板");
    $("btnNew").onclick = () => openEditor(null);
    $("btnSettings").onclick = openSettings;

    $("btnToggleDensity").onclick = () => {
      prefs.density = prefs.density === "compact" ? "normal" : "compact";
      savePrefs();
      renderList();
      showToast(prefs.density === "compact" ? "已切换为紧凑单行视图" : "已切换为卡片视图", 1500);
    };

    $("btnMergeNewSeed").onclick = mergePendingSeed;
    $("btnDismissSeed").onclick = () => $("seedUpdateBanner").classList.add("hidden");

    document.querySelectorAll(".seg-btn").forEach((btn) => {
      btn.onclick = () => {
        document.querySelectorAll(".seg-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        filterKind = btn.dataset.kind;
        kbIndex = -1;
        renderTags();
        renderList();
      };
    });

    const searchInput = $("searchInput");
    searchInput.addEventListener("input", () => {
      searchQuery = searchInput.value;
      kbIndex = searchQuery.trim() ? 0 : -1;
      $("btnClearSearch").classList.toggle("hidden", !searchQuery);
      renderList();
    });
    $("btnClearSearch").onclick = () => {
      searchQuery = "";
      searchInput.value = "";
      kbIndex = -1;
      $("btnClearSearch").classList.add("hidden");
      renderList();
      searchInput.focus();
    };
    $("btnResetFilters").onclick = () => {
      if ($("btnResetFilters").dataset.mode === "import") {
        openSettings();
        return;
      }
      filterKind = "all";
      filterTag = "ALL";
      searchQuery = "";
      searchInput.value = "";
      kbIndex = -1;
      $("btnClearSearch").classList.add("hidden");
      document.querySelectorAll(".seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.kind === "all"));
      renderTags();
      renderList();
    };

    // Editor & mini toolbar
    $("editorForm").addEventListener("submit", handleEditorSubmit);
    $("btnEdCancel").onclick = () => showView("viewList", "邮件模板");

    document.querySelectorAll(".tb-btn").forEach((btn) => {
      btn.onclick = () => {
        const fmt = btn.dataset.fmt;
        if (fmt === "bold") wrapTextareaSelection("<strong>", "</strong>", true);
        if (fmt === "red") wrapTextareaSelection('<span style="color:#c4314b;">', "</span>", true);
        if (fmt === "hl") wrapTextareaSelection('<span style="background:#fff3b0;">', "</span>", true);
      };
    });
    document.querySelectorAll(".tb-chip").forEach((btn) => {
      btn.onclick = () => insertAtTextareaCursor(btn.dataset.var);
    });

    // Settings
    const liveIds = [
      "stUseCustomStyle",
      "stFontFamily",
      "stCustomFont",
      "stFontSize",
      "stLineHeight",
      "stParagraphGap"
    ];
    liveIds.forEach((id) => {
      $(id).addEventListener("change", () => {
        if (id === "stUseCustomStyle") {
          $("styleControlsGroup").classList.toggle("disabled", !$("stUseCustomStyle").checked);
        }
        if (id === "stFontFamily") {
          $("customFontRow").classList.toggle("hidden", $("stFontFamily").value !== "custom");
        }
        renderSettingsStylePreview();
      });
      $(id).addEventListener("input", renderSettingsStylePreview);
    });

    $("stAutoAppendSign").addEventListener("change", () => {
      $("signSelectRow").classList.toggle("hidden", !$("stAutoAppendSign").checked);
    });

    $("stColor").addEventListener("input", () => {
      $("stColorHex").value = $("stColor").value.toUpperCase();
      renderSettingsStylePreview();
    });
    $("stColorHex").addEventListener("input", () => {
      const val = $("stColorHex").value.trim();
      if (/^#[0-9a-fA-F]{6}$/.test(val)) {
        $("stColor").value = val;
        renderSettingsStylePreview();
      }
    });
    document.querySelectorAll(".swatch").forEach((sw) => {
      sw.onclick = () => {
        const c = sw.dataset.color;
        $("stColor").value = c;
        $("stColorHex").value = c.toUpperCase();
        renderSettingsStylePreview();
      };
    });

    $("btnSettingsSave").onclick = () => {
      prefs = { ...prefs, ...readSettingsFromUI() };
      savePrefs();
      applyTheme();
      renderList();
      showToast("设置已保存");
      showView("viewList", "邮件模板");
    };

    $("btnExport").onclick = exportJson;
    $("btnImport").onclick = () => $("importFileInput").click();
    $("importFileInput").addEventListener("change", handleImportFile);
    $("btnRestoreSeed").onclick = restoreSeed;
    $("btnClearVarMemory").onclick = () => {
      lastVars = {};
      saveVars();
      showToast("已清空变量记忆");
    };
    $("btnResetStyle").onclick = () => {
      prefs = {
        ...prefs,
        useCustomStyle: DEFAULT_PREFS.useCustomStyle,
        fontFamily: DEFAULT_PREFS.fontFamily,
        customFont: DEFAULT_PREFS.customFont,
        fontSize: DEFAULT_PREFS.fontSize,
        color: DEFAULT_PREFS.color,
        lineHeight: DEFAULT_PREFS.lineHeight,
        paragraphGap: DEFAULT_PREFS.paragraphGap
      };
      syncSettingsUI();
      showToast("已重置字体样式（请点击保存）");
    };

    document.addEventListener("click", (e) => {
      if (ctxMenuEl && !ctxMenuEl.contains(e.target)) {
        closeCtxMenu();
      }
    });
    document.addEventListener("keydown", handleGlobalKeydown);
  }

  // ---------- Bootstrap ----------
  function startApp(isOutlook) {
    isOutlookHost = Boolean(isOutlook);
    loadState();
    applyTheme();
    bindEvents();
    $("previewBanner").classList.toggle("hidden", isOutlookHost);
    checkSeedUpdates();
    renderTags();
    renderList();
  }

  if (window.Office && typeof Office.onReady === "function") {
    Office.onReady((info) => {
      const inOutlook = info && info.host === Office.HostType.Outlook;
      startApp(inOutlook);
    });
  } else {
    document.addEventListener("DOMContentLoaded", () => startApp(false));
  }
})();
