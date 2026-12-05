/* ============================================================
   Online Office Tools — app logic
   Data source: GitHub Releases (via /api/software Worker, or
   direct GitHub API as a fallback).
   ============================================================ */

(function () {
  "use strict";

  const cfg = window.OOT_CONFIG || {};
  const I18N = window.OOT_I18N || { en: {}, hi: {} };
  const DEMO = window.OOT_DEMO || [];

  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

  const CATEGORY_ICONS = {
    PDF: "📄",
    Documents: "📝",
    Spreadsheets: "📊",
    Images: "🖼️",
    Utilities: "🧰",
    Security: "🔐",
    Media: "🎬",
    Developer: "💻",
    Other: "📦",
  };

  const PLATFORM_ORDER = ["Windows", "macOS", "Linux", "Web", "Android", "All"];

  const state = {
    lang: "en",
    theme: "light",
    releases: [],
    source: "loading",
    loading: true,
    error: null,
    query: "",
    category: "all",
    platform: "all",
    sort: "newest",
    openId: null,
  };

  /* ---------------------------------------------------------
     Small utilities
     --------------------------------------------------------- */

  function esc(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, (ch) => {
      switch (ch) {
        case "&":
          return "&amp;";
        case "<":
          return "&lt;";
        case ">":
          return "&gt;";
        case '"':
          return "&quot;";
        default:
          return "&#39;";
      }
    });
  }

  function safeUrl(value) {
    if (!value) return "";
    try {
      const url = new URL(String(value), window.location.href);
      if (url.protocol === "http:" || url.protocol === "https:") return url.href;
    } catch (err) {
      /* ignore */
    }
    return "";
  }

  function formatBytes(bytes) {
    const n = Number(bytes) || 0;
    if (n <= 0) return "";
    const units = ["B", "KB", "MB", "GB"];
    const i = Math.min(Math.floor(Math.log(n) / Math.log(1024)), units.length - 1);
    const value = n / Math.pow(1024, i);
    const rounded =
      value >= 10 || i === 0 ? String(Math.round(value)) : value.toFixed(1).replace(/\.0$/, "");
    return rounded + " " + units[i];
  }

  function formatNum(value) {
    let n = Number(value) || 0;
    if (n >= 1000000) {
      const v = n / 1000000;
      return (v >= 10 ? Math.round(v) : v.toFixed(1).replace(/\.0$/, "")) + "M";
    }
    if (n >= 1000) {
      const v = n / 1000;
      return (v >= 10 ? Math.round(v) : v.toFixed(1).replace(/\.0$/, "")) + "k";
    }
    return String(n);
  }

  function formatDate(iso) {
    if (!iso) return "";
    const date = new Date(iso);
    if (isNaN(date.getTime())) return "";
    try {
      return new Intl.DateTimeFormat(state.lang === "hi" ? "hi-IN" : "en-IN", {
        year: "numeric",
        month: "short",
        day: "numeric",
      }).format(date);
    } catch (err) {
      return date.toISOString().slice(0, 10);
    }
  }

  function firstSentence(text, max) {
    const limit = max || 140;
    let clean = String(text || "")
      .replace(/<!--[\s\S]*?-->/g, " ")
      .replace(/[#*_`>\-]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
    if (!clean) return "";
    const match = clean.match(/^.*?[.!?।](\s|$)/);
    if (match) clean = match[0].trim();
    return clean.length > limit ? clean.slice(0, limit - 1).trimEnd() + "…" : clean;
  }

  function wait(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function isTyping(el) {
    if (!el) return false;
    const tag = el.tagName;
    return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || el.isContentEditable;
  }

  function dictLookup(key) {
    const current = I18N[state.lang] || {};
    const fallback = I18N.en || {};
    if (current[key] != null) return current[key];
    if (fallback[key] != null) return fallback[key];
    return null;
  }

  function t(key, vars) {
    let text = dictLookup(key);
    if (text == null) text = key;
    if (vars) {
      Object.keys(vars).forEach((name) => {
        text = text.split("{" + name + "}").join(String(vars[name]));
      });
    }
    return text;
  }

  function catLabel(category) {
    return dictLookup("category." + category) || category;
  }

  function platformLabel(platform) {
    return dictLookup("platform." + platform) || platform;
  }

  function iconFor(release) {
    return release.icon || CATEGORY_ICONS[release.category] || CATEGORY_ICONS.Other;
  }

  /* ---------------------------------------------------------
     Language / theme
     --------------------------------------------------------- */

  function readPreferences() {
    try {
      const savedLang = localStorage.getItem("oot:lang");
      if (savedLang === "hi" || savedLang === "en") {
        state.lang = savedLang;
      } else {
        state.lang = (navigator.language || "").toLowerCase().startsWith("hi") ? "hi" : "en";
      }

      const savedTheme = localStorage.getItem("oot:theme");
      if (savedTheme === "dark" || savedTheme === "light") {
        state.theme = savedTheme;
      } else {
        state.theme = window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
      }
    } catch (err) {
      state.lang = "en";
      state.theme = "light";
    }
  }

  function applyTheme() {
    document.documentElement.dataset.theme = state.theme;
    const label =
      state.theme === "dark"
        ? state.lang === "hi"
          ? "लाइट थीम पर जाएँ"
          : "Switch to light theme"
        : state.lang === "hi"
          ? "डार्क थीम पर जाएँ"
          : "Switch to dark theme";
    const btn = $("#themeBtn");
    if (btn) btn.setAttribute("aria-label", label);
  }

  function applyStaticText() {
    document.documentElement.lang = state.lang;

    $$("[data-i18n]").forEach((el) => {
      el.textContent = t(el.dataset.i18n);
    });
    $$("[data-i18n-placeholder]").forEach((el) => {
      el.setAttribute("placeholder", t(el.dataset.i18nPlaceholder));
    });
    $$("[data-i18n-aria]").forEach((el) => {
      el.setAttribute("aria-label", t(el.dataset.i18nAria));
    });

    const langLabel = $("#langLabel");
    if (langLabel) langLabel.textContent = state.lang === "hi" ? "English" : "हिंदी";

    const langBtn = $("#langBtn");
    if (langBtn) {
      langBtn.setAttribute(
        "aria-label",
        state.lang === "hi" ? "Switch to English" : "हिंदी में देखें",
      );
    }

    document.title =
      state.lang === "hi"
        ? "Online Office Tools — ऑफिस के लिए मुफ़्त सॉफ़्टवेयर"
        : "Online Office Tools — Free software for office work";

    applyTheme();
  }

  /* ---------------------------------------------------------
     Release parsing / normalisation
     --------------------------------------------------------- */

  function parseFrontMatter(rawBody) {
    let body = String(rawBody || "").replace(/\r\n?/g, "\n");
    const meta = {};
    const match = body.match(/^\s*---\n([\s\S]*?)\n---(?:\n|$)/);

    if (match) {
      match[1].split("\n").forEach((line) => {
        const trimmed = line.trim();
        if (!trimmed || trimmed.startsWith("#")) return;
        const idx = trimmed.indexOf(":");
        if (idx === -1) return;
        const key = trimmed.slice(0, idx).trim().toLowerCase();
        let value = trimmed.slice(idx + 1).trim();
        if (
          (value.startsWith('"') && value.endsWith('"')) ||
          (value.startsWith("'") && value.endsWith("'"))
        ) {
          value = value.slice(1, -1);
        }
        if (key) meta[key] = value;
      });
      body = body.slice(match[0].length);
    }

    return { meta, body: body.trim() };
  }

  function splitLocalized(text) {
    const source = String(text || "");
    const parts = source.split(/<!--\s*(hi|en)\s*-->/i);
    if (parts.length > 1) {
      const map = {};
      for (let i = 1; i < parts.length; i += 2) {
        map[parts[i].toLowerCase()] = (parts[i + 1] || "").trim();
      }
      const en = (map.en || map.hi || "").trim();
      const hi = (map.hi || map.en || "").trim();
      return { en, hi };
    }
    const clean = source.replace(/<!--[\s\S]*?-->/g, "").trim();
    return { en: clean, hi: clean };
  }

  function normalizeRelease(release) {
    const parsed = parseFrontMatter(release.body);
    const meta = parsed.meta;
    const localized = splitLocalized(parsed.body);

    const name = String(meta.name || release.name || release.tag_name || "Untitled").trim();
    const category = String(meta.category || "Other").trim() || "Other";

    const platforms = String(meta.platform || "All")
      .split(",")
      .map((item) => item.trim())
      .filter(Boolean);

    const assets = (release.assets || []).map((asset) => ({
      name: asset.name || "file",
      size: Number(asset.size) || 0,
      downloads: Number(asset.download_count) || 0,
      url: asset.browser_download_url || "",
      type: asset.content_type || "",
    }));

    const totalSize = assets.reduce((sum, asset) => sum + asset.size, 0);
    const totalDownloads = assets.reduce((sum, asset) => sum + asset.downloads, 0);

    const description = {
      en: (meta.description_en || localized.en || "").trim(),
      hi: (meta.description_hi || localized.hi || "").trim(),
    };

    const tagline = {
      en: (meta.tagline_en || meta.tagline || firstSentence(description.en)).trim(),
      hi: (meta.tagline_hi || meta.tagline || firstSentence(description.hi)).trim(),
    };

    return {
      id: String(release.id != null ? release.id : name),
      name,
      tag: release.tag_name || "",
      category,
      platforms: platforms.length ? platforms : ["All"],
      version: String(meta.version || release.tag_name || "").replace(/^v/i, ""),
      icon: meta.icon || "",
      tagline,
      description,
      requirements: {
        en: (meta.requirements_en || meta.requirements || "").trim(),
        hi: (meta.requirements_hi || meta.requirements || "").trim(),
      },
      license: (meta.license || "").trim(),
      website: (meta.website || "").trim(),
      openUrl: (meta.open_url || meta.openurl || "").trim(),
      size: (meta.size || "").trim() || (totalSize ? formatBytes(totalSize) : ""),
      publishedAt: release.published_at || release.created_at || "",
      prerelease: Boolean(release.prerelease),
      htmlUrl: release.html_url || "",
      assets,
      downloads: totalDownloads || Number(release.download_count) || 0,
    };
  }

  /* ---------------------------------------------------------
     Loading data
     --------------------------------------------------------- */

  async function getJSON(url) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 12000);
    try {
      const response = await fetch(url, {
        signal: controller.signal,
        headers: { accept: "application/json" },
      });
      if (!response.ok) throw new Error("HTTP " + response.status);
      return await response.json();
    } finally {
      clearTimeout(timer);
    }
  }

  async function loadData() {
    state.loading = true;
    state.error = null;

    const github = cfg.github || {};
    const owner = String(github.owner || "").trim();
    const repo = String(github.repo || "").trim();

    const configured =
      Boolean(owner && repo) &&
      !/^(your-?username|username|owner|example)$/i.test(owner) &&
      !/^your-?repo$/i.test(repo);

    if (!configured) {
      await wait(320);
      state.releases = DEMO.map(normalizeRelease);
      state.source = "demo";
      state.loading = false;
      return;
    }

    try {
      const query =
        "?owner=" + encodeURIComponent(owner) + "&repo=" + encodeURIComponent(repo);
      let data;

      try {
        data = await getJSON("/api/software" + query);
      } catch (workerError) {
        data = await getJSON(
          "https://api.github.com/repos/" +
            encodeURIComponent(owner) +
            "/" +
            encodeURIComponent(repo) +
            "/releases?per_page=100",
        );
      }

      const list = Array.isArray(data) ? data : data.releases || [];
      state.releases = list
        .filter((release) => !release.draft)
        .map(normalizeRelease);
      state.source = "live";
    } catch (err) {
      console.error("Failed to load releases:", err);
      state.releases = [];
      state.source = "error";
      state.error = err && err.message ? err.message : "Request failed";
    } finally {
      state.loading = false;
    }
  }

  /* ---------------------------------------------------------
     Rendering
     --------------------------------------------------------- */

  function refresh() {
    applyStaticText();
    renderChips();
    renderSelects();
    renderStats();
    renderResults();
    renderBanner();

    if (state.openId) {
      const release = findRelease(state.openId);
      const dialog = $("#toolModal");
      if (release && dialog && dialog.open) {
        $("#modalContent").innerHTML = modalHTML(release);
      }
    }
  }

  function renderLoading() {
    const grid = $("#grid");
    grid.setAttribute("aria-busy", "true");
    grid.innerHTML = Array.from({ length: 6 })
      .map(
        () => `
        <div class="card card-sk" aria-hidden="true">
          <div class="sk sk-icon"></div>
          <div class="sk sk-line w70"></div>
          <div class="sk sk-line w90"></div>
          <div class="sk sk-line w60"></div>
          <div class="sk sk-line w40"></div>
        </div>`,
      )
      .join("");

    const count = $("#resultsCount");
    if (count) count.textContent = t("loading");

    const box = $("#stateBox");
    if (box) {
      box.hidden = true;
      box.innerHTML = "";
    }
  }

  function renderChips() {
    const wrap = $("#categoryChips");
    if (!wrap) return;

    const counts = new Map();
    state.releases.forEach((release) => {
      counts.set(release.category, (counts.get(release.category) || 0) + 1);
    });

    const categories = Array.from(counts.keys()).sort((a, b) => {
      const diff = counts.get(b) - counts.get(a);
      if (diff !== 0) return diff;
      return catLabel(a).localeCompare(catLabel(b));
    });

    const items = [
      { value: "all", label: t("filters.all"), count: state.releases.length },
      ...categories.map((cat) => ({
        value: cat,
        label: catLabel(cat),
        count: counts.get(cat),
      })),
    ];

    wrap.innerHTML = items
      .map(
        (item) => `
        <button type="button" class="chip${state.category === item.value ? " active" : ""}"
          data-category="${esc(item.value)}" aria-pressed="${state.category === item.value}">
          ${esc(item.label)}
          <span class="chip-count">${item.count}</span>
        </button>`,
      )
      .join("");
  }

  function renderSelects() {
    const platformSelect = $("#platformSelect");
    const sortSelect = $("#sortSelect");
    if (!platformSelect || !sortSelect) return;

    const present = new Set();
    state.releases.forEach((release) => {
      release.platforms.forEach((platform) => {
        if (platform !== "All") present.add(platform);
      });
    });

    const platforms = Array.from(present).sort((a, b) => {
      const ai = PLATFORM_ORDER.indexOf(a);
      const bi = PLATFORM_ORDER.indexOf(b);
      if (ai !== -1 && bi !== -1) return ai - bi;
      if (ai !== -1) return -1;
      if (bi !== -1) return 1;
      return a.localeCompare(b);
    });

    platformSelect.innerHTML = [
      `<option value="all">${esc(t("filters.all"))}</option>`,
      ...platforms.map(
        (platform) =>
          `<option value="${esc(platform)}">${esc(platformLabel(platform))}</option>`,
      ),
    ].join("");

    sortSelect.innerHTML = [
      `<option value="newest">${esc(t("sort.newest"))}</option>`,
      `<option value="downloads">${esc(t("sort.downloads"))}</option>`,
      `<option value="name">${esc(t("sort.name"))}</option>`,
    ].join("");

    platformSelect.value = platforms.includes(state.platform) ? state.platform : "all";
    if (platformSelect.value !== state.platform) state.platform = "all";

    sortSelect.value = state.sort;
  }

  function renderStats() {
    const tools = $("#statTools");
    const downloads = $("#statDownloads");
    const categories = $("#statCategories");
    if (!tools || !downloads || !categories) return;

    if (state.loading && !state.releases.length) return;

    const totalDownloads = state.releases.reduce((sum, release) => sum + release.downloads, 0);
    const totalCategories = new Set(state.releases.map((release) => release.category)).size;

    tools.textContent = formatNum(state.releases.length);
    downloads.textContent = formatNum(totalDownloads);
    categories.textContent = formatNum(totalCategories);
  }

  function getVisible() {
    const query = state.query.trim().toLowerCase();

    let list = state.releases.filter((release) => {
      if (state.category !== "all" && release.category !== state.category) return false;

      if (state.platform !== "all") {
        if (
          !release.platforms.includes(state.platform) &&
          !release.platforms.includes("All")
        ) {
          return false;
        }
      }

      if (!query) return true;

      const haystack = [
        release.name,
        release.tag,
        release.category,
        catLabel(release.category),
        release.platforms.join(" "),
        release.platforms.map(platformLabel).join(" "),
        release.tagline.en,
        release.tagline.hi,
        release.description.en,
        release.description.hi,
        release.version,
        release.assets.map((asset) => asset.name).join(" "),
      ]
        .join(" ")
        .toLowerCase();

      return haystack.indexOf(query) !== -1;
    });

    list = list.sort((a, b) => {
      if (state.sort === "downloads") return b.downloads - a.downloads;
      if (state.sort === "name") {
        return a.name.localeCompare(b.name, state.lang === "hi" ? "hi" : "en");
      }
      return new Date(b.publishedAt || 0) - new Date(a.publishedAt || 0);
    });

    return list;
  }

  function countLabel(visibleCount) {
    const total = state.releases.length;
    if (visibleCount === total) {
      return visibleCount === 1
        ? t("results.countOne")
        : t("results.count", { n: visibleCount });
    }
    return t("results.filtered", { n: visibleCount, total });
  }

  function cardHTML(release, index) {
    const tagline = release.tagline[state.lang] || release.tagline.en || release.tagline.hi || "";
    const platforms = release.platforms.map(platformLabel).join(" · ");
    const version = release.version ? "v" + release.version : "";
    const isWebApp = Boolean(release.openUrl);
    const openHref = isWebApp ? safeUrl(release.openUrl) : "";
    const trigger = isWebApp
      ? `data-action="open-app" data-url="${esc(openHref)}"`
      : `data-action="open" data-id="${esc(release.id)}"`;
    const aria = (isWebApp ? t("card.open") : t("card.details")) + ": " + release.name;
    const cta = isWebApp ? t("card.open") : t("card.details");

    return `
      <article class="card${isWebApp ? " card-web" : ""}" style="--i:${index}">
        <button type="button" class="card-hit" ${trigger}
          aria-label="${esc(aria)}"></button>

        <div class="card-head">
          <span class="tool-icon" aria-hidden="true">${esc(iconFor(release))}</span>
          <span class="chip-sm">${esc(catLabel(release.category))}</span>
        </div>

        <h3 class="card-name">${esc(release.name)}</h3>
        <p class="card-tagline">${esc(tagline)}</p>

        <div class="card-meta">
          ${version ? `<span>${esc(version)}</span>` : ""}
          <span>${esc(platforms)}</span>
          ${release.size ? `<span>${esc(release.size)}</span>` : ""}
          ${
            isWebApp
              ? ""
              : `<span title="${esc(t("modal.downloads"))}">⬇ ${esc(formatNum(release.downloads))}</span>`
          }
        </div>

        <div class="card-foot">
          <span class="free-tag">${esc(t("card.free"))}</span>
          <span class="card-cta">${esc(cta)} <span aria-hidden="true">→</span></span>
        </div>
      </article>`;
  }

  function renderResults() {
    if (state.loading) return;

    const grid = $("#grid");
    const count = $("#resultsCount");
    if (!grid) return;
    grid.setAttribute("aria-busy", "false");

    if (state.error) {
      grid.innerHTML = "";
      if (count) count.textContent = "";
      showState("error");
      return;
    }

    const list = getVisible();
    if (count) count.textContent = countLabel(list.length);

    if (!state.releases.length) {
      grid.innerHTML = "";
      showState("none");
      return;
    }

    if (!list.length) {
      grid.innerHTML = "";
      showState("empty");
      return;
    }

    hideState();
    grid.innerHTML = list.map(cardHTML).join("");
  }

  function showState(kind) {
    const box = $("#stateBox");
    if (!box) return;

    const config = {
      error: {
        icon: "⚠️",
        title: t("error.title"),
        body: t("error.body"),
        action: `<button type="button" class="btn btn-primary" data-action="retry">${esc(
          t("error.retry"),
        )}</button>`,
      },
      none: {
        icon: "📦",
        title: t("empty.noneTitle"),
        body: t("empty.noneBody"),
        action: `<button type="button" class="btn btn-ghost" data-action="retry">${esc(
          t("error.retry"),
        )}</button>`,
      },
      empty: {
        icon: "🔍",
        title: t("empty.title"),
        body: t("empty.body"),
        action: `<button type="button" class="btn btn-primary" data-action="clear">${esc(
          t("empty.clear"),
        )}</button>`,
      },
    }[kind];

    if (!config) return;

    box.innerHTML = `
      <span class="state-icon" aria-hidden="true">${config.icon}</span>
      <h3>${esc(config.title)}</h3>
      <p>${esc(config.body)}</p>
      ${config.action}`;
    box.hidden = false;
  }

  function hideState() {
    const box = $("#stateBox");
    if (!box) return;
    box.hidden = true;
    box.innerHTML = "";
  }

  function renderBanner() {
    const banner = $("#demoBanner");
    if (!banner) return;

    if (state.source === "demo") {
      banner.hidden = false;
      banner.innerHTML = `
        <span class="dot" aria-hidden="true"></span>
        <strong>${esc(t("demo.badge"))}</strong>
        <span>${esc(t("demo.note"))}</span>`;
    } else {
      banner.hidden = true;
      banner.innerHTML = "";
    }
  }

  /* ---------------------------------------------------------
     Rich text (very small markdown subset)
     --------------------------------------------------------- */

  function inline(text) {
    let out = esc(text);
    out = out.replace(/`([^`]+)`/g, "<code>$1</code>");
    out = out.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
    out = out.replace(
      /\[([^\]]+)\]\((https?:[^)\s]+)\)/g,
      '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>',
    );
    return out;
  }

  function renderRichText(source) {
    if (!source) return "";

    const blocks = String(source)
      .replace(/\r\n?/g, "\n")
      .trim()
      .split(/\n\s*\n/);

    return blocks
      .map((block) => {
        const lines = block
          .split("\n")
          .map((line) => line.trim())
          .filter(Boolean);

        if (!lines.length) return "";

        if (lines.every((line) => /^[-*]\s+/.test(line))) {
          return (
            "<ul>" +
            lines.map((line) => `<li>${inline(line.replace(/^[-*]\s+/, ""))}</li>`).join("") +
            "</ul>"
          );
        }

        if (lines.every((line) => /^\d+[.)]\s+/.test(line))) {
          return (
            "<ol>" +
            lines.map((line) => `<li>${inline(line.replace(/^\d+[.)]\s+/, ""))}</li>`).join("") +
            "</ol>"
          );
        }

        const heading = block.match(/^#{2,4}\s+(.+)$/);
        if (heading && lines.length === 1) {
          return `<h4>${inline(heading[1])}</h4>`;
        }

        return "<p>" + lines.map(inline).join("<br>") + "</p>";
      })
      .filter(Boolean)
      .join("");
  }

  /* ---------------------------------------------------------
     Modal
     --------------------------------------------------------- */

  function findRelease(id) {
    return state.releases.find((release) => String(release.id) === String(id));
  }

  function assetHTML(asset) {
    const meta = [
      formatBytes(asset.size),
      asset.downloads ? t("card.downloads", { n: formatNum(asset.downloads) }) : "",
    ]
      .filter(Boolean)
      .join(" · ");

    let action;
    if (state.source === "demo") {
      action = `<button type="button" class="btn btn-primary" data-action="demo-download">${esc(
        t("modal.download"),
      )}</button>`;
    } else {
      const url = safeUrl(asset.url);
      action = url
        ? `<a class="btn btn-primary" href="${esc(url)}" download rel="noopener noreferrer">${esc(
            t("modal.download"),
          )}</a>`
        : `<span class="file-meta">—</span>`;
    }

    return `
      <li class="file">
        <span class="file-icon" aria-hidden="true">⬇</span>
        <span class="file-info">
          <span class="file-name">${esc(asset.name)}</span>
          <span class="file-meta">${esc(meta)}</span>
        </span>
        ${action}
      </li>`;
  }

  function modalHTML(release) {
    const tagline = release.tagline[state.lang] || release.tagline.en || release.tagline.hi || "";
    const description =
      release.description[state.lang] || release.description.en || release.description.hi || "";
    const requirements =
      release.requirements[state.lang] || release.requirements.en || release.requirements.hi || "";
    const platforms = release.platforms.map(platformLabel).join(" · ");

    const facts = [
      [t("modal.version"), release.version ? "v" + release.version : ""],
      [t("modal.platform"), platforms],
      [t("modal.size"), release.size],
      [t("modal.license"), release.license],
      [t("modal.updated"), formatDate(release.publishedAt)],
      [t("modal.downloads"), formatNum(release.downloads)],
    ].filter((entry) => entry[1]);

    const openLink = safeUrl(release.openUrl);
    const files = release.openUrl
      ? `<div class="web-launch">
           <p class="muted">${esc(t("modal.webNote"))}</p>
           ${
             openLink
               ? `<a class="btn btn-primary" href="${esc(openLink)}">${esc(t("modal.open"))} →</a>`
               : ""
           }
         </div>`
      : release.assets.length
        ? '<ul class="files">' + release.assets.map(assetHTML).join("") + "</ul>"
        : `<p class="muted">${esc(t("modal.noFiles"))}</p>`;

    const githubUrl = safeUrl(release.htmlUrl);
    const copyValue = safeUrl(release.htmlUrl) || window.location.href.split("#")[0];

    return `
      <div class="modal-head">
        <span class="tool-icon lg" aria-hidden="true">${esc(iconFor(release))}</span>
        <div class="modal-title-wrap">
          <div class="modal-badges">
            <span class="chip-sm">${esc(catLabel(release.category))}</span>
            ${release.prerelease ? `<span class="chip-sm warn">${esc(t("modal.prerelease"))}</span>` : ""}
          </div>
          <h2 id="modalTitle">${esc(release.name)}</h2>
          ${tagline ? `<p class="muted">${esc(tagline)}</p>` : ""}
        </div>
        <button type="button" class="modal-close" data-action="close-modal"
          aria-label="${esc(t("modal.close"))}">✕</button>
      </div>

      <div class="modal-inner">
        ${
          description
            ? `<section>
                <h3>${esc(t("modal.what"))}</h3>
                <div class="rich">${renderRichText(description)}</div>
              </section>`
            : ""
        }

        ${
          requirements
            ? `<section>
                <h3>${esc(t("modal.requirements"))}</h3>
                <p class="muted">${esc(requirements)}</p>
              </section>`
            : ""
        }

        <section>
          <h3>${esc(release.openUrl ? t("modal.open") : t("modal.files"))}</h3>
          ${files}
        </section>

        <section>
          <div class="facts">
            ${facts
              .map(
                (fact) =>
                  `<div class="fact"><span>${esc(fact[0])}</span><strong>${esc(
                    fact[1],
                  )}</strong></div>`,
              )
              .join("")}
          </div>
        </section>

        <div class="modal-foot">
          ${
            githubUrl
              ? `<a class="btn btn-ghost" href="${esc(githubUrl)}" target="_blank"
                  rel="noopener noreferrer">${esc(t("modal.github"))} ↗</a>`
              : ""
          }
          <button type="button" class="btn btn-ghost" data-action="copy"
            data-copy="${esc(copyValue)}">${esc(t("copy.link"))}</button>
        </div>
      </div>`;
  }

  function openModal(id) {
    const release = findRelease(id);
    if (!release) return;

    state.openId = release.id;
    $("#modalContent").innerHTML = modalHTML(release);

    const dialog = $("#toolModal");
    if (dialog && !dialog.open) dialog.showModal();
    document.body.classList.add("modal-open");
  }

  function closeModal() {
    const dialog = $("#toolModal");
    if (dialog && dialog.open) dialog.close();
    document.body.classList.remove("modal-open");
    state.openId = null;
  }

  /* ---------------------------------------------------------
     Toast + clipboard
     --------------------------------------------------------- */

  let toastTimer = null;

  function toast(message) {
    const el = $("#toast");
    if (!el) return;
    el.textContent = message;
    el.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove("show"), 3200);
  }

  function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(text);
    }
    return new Promise((resolve, reject) => {
      const area = document.createElement("textarea");
      area.value = text;
      area.setAttribute("readonly", "");
      area.style.position = "fixed";
      area.style.top = "-1000px";
      document.body.appendChild(area);
      area.select();
      try {
        document.execCommand("copy") ? resolve() : reject(new Error("copy failed"));
      } catch (err) {
        reject(err);
      } finally {
        area.remove();
      }
    });
  }

  /* ---------------------------------------------------------
     Filters
     --------------------------------------------------------- */

  function clearFilters() {
    state.query = "";
    state.category = "all";
    state.platform = "all";
    state.sort = "newest";

    const input = $("#searchInput");
    if (input) input.value = "";

    refresh();
  }

  async function reload() {
    state.releases = [];
    state.error = null;
    state.loading = true;
    renderLoading();
    renderStats();
    await loadData();
    refresh();
  }

  /* ---------------------------------------------------------
     Events
     --------------------------------------------------------- */

  function bind() {
    const langBtn = $("#langBtn");
    if (langBtn) {
      langBtn.addEventListener("click", () => {
        state.lang = state.lang === "hi" ? "en" : "hi";
        try {
          localStorage.setItem("oot:lang", state.lang);
        } catch (err) {
          /* ignore */
        }
        refresh();
      });
    }

    const themeBtn = $("#themeBtn");
    if (themeBtn) {
      themeBtn.addEventListener("click", () => {
        state.theme = state.theme === "dark" ? "light" : "dark";
        try {
          localStorage.setItem("oot:theme", state.theme);
        } catch (err) {
          /* ignore */
        }
        applyTheme();
      });
    }

    const searchForm = $("#searchForm");
    if (searchForm) searchForm.addEventListener("submit", (event) => event.preventDefault());

    const searchInput = $("#searchInput");
    if (searchInput) {
      searchInput.addEventListener("input", (event) => {
        state.query = event.target.value;
        renderResults();
      });
    }

    document.addEventListener("keydown", (event) => {
      if (event.key === "/" && !isTyping(event.target)) {
        event.preventDefault();
        if (searchInput) searchInput.focus();
      }
    });

    const chips = $("#categoryChips");
    if (chips) {
      chips.addEventListener("click", (event) => {
        const button = event.target.closest("[data-category]");
        if (!button) return;
        state.category = button.dataset.category;
        renderChips();
        renderResults();
        const active = $("#categoryChips .chip.active");
        if (active) active.focus({ preventScroll: true });
      });
    }

    const platformSelect = $("#platformSelect");
    if (platformSelect) {
      platformSelect.addEventListener("change", (event) => {
        state.platform = event.target.value;
        renderResults();
      });
    }

    const sortSelect = $("#sortSelect");
    if (sortSelect) {
      sortSelect.addEventListener("change", (event) => {
        state.sort = event.target.value;
        renderResults();
      });
    }

    document.addEventListener("click", (event) => {
      const trigger = event.target.closest("[data-action]");
      if (!trigger) return;

      const action = trigger.dataset.action;

      if (action === "open") {
        openModal(trigger.dataset.id);
      } else if (action === "open-app") {
        const url = safeUrl(trigger.dataset.url);
        if (url) window.location.href = url;
      } else if (action === "close-modal") {
        closeModal();
      } else if (action === "retry") {
        reload();
      } else if (action === "clear") {
        clearFilters();
      } else if (action === "demo-download") {
        toast(t("demo.download"));
      } else if (action === "copy") {
        copyText(trigger.dataset.copy || window.location.href)
          .then(() => toast(t("copy.done")))
          .catch(() => toast(t("copy.link")));
      }
    });

    const dialog = $("#toolModal");
    if (dialog) {
      dialog.addEventListener("click", (event) => {
        if (event.target === dialog) closeModal();
      });
      dialog.addEventListener("close", () => {
        document.body.classList.remove("modal-open");
        state.openId = null;
      });
    }
  }

  /* ---------------------------------------------------------
     Init
     --------------------------------------------------------- */

  function init() {
    readPreferences();
    applyTheme();
    applyStaticText();
    bind();
    renderLoading();
    loadData().then(() => refresh());
  }

  init();
})();
