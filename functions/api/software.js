/**
 * Cloudflare Pages Function — GET /api/software?owner=...&repo=...
 *
 * GitHub Releases ko proxy karta hai, response ko 5 minute ke liye
 * Cloudflare edge cache mein rakhta hai (rate limit bachane ke liye).
 *
 * Optional environment variables:
 *   GITHUB_TOKEN   — fine-grained read-only token (rate limit 60/hr -> 5000/hr)
 *   GITHUB_OWNER   — default owner, agar query param na ho
 *   GITHUB_REPO    — default repo, agar query param na ho
 */

const CACHE_SECONDS = 300;
const MAX_PAGES = 3;
const PER_PAGE = 100;

function json(data, status, extraHeaders) {
  return new Response(JSON.stringify(data), {
    status: status || 200,
    headers: Object.assign(
      {
        "content-type": "application/json; charset=utf-8",
        "access-control-allow-origin": "*",
        "x-content-type-options": "nosniff",
      },
      extraHeaders || {},
    ),
  });
}

function isValidName(value) {
  return typeof value === "string" && /^[A-Za-z0-9_.-]{1,100}$/.test(value);
}

function simplifyRelease(release) {
  return {
    id: release.id,
    tag_name: release.tag_name || "",
    name: release.name || release.tag_name || "",
    body: release.body || "",
    published_at: release.published_at || release.created_at || "",
    html_url: release.html_url || "",
    prerelease: Boolean(release.prerelease),
    draft: Boolean(release.draft),
    assets: (release.assets || []).map((asset) => ({
      name: asset.name || "file",
      size: Number(asset.size) || 0,
      download_count: Number(asset.download_count) || 0,
      browser_download_url: asset.browser_download_url || "",
      content_type: asset.content_type || "",
    })),
  };
}

async function fetchReleases(owner, repo, token) {
  const headers = {
    accept: "application/vnd.github+json",
    "user-agent": "online-office-tools",
  };
  if (token) headers.authorization = "Bearer " + token;

  const collected = [];

  for (let page = 1; page <= MAX_PAGES; page += 1) {
    const url =
      "https://api.github.com/repos/" +
      encodeURIComponent(owner) +
      "/" +
      encodeURIComponent(repo) +
      "/releases?per_page=" +
      PER_PAGE +
      "&page=" +
      page;

    const response = await fetch(url, { headers });

    if (response.status === 404) {
      const error = new Error("Repository not found. Check owner/repo in config.js.");
      error.status = 404;
      throw error;
    }

    if (response.status === 403 || response.status === 429) {
      const remaining = response.headers.get("x-ratelimit-remaining");
      if (remaining === "0") {
        const reset = Number(response.headers.get("x-ratelimit-reset")) || 0;
        const minutes = reset
          ? Math.max(1, Math.ceil((reset * 1000 - Date.now()) / 60000))
          : 60;
        const error = new Error(
          "GitHub API rate limit reached. Add a GITHUB_TOKEN secret or try again in " +
            minutes +
            " minute(s).",
        );
        error.status = 429;
        throw error;
      }
    }

    if (!response.ok) {
      const error = new Error("GitHub API error (HTTP " + response.status + ").");
      error.status = 502;
      throw error;
    }

    const pageItems = await response.json();
    if (!Array.isArray(pageItems)) break;

    pageItems.forEach((release) => {
      if (!release.draft) collected.push(simplifyRelease(release));
    });

    if (pageItems.length < PER_PAGE) break;
  }

  return collected;
}

export async function onRequestGet(context) {
  const { request, env } = context;
  const url = new URL(request.url);

  const owner = (url.searchParams.get("owner") || env.GITHUB_OWNER || "").trim();
  const repo = (url.searchParams.get("repo") || env.GITHUB_REPO || "").trim();

  if (!isValidName(owner) || !isValidName(repo)) {
    return json(
      {
        error: "invalid_repo",
        message:
          "Provide ?owner=NAME&repo=NAME, or set GITHUB_OWNER and GITHUB_REPO environment variables.",
      },
      400,
    );
  }

  const cache = caches.default;
  const cacheUrl = new URL(url.origin + "/api/software");
  cacheUrl.searchParams.set("owner", owner);
  cacheUrl.searchParams.set("repo", repo);
  const cacheKey = new Request(cacheUrl.toString(), { method: "GET" });

  const cached = await cache.match(cacheKey);
  if (cached) return cached;

  try {
    const releases = await fetchReleases(owner, repo, env.GITHUB_TOKEN);
    const payload = {
      owner,
      repo,
      source: "github",
      fetchedAt: new Date().toISOString(),
      releases,
    };

    const response = json(payload, 200, {
      "cache-control": "public, max-age=" + CACHE_SECONDS,
    });

    context.waitUntil(cache.put(cacheKey, response.clone()));
    return response;
  } catch (err) {
    return json(
      {
        error: "upstream_error",
        message: err && err.message ? err.message : "Could not fetch releases.",
      },
      (err && err.status) || 502,
      { "cache-control": "no-store" },
    );
  }
}
