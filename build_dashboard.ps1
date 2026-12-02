<#
.SYNOPSIS
    Generates a self-contained interactive HTML dashboard for North Georgia Property Scout.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    $Listings = @(),
    [Parameter(Mandatory = $true)]
    $Config,
    [Parameter(Mandatory = $true)]
    $UsageTracker,
    [Parameter(Mandatory = $true)]
    $ProviderStatus,
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,
    [switch]$IsDemo
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$payload = [ordered]@{
    generated_at = (Get-Date).ToString("yyyy-MM-dd hh:mm tt")
    is_demo      = [bool]$IsDemo
    config       = [ordered]@{
        search_name = $Config.search_name
        region_desc = $Config.region.description
        price_min   = $Config.criteria.price_min
        price_max   = $Config.criteria.price_max
        min_acres   = $Config.criteria.min_acres
        ideal_acres = $Config.criteria.ideal_acres
        min_beds    = $Config.criteria.min_beds
        realty_cap  = $Config.apis.realty_in_us.monthly_limit
        zillow_cap  = $Config.apis.zillow_openwebninja.monthly_limit
    }
    usage        = $UsageTracker
    providers    = $ProviderStatus
    listings     = @($Listings)
}

# Prevent </script> injection inside embedded JSON
$jsonData = ($payload | ConvertTo-Json -Depth 10 -Compress) -replace "</script>", "<\/script>"

$htmlTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover" />
<meta name="apple-mobile-web-app-capable" content="yes" />
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
<meta name="apple-mobile-web-app-title" content="NGA Scout" />
<meta name="theme-color" content="#0f1419" />
<title>North Georgia Property Scout</title>
<style>
  :root {
    --bg: #0f1419;
    --surface: #171e26;
    --surface-2: #1f2933;
    --border: #2c3947;
    --text: #e6edf3;
    --muted: #8b9bb0;
    --accent: #3fb950;
    --accent-soft: rgba(63, 185, 80, 0.14);
    --blue: #58a6ff;
    --blue-soft: rgba(88, 166, 255, 0.15);
    --amber: #e3b341;
    --amber-soft: rgba(227, 179, 65, 0.15);
    --purple: #bc8cff;
    --purple-soft: rgba(188, 140, 255, 0.16);
    --rose: #f778ba;
    --rose-soft: rgba(247, 120, 186, 0.15);
    --red: #f85149;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Inter, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.45;
  }
  .container { max-width: 1320px; margin: 0 auto; padding: 24px 20px 60px; }
  .demo-banner {
    background: var(--amber-soft);
    border: 1px solid var(--amber);
    color: var(--amber);
    padding: 10px 14px;
    border-radius: 10px;
    margin-bottom: 18px;
    font-size: 14px;
    font-weight: 500;
  }
  header {
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: flex-end;
    gap: 16px;
    margin-bottom: 22px;
    border-bottom: 1px solid var(--border);
    padding-bottom: 16px;
  }
  h1 { margin: 0 0 6px; font-size: 26px; letter-spacing: -0.02em; }
  .subtitle { color: var(--muted); font-size: 14px; }
  .meta-right { text-align: right; color: var(--muted); font-size: 13px; }
  .stats-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
    gap: 12px;
    margin-bottom: 20px;
  }
  .stat-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
  }
  .stat-label { color: var(--muted); font-size: 12px; text-transform: uppercase; letter-spacing: 0.05em; }
  .stat-value { font-size: 26px; font-weight: 700; margin-top: 4px; }
  .controls {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
    margin-bottom: 20px;
    display: flex;
    flex-direction: column;
    gap: 12px;
  }
  .control-row {
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
  }
  input[type="text"], select {
    background: var(--surface-2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 8px 12px;
    border-radius: 8px;
    font-size: 14px;
  }
  input[type="text"] { flex: 1; min-width: 220px; }
  .pill {
    background: var(--surface-2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 6px 12px;
    border-radius: 999px;
    font-size: 13px;
    cursor: pointer;
    user-select: none;
    transition: all 0.15s ease;
  }
  .pill:hover { border-color: var(--blue); }
  .pill.active { background: var(--blue-soft); border-color: var(--blue); color: var(--blue); font-weight: 600; }
  .pill.active-green { background: var(--accent-soft); border-color: var(--accent); color: var(--accent); font-weight: 600; }
  .pill.active-purple { background: var(--purple-soft); border-color: var(--purple); color: var(--purple); font-weight: 600; }
  .pill.active-amber { background: var(--amber-soft); border-color: var(--amber); color: var(--amber); font-weight: 600; }
  .grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(min(100%, 340px), 1fr));
    gap: 16px;
  }
  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 14px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    transition: transform 0.15s ease, border-color 0.15s ease;
  }
  .card:hover { transform: translateY(-2px); border-color: #465a70; }
  .card.starred { border-color: var(--amber); }
  .card-photo {
    height: 220px;
    background: linear-gradient(135deg, #1b2836, #243846);
    position: relative;
    display: flex;
    align-items: center;
    justify-content: center;
    color: var(--muted);
    font-size: 13px;
    overflow: hidden;
  }
  .card-photo img { width: 100%; height: 100%; object-fit: cover; }
  .score-chip {
    position: absolute;
    top: 10px;
    right: 10px;
    background: rgba(15, 20, 25, 0.88);
    border: 1px solid var(--border);
    padding: 4px 10px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
  }
  .score-high { color: var(--accent); border-color: var(--accent); }
  .score-mid { color: var(--amber); border-color: var(--amber); }
  .new-chip {
    position: absolute;
    top: 10px;
    left: 10px;
    background: var(--blue);
    color: #08121d;
    padding: 3px 9px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 800;
    letter-spacing: 0.04em;
  }
  .card-body { padding: 16px; display: flex; flex-direction: column; gap: 10px; flex: 1; }
  .price-row { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; }
  .price { font-size: 23px; font-weight: 800; }
  .price-drop { color: var(--accent); font-size: 12px; font-weight: 700; background: var(--accent-soft); padding: 2px 8px; border-radius: 6px; }
  .address { font-size: 15px; font-weight: 600; }
  .sub-addr { font-size: 13px; color: var(--muted); }
  .specs { display: flex; flex-wrap: wrap; gap: 12px; font-size: 13px; color: #c7d3e0; }
  .specs strong { color: var(--text); }
  .badges { display: flex; flex-wrap: wrap; gap: 6px; }
  .badge {
    font-size: 12px;
    font-weight: 600;
    padding: 3px 9px;
    border-radius: 999px;
  }
  .b-acres { background: var(--accent-soft); color: var(--accent); }
  .b-fiber { background: var(--purple-soft); color: var(--purple); }
  .b-internet { background: var(--blue-soft); color: var(--blue); }
  .b-barn { background: var(--amber-soft); color: var(--amber); }
  .snippet-box {
    background: var(--surface-2);
    border-left: 3px solid var(--blue);
    padding: 8px 10px;
    border-radius: 6px;
    font-size: 12.5px;
    color: #c8d6e5;
  }
  .snippet-box.fiber { border-left-color: var(--purple); }
  .snippet-box.internet { border-left-color: var(--blue); }
  .snippet-box.barn { border-left-color: var(--amber); }
  .snippet-label { font-weight: 700; font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; display: block; margin-bottom: 2px; }
  details { font-size: 13px; color: var(--muted); }
  details summary { cursor: pointer; color: var(--blue); font-size: 12.5px; }
  .card-actions {
    margin-top: auto;
    padding-top: 10px;
    border-top: 1px solid var(--border);
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
  }
  .links { display: flex; flex-wrap: wrap; gap: 6px; }
  .btn {
    text-decoration: none;
    background: var(--surface-2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 5px 10px;
    border-radius: 7px;
    font-size: 12.5px;
    cursor: pointer;
  }
  .btn:hover { border-color: var(--blue); color: var(--blue); }
  .btn-star.on { border-color: var(--amber); color: var(--amber); background: var(--amber-soft); }
  .footer-quota {
    margin-top: 28px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
    font-size: 13px;
    color: var(--muted);
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    gap: 12px;
  }
  .empty {
    text-align: center;
    padding: 48px 20px;
    color: var(--muted);
    background: var(--surface);
    border: 1px dashed var(--border);
    border-radius: 12px;
  }
  @media (max-width: 640px) {
    .container { padding: 14px 12px 48px; }
    h1 { font-size: 21px; }
    .meta-right { text-align: left; }
    .stats-grid { grid-template-columns: repeat(2, 1fr); gap: 8px; }
    .stat-card { padding: 10px 12px; }
    .stat-value { font-size: 22px; }
    .controls { padding: 12px; }
    input[type="text"], select { width: 100%; min-width: 0; font-size: 16px; }
    .pill { padding: 8px 13px; font-size: 13px; }
    .card-photo { height: 200px; }
    .btn { padding: 8px 12px; font-size: 13px; }
  }
</style>
</head>
<body>
<div class="container">
  <div id="demoBanner" class="demo-banner" style="display:none;">
    DEMO PREVIEW: Showing realistic sample North Georgia listings so you can test filtering, bonus scoring, and layout. Add your RapidAPI key in <code>.env</code> and run <code>.\scout.ps1</code> for live listings.
  </div>

  <header>
    <div>
      <h1 id="pageTitle">North Georgia Property Scout</h1>
      <div class="subtitle" id="criteriaLine"></div>
    </div>
    <div class="meta-right">
      <div id="updatedAt"></div>
      <div id="resultCount"></div>
    </div>
  </header>

  <div class="stats-grid" id="statsGrid"></div>

  <div class="controls">
    <div class="control-row">
      <input type="text" id="searchBox" placeholder="Search city, county, street, or description (e.g. creek, pasture, Dahlonega)..." />
      <select id="countyFilter"><option value="">All Counties</option></select>
      <select id="sortBy">
        <option value="score">Sort: Best Match Score</option>
        <option value="acres">Sort: Most Acres</option>
        <option value="price_asc">Sort: Price (Low to High)</option>
        <option value="price_desc">Sort: Price (High to Low)</option>
        <option value="newest">Sort: Newest Discovered</option>
      </select>
    </div>
    <div class="control-row">
      <button class="pill" data-filter="is_new">New Only</button>
      <button class="pill" data-filter="price_drop">Price Drops</button>
      <button class="pill" data-filter="has_ideal_acres" data-active-cls="active-green">10+ Acres</button>
      <button class="pill" data-filter="has_fiber" data-active-cls="active-purple">Fiber Internet</button>
      <button class="pill" data-filter="has_internet" data-active-cls="active">Internet</button>
      <button class="pill" data-filter="has_barn" data-active-cls="active-amber">Barn / Workshop</button>
      <button class="pill" data-filter="starred" data-active-cls="active-amber">Favorites</button>
      <button class="pill" id="toggleHiddenBtn">Show Dismissed (0)</button>
    </div>
  </div>

  <div id="grid" class="grid"></div>

  <div class="footer-quota" id="footerQuota"></div>
</div>

<script>
const DATA = __DATA_JSON__;

const STORAGE_STAR = "nga_scout_starred_v1";
const STORAGE_HIDE = "nga_scout_hidden_v1";
let starred = new Set(JSON.parse(localStorage.getItem(STORAGE_STAR) || "[]"));
let hidden = new Set(JSON.parse(localStorage.getItem(STORAGE_HIDE) || "[]"));
let showHidden = false;
const activeFilters = new Set();

function savePrefs() {
  localStorage.setItem(STORAGE_STAR, JSON.stringify([...starred]));
  localStorage.setItem(STORAGE_HIDE, JSON.stringify([...hidden]));
}

function fmtMoney(n) {
  if (n == null || isNaN(n)) return "N/A";
  return "$" + Number(n).toLocaleString("en-US", { maximumFractionDigits: 0 });
}

function esc(s) {
  if (s == null) return "";
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function init() {
  if (DATA.is_demo) document.getElementById("demoBanner").style.display = "block";
  const cfg = DATA.config;
  document.getElementById("pageTitle").textContent = cfg.search_name + (DATA.is_demo ? " (Demo)" : "");
  document.getElementById("criteriaLine").textContent =
    `${cfg.region_desc} • ${fmtMoney(cfg.price_min)} – ${fmtMoney(cfg.price_max)} • ${cfg.min_acres}+ acres (ideal ${cfg.ideal_acres}+) • ${cfg.min_beds}+ beds`;
  document.getElementById("updatedAt").textContent = "Last updated: " + DATA.generated_at;

  const list = DATA.listings || [];
  const counties = [...new Set(list.map(x => x.county).filter(Boolean))].sort();
  const cSel = document.getElementById("countyFilter");
  counties.forEach(c => {
    const opt = document.createElement("option");
    opt.value = c;
    opt.textContent = c + " County";
    cSel.appendChild(opt);
  });

  const stats = [
    { label: "Active Matches", val: list.length },
    { label: "New This Run", val: list.filter(x => x.is_new).length },
    { label: "Price Drops", val: list.filter(x => (x.price_drop || 0) > 0).length },
    { label: "10+ Acres", val: list.filter(x => x.has_ideal_acres).length },
    { label: "Fiber Internet", val: list.filter(x => x.has_fiber).length },
    { label: "Internet Listed", val: list.filter(x => x.has_internet || x.has_fiber).length },
    { label: "Barn / Workshop", val: list.filter(x => x.has_barn).length }
  ];
  document.getElementById("statsGrid").innerHTML = stats.map(s =>
    `<div class="stat-card"><div class="stat-label">${s.label}</div><div class="stat-value">${s.val}</div></div>`
  ).join("");

  const u = DATA.usage || { month: "", counts: {} };
  const provHtml = Object.entries(DATA.providers || {}).map(([k, v]) =>
    `<span><strong>${esc(k)}:</strong> ${esc(v.message || "")}</span>`
  ).join(" &nbsp;|&nbsp; ");
  document.getElementById("footerQuota").innerHTML =
    `<div>${provHtml}</div>
     <div><strong>Monthly API Quota (${esc(u.month)}):</strong> Realty in US ${(u.counts && u.counts.realty_in_us) || 0}/${cfg.realty_cap} &nbsp;•&nbsp; Zillow ${(u.counts && u.counts.zillow_openwebninja) || 0}/${cfg.zillow_cap}</div>`;

  document.getElementById("searchBox").addEventListener("input", render);
  document.getElementById("countyFilter").addEventListener("change", render);
  document.getElementById("sortBy").addEventListener("change", render);
  document.querySelectorAll(".pill[data-filter]").forEach(btn => {
    btn.addEventListener("click", () => {
      const f = btn.dataset.filter;
      const cls = btn.dataset.activeCls || "active";
      if (activeFilters.has(f)) {
        activeFilters.delete(f);
        btn.classList.remove("active", "active-green", "active-purple", "active-amber");
      } else {
        activeFilters.add(f);
        btn.classList.add(cls);
      }
      render();
    });
  });
  document.getElementById("toggleHiddenBtn").addEventListener("click", () => {
    showHidden = !showHidden;
    document.getElementById("toggleHiddenBtn").classList.toggle("active", showHidden);
    render();
  });

  render();
}

function render() {
  const q = document.getElementById("searchBox").value.trim().toLowerCase();
  const county = document.getElementById("countyFilter").value;
  const sortBy = document.getElementById("sortBy").value;
  const all = DATA.listings || [];

  document.getElementById("toggleHiddenBtn").textContent =
    (showHidden ? "Showing Dismissed" : "Show Dismissed") + ` (${hidden.size})`;

  let filtered = all.filter(item => {
    if (!showHidden && hidden.has(item.key)) return false;
    if (county && item.county !== county) return false;
    if (activeFilters.has("is_new") && !item.is_new) return false;
    if (activeFilters.has("price_drop") && !((item.price_drop || 0) > 0)) return false;
    if (activeFilters.has("has_ideal_acres") && !item.has_ideal_acres) return false;
    if (activeFilters.has("has_fiber") && !item.has_fiber) return false;
    if (activeFilters.has("has_internet") && !(item.has_internet || item.has_fiber)) return false;
    if (activeFilters.has("has_barn") && !item.has_barn) return false;
    if (activeFilters.has("starred") && !starred.has(item.key)) return false;
    if (q) {
      const hay = `${item.street} ${item.city} ${item.county} ${item.zip} ${item.description} ${item.features_text}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  filtered.sort((a, b) => {
    if (sortBy === "acres") return (b.acres || 0) - (a.acres || 0);
    if (sortBy === "price_asc") return (a.price || 0) - (b.price || 0);
    if (sortBy === "price_desc") return (b.price || 0) - (a.price || 0);
    if (sortBy === "newest") return String(b.first_seen || "").localeCompare(String(a.first_seen || ""));
    return ((b.score || 0) - (a.score || 0)) || ((b.acres || 0) - (a.acres || 0)) || ((a.price || 0) - (b.price || 0));
  });

  document.getElementById("resultCount").textContent = `Showing ${filtered.length} of ${all.length} active properties`;

  const grid = document.getElementById("grid");
  if (filtered.length === 0) {
    grid.innerHTML = `<div class="empty" style="grid-column:1/-1;">No properties match your current filters. Try clearing a filter toggle above.</div>`;
    return;
  }

  grid.innerHTML = filtered.map(item => {
    const isStar = starred.has(item.key);
    const isHide = hidden.has(item.key);
    const scoreCls = item.score >= 65 ? "score-high" : (item.score >= 30 ? "score-mid" : "");
    const rawPhoto = item.photo_url || "";
    const hiResPhoto = rawPhoto.replace(/^(https?:\/\/[^/]*rdcpix\.com\/.*)s\.jpg(\?.*)?$/i, "$1od-w1024_h768.webp");
    const photoHtml = hiResPhoto
      ? `<img src="${esc(hiResPhoto)}" data-fallback="${esc(rawPhoto)}" onerror="if(this.dataset.fallback && this.src!==this.dataset.fallback){this.src=this.dataset.fallback;}" alt="Property photo" loading="lazy" />`
      : `<span>${esc(item.city || "North Georgia")} • ${esc(item.acres)} Acres</span>`;

    const badges = [];
    if (item.has_ideal_acres) badges.push(`<span class="badge b-acres">10+ Acres (${esc(item.acres)} ac)</span>`);
    if (item.has_fiber) badges.push(`<span class="badge b-fiber">Fiber Internet</span>`);
    else if (item.has_internet) badges.push(`<span class="badge b-internet">Internet</span>`);
    if (item.has_barn) badges.push(`<span class="badge b-barn">Barn / Workshop</span>`);

    const snips = item.bonus_snippets || {};
    let snipHtml = "";
    if (snips.fiber) snipHtml += `<div class="snippet-box fiber"><span class="snippet-label">Fiber Mention</span>"${esc(snips.fiber)}"</div>`;
    if (snips.internet) snipHtml += `<div class="snippet-box internet"><span class="snippet-label">Internet Mention</span>"${esc(snips.internet)}"</div>`;
    if (snips.barn) snipHtml += `<div class="snippet-box barn"><span class="snippet-label">Barn / Workshop Mention</span>"${esc(snips.barn)}"</div>`;

    const urls = item.urls || {};
    let linksHtml = "";
    if (urls.realty_in_us) linksHtml += `<a class="btn" href="${esc(urls.realty_in_us)}" target="_blank" rel="noopener">Realtor.com</a>`;
    if (urls.zillow) linksHtml += `<a class="btn" href="${esc(urls.zillow)}" target="_blank" rel="noopener">Zillow</a>`;
    if (item.lat && item.lon) linksHtml += `<a class="btn" href="https://www.google.com/maps/search/?api=1&query=${item.lat},${item.lon}" target="_blank" rel="noopener">Map</a>`;

    const dropHtml = (item.price_drop || 0) > 0 ? `<span class="price-drop">-${fmtMoney(item.price_drop)}</span>` : "";
    const descHtml = item.description
      ? `<details><summary>Read full listing description</summary><p>${esc(item.description)}</p></details>`
      : `<div class="sub-addr">Description pending detail enrichment on next run</div>`;

    return `
      <article class="card ${isStar ? "starred" : ""}">
        <div class="card-photo">
          ${photoHtml}
          ${item.is_new ? `<span class="new-chip">NEW</span>` : ""}
          <span class="score-chip ${scoreCls}">Match ${item.score}/100</span>
        </div>
        <div class="card-body">
          <div class="price-row">
            <div class="price">${fmtMoney(item.price)}</div>
            ${dropHtml}
          </div>
          <div>
            <div class="address">${esc(item.street)}</div>
            <div class="sub-addr">${esc(item.city)}, ${esc(item.state)} ${esc(item.zip)}${item.county ? " • " + esc(item.county) + " County" : ""}</div>
          </div>
          <div class="specs">
            <span><strong>${esc(item.acres)}</strong> acres</span>
            <span><strong>${esc(item.beds)}</strong> bd</span>
            <span><strong>${esc(item.baths != null ? item.baths : "?")}</strong> ba</span>
            ${item.sqft ? `<span><strong>${Number(item.sqft).toLocaleString()}</strong> sqft</span>` : ""}
            ${item.year_built ? `<span>Built ${esc(item.year_built)}</span>` : ""}
          </div>
          ${badges.length ? `<div class="badges">${badges.join("")}</div>` : ""}
          ${snipHtml}
          ${descHtml}
          <div class="card-actions">
            <div class="links">${linksHtml}</div>
            <div class="links">
              <button class="btn btn-star ${isStar ? "on" : ""}" onclick="toggleStar('${esc(item.key)}')">${isStar ? "★ Saved" : "☆ Save"}</button>
              <button class="btn" onclick="toggleHide('${esc(item.key)}')">${isHide ? "Restore" : "Dismiss"}</button>
            </div>
          </div>
        </div>
      </article>`;
  }).join("");
}

window.toggleStar = function(k) {
  if (starred.has(k)) starred.delete(k); else starred.add(k);
  savePrefs();
  render();
};

window.toggleHide = function(k) {
  if (hidden.has(k)) hidden.delete(k); else hidden.add(k);
  savePrefs();
  render();
};

init();
</script>
</body>
</html>
'@

$finalHtml = $htmlTemplate.Replace("__DATA_JSON__", $jsonData)
$finalHtml | Set-Content -Path $OutputPath -Encoding UTF8
