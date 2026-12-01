#!/usr/bin/env python3
"""Build the public St. Bonaventure season-history page.

Inputs
  data/sbu_game_log.xlsx               the SBU game log; the `sbu_media` tab is the
                                       source of truth for media links
  site/template.html                   the College Basketball History team page (MIT),
                                       patched at build time: St. Bonaventure only, and
                                       the Administrative column becomes Media
  data/manifest.json, programs.json,   upstream data files the page loads, refreshed
  teams/st-bonaventure.json, ...       from github.com/pollackelliott/college-basketball-history
Outputs
  index.html                           the web-facing site (GitHub Pages serves it)
  data/media.csv                       flat export of the sbu_media tab (for diffs/review)
  reports/exceptions.md                media rows that could not be published
"""
import csv, json, re, sys, urllib.request
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data" / "sbu_game_log.xlsx"
TEMPLATE = ROOT / "site" / "template.html"

PAPERS = {
    "daily-sentinel": "Daily Sentinel", "brooklyn-eagle": "Brooklyn Daily Eagle",
    "times-herald": "Olean Times Herald", "buffalo-courier-express": "Buffalo Courier-Express",
    "the-buffalo-news": "Buffalo Evening News", "the-brooklyn-citizen": "Brooklyn Citizen",
    "the-buffalo-times": "Buffalo Times", "elmira-star-gazette": "Elmira Star-Gazette",
    "democrat-and-chronicle": "Rochester Democrat and Chronicle",
    "bona-venture": "The Bona Venture", "sbu-archives": "SBU Archives",
}


IMAGE_EXT = {".jpg", ".jpeg", ".png", ".gif", ".webp"}
FILE_EXT = IMAGE_EXT | {".pdf"}
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def label_for_file(path: str) -> tuple[str, str]:
    """Label a hosted file named <research game ID>_<source>_<date>.ext, e.g.
    media/1932-33/BBH-MBB-1932-33-005_olean-times-herald_1933-01-15.pdf
      -> Olean Times Herald, Jan 15, 1933 (PDF)"""
    p = Path(path)
    kind = "pdf" if p.suffix.lower() == ".pdf" else "image"
    parts = p.stem.split("_")
    source = parts[1] if len(parts) > 1 else p.stem
    name = next((v for k, v in PAPERS.items() if source.startswith(k)), None) \
        or source.replace("-", " ").title()
    label = name
    if len(parts) > 2:
        m = re.match(r"(\d{4})(?:-(\d{2}))?(?:-(\d{2}))?", parts[2])
        if m:
            y, mo, d = m.groups()
            if mo and d:
                label += f", {MONTHS[int(mo) - 1]} {int(d)}, {y}"
            elif mo:
                label += f", {MONTHS[int(mo) - 1]} {y}"
            else:
                label += f", {y}"
    return kind, label + (" (PDF)" if kind == "pdf" else " (image)")


def label_for(url: str) -> tuple[str, str]:
    """Return (media_type, label) inferred from the URL or hosted file path."""
    if not url.startswith("http"):
        return label_for_file(url)
    m = re.search(r"/article/([^/]+)/", url)
    if m:
        for key, name in PAPERS.items():
            if m.group(1).startswith(key):
                return "newspaper", name
        return "newspaper", "Newspaper clipping"
    if "historyarchives" in url:
        return "newspaper", "The Bona Venture (campus paper)"
    if "newspapers.com/image" in url:
        return "newspaper", "Newspaper page (Newspapers.com)"
    return "link", "Related link"


def read_media():
    ws = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)["sbu_media"]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h else "" for h in rows[0]]
    col = {h: i for i, h in enumerate(header) if h}
    out = []
    for n, r in enumerate(rows[1:], start=2):
        get = lambda k: (str(r[col[k]]).strip() if col.get(k) is not None and r[col[k]] is not None else "")
        # Game reference: the historic research ID (BBH-MBB-1932-33-005) replaces the
        # older SBUnnn reference; accept either header so old workbooks still build.
        ref = get("sbu_historic_research_game_id") or get("sbu_game_reference")
        cid, url = get("canonical_game_id"), get("sbu_media")
        # A cell may hold a URL followed by a researcher note; keep only the URL.
        found = re.search(r"https?://\S+", url)
        if found:
            url = found.group(0)
        else:  # hosted file: normalise slashes, drop any leading ./ or /
            url = url.split("\n")[0].strip().replace("\\", "/").lstrip("./").lstrip("/")
        if not (cid or ref or url):
            continue
        mtype, label = label_for(url)
        out.append(dict(sheet_row=n, canonical_game_id=cid, research_game_id=ref,
                        media_type=mtype, label=label, url=url))
    return out


UPSTREAM_RAW = ("https://raw.githubusercontent.com/pollackelliott/"
                "college-basketball-history/main/site/data/")
TEAM = "st-bonaventure"
SITE_DATA = ROOT / "data"
SITE_FILES = ["manifest.json", "programs.json", "program-display-labels.json",
              "venue-name-periods.json", f"teams/{TEAM}.json"]

# Edits applied to the upstream page (site/template.html) so it shows only
# St. Bonaventure and puts a Media column where "Administrative" was.
PATCHES = [
    ("<title>College Basketball History</title>",
     "<title>St. Bonaventure Men's Basketball History</title>", 1),
    ('CBB HISTORY<small id="brandSubtitle">Schema-driven prototype</small>',
     'BONNIES HISTORY<small id="brandSubtitle">Game results &amp; newspaper clippings</small>', 1),
    ('(location.hash || "#home")',
     '(location.hash && !location.hash.startsWith("#home") ? location.hash : "#team/' + TEAM + '")', 2),
    ('<button type="button" class="back" onclick="goHome()">← All programs</button>', "", 1),
    ('document.title = "College Basketball History";',
     'document.title = "St. Bonaventure Men\'s Basketball History";', 1),
    # "Historic Media Coverage" filter after Type in Documented Game History
    ('<option value="POSTSEASON">Postseason</option></select></div><button type="button" class="filter-clear" onclick="clearTeamFilters(',
     '<option value="POSTSEASON">Postseason</option></select></div><div class="filter-field"><label for="mediaFilter">Historic Media Coverage</label><select id="mediaFilter" onchange="updateTeamGames(\'${key}\',0,true)"><option value=""></option><option value="linked">Linked</option></select></div><button type="button" class="filter-clear" onclick="clearTeamFilters(', 1),
    ('    state.type = document.getElementById("typeFilter").value;',
     '    state.type = document.getElementById("typeFilter").value;\n    state.media = document.getElementById("mediaFilter")?.value || "";', 1),
    ('    if (state.season && game.season !== state.season) return false;\n    if (state.type !== "all" && game.gameType !== state.type) return false;',
     '    if (state.season && game.season !== state.season) return false;\n    if (state.type !== "all" && game.gameType !== state.type) return false;\n    if (state.media === "linked" && !((window.SBU_MEDIA || {})[game.canonicalGameId] || []).length) return false;', 1),
    ('+ (state.type !== "all" ? 1 : 0);', '+ (state.type !== "all" ? 1 : 0) + (state.media ? 1 : 0);', 1),
    ('  if (type) type.value = "all";\n  updateTeamGames(key, 0, true);',
     '  if (type) type.value = "all";\n  state.media = "";\n  const media = document.getElementById("mediaFilter");\n  if (media) media.value = "";\n  updateTeamGames(key, 0, true);', 1),
    # Credit line under the team kicker in the top banner
    ("${esc(teamHistoryLabel(team))}</div></div></div></section>",
     "${esc(teamHistoryLabel(team))}</div><div class=\"team-credit\">Game data © 2026 Elliott Pollack, <a href=\"https://github.com/pollackelliott/college-basketball-history\" target=\"_blank\" rel=\"noopener\">College Basketball History</a> (MIT License) · Additional historic media research by <a href=\"https://github.com/stevekhayes\" target=\"_blank\" rel=\"noopener\">Steve Hayes</a>, SBU '88</div></div></div></section>", 1),
    # Linked-media results: season descending, then game date descending (undated last)
    ("  const maxPage = Math.max(0, Math.ceil(games.length / PAGE_SIZE) - 1);",
     """  if (state.media === "linked") {
    games.sort((a, b) => String(b.season || "").localeCompare(String(a.season || ""))
      || (a.date ? 0 : 1) - (b.date ? 0 : 1)
      || String(b.date || "").localeCompare(String(a.date || ""))
      || String(b.canonicalGameId || "").localeCompare(String(a.canonicalGameId || "")));
  }
  const maxPage = Math.max(0, Math.ceil(games.length / PAGE_SIZE) - 1);""", 1),
    ("<th>Administrative</th>", "<th>Media Coverage</th>", 2),
    ('rows.push(["Administrative", administrativeChip(game)]);',
     'rows.push(["Media Coverage", administrativeChip(game)]);', 1),
    ("function administrativeChip(game) {",
     """function administrativeChip(game) {
  const items = (window.SBU_MEDIA || {})[game.canonicalGameId] || [];
  if (!items.length) return '<span class="media-none">—</span>';
  const icon = '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg>';
  const svg = (d) => `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${d}</svg>`;
  const icons = {
    image: svg('<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/>'),
    pdf: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M8 13h8M8 17h5"/>'),
  };
  return items.map((m) => `<a class="media-link${icons[m.kind] ? " media-file" : ""}" href="${esc(m.url)}" target="_blank" rel="noopener" title="${esc(m.label)}" aria-label="${esc(m.label)} (opens in new tab)">${icons[m.kind] || icon}</a>`).join(" ");
}
function upstreamAdministrativeChip(game) {""", 1),
    ("</style>", """.media-link{display:inline-flex;align-items:center;justify-content:center;width:28px;height:28px;border-radius:6px;color:#1f4e79;text-decoration:none}
.media-link:hover{background:#1f4e7914}\n.media-link.media-file{color:#54261A}
.media-none{color:#9a948c}\n.team-credit{margin-top:6px;font-size:12px;color:#6b645c;line-height:1.4}\n.team-credit a{color:inherit;text-decoration:underline}
</style>""", 1),
    ("<script>", "<script>window.SBU_MEDIA = /*__MEDIA__*/null;\nwindow.SBU_DATA = /*__SITEDATA__*/null;</script>\n<script>", 1),
    ("async function fetchJSON(url) {",
     "async function fetchJSON(url) {\n  if (window.SBU_DATA && window.SBU_DATA[url]) return window.SBU_DATA[url];", 1),
    ('<footer id="siteFooter">', '<p class="attribution" style="max-width:1100px;margin:24px auto 0;padding:0 16px;font-size:12px;color:#6b645c">Game data and page design: <a href="https://github.com/pollackelliott/college-basketball-history">College Basketball History</a> (MIT license). Newspaper clippings: SBU game log.</p><footer id="siteFooter">', 1),
]


def fetch_site_data(offline: bool):
    """Refresh the upstream data files the page loads; keep cached copies on failure."""
    (SITE_DATA / "teams").mkdir(parents=True, exist_ok=True)
    for name in SITE_FILES:
        dest = SITE_DATA / name
        if not offline:
            try:
                with urllib.request.urlopen(UPSTREAM_RAW + name, timeout=90) as r:
                    dest.write_bytes(r.read())
                continue
            except Exception as e:
                print(f"upstream: could not fetch {name} ({e}); using cached copy")
        if not dest.exists():
            sys.exit(f"missing {dest} and no network copy available")
    # Publish only the St. Bonaventure page.
    programs = json.loads((SITE_DATA / "programs.json").read_text())
    for prog in programs["programs"]:
        prog["public_page_enabled"] = prog["program_key"] == TEAM
    (SITE_DATA / "programs.json").write_text(json.dumps(programs, separators=(",", ":")))
    manifest = json.loads((SITE_DATA / "manifest.json").read_text())
    manifest["public_page_count"] = 1
    (SITE_DATA / "manifest.json").write_text(json.dumps(manifest, indent=2))
    return json.loads((SITE_DATA / "teams" / f"{TEAM}.json").read_text())


def main():
    offline = "--offline" in sys.argv
    up = fetch_site_data(offline)
    games = {g["canonical_game_id"]: g for g in up["games"]}
    media = read_media()

    exceptions, published, seen = [], {}, set()
    for m in media:
        problem = None
        if not m["url"]:
            problem = "missing URL or file path"
        elif not m["url"].startswith("http"):
            if not m["url"].startswith("media/"):
                problem = "file path must start with media/"
            elif Path(m["url"]).suffix.lower() not in FILE_EXT:
                problem = "unsupported file type (use .jpg, .png, .gif, .webp or .pdf)"
            elif not (ROOT / m["url"]).is_file():
                problem = "file not found in repo (check spelling and capitals)"
        elif not m["canonical_game_id"]:
            problem = "no canonical_game_id (game not in upstream feed yet)"
        elif m["canonical_game_id"] not in games:
            problem = "canonical_game_id not in upstream feed (orphan)"
        elif (m["canonical_game_id"], m["url"]) in seen:
            problem = "duplicate link for this game"
        if problem:
            exceptions.append((m, problem))
            continue
        seen.add((m["canonical_game_id"], m["url"]))
        published.setdefault(m["canonical_game_id"], []).append({"label": m["label"], "url": m["url"], "kind": m["media_type"]})

    with open(ROOT / "data" / "media.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["canonical_game_id", "research_game_id", "media_type", "label", "url"])
        w.writeheader()
        for m in media:
            w.writerow({k: m[k] for k in w.fieldnames})

    lines = ["# Build exceptions", "",
             f"Media rows in sbu_media: {len(media)}  ",
             f"Published: {sum(len(v) for v in published.values())} links on {len(published)} games  ",
             f"Exceptions: {len(exceptions)}", ""]
    if exceptions:
        lines += ["| Sheet row | Research game ID | canonical_game_id | Problem |", "|---|---|---|---|"]
        lines += [f"| {m['sheet_row']} | {m['research_game_id']} | {m['canonical_game_id']} | {p} |"
                  for m, p in exceptions]
    (ROOT / "reports").mkdir(exist_ok=True)
    (ROOT / "reports" / "exceptions.md").write_text("\n".join(lines) + "\n")

    html = TEMPLATE.read_text()
    for old, new, count in PATCHES:
        found = html.count(old)
        if found != count:
            sys.exit(f"template patch failed: expected {count} of {old[:60]!r}, found {found}. "
                     "The upstream page layout changed; update PATCHES in scripts/build.py.")
        html = html.replace(old, new)
    blob = json.dumps(published, separators=(",", ":")).replace("</", "<\\/")
    html = html.replace("/*__MEDIA__*/null", blob)
    # Embed the data files so the page works on any host (and when opened from disk).
    site_data = {f"data/{name}": json.loads((SITE_DATA / name).read_text()) for name in SITE_FILES}
    html = html.replace("/*__SITEDATA__*/null",
                        json.dumps(site_data, separators=(",", ":")).replace("</", "<\\/"))
    (ROOT / "index.html").write_text(html)
    print(f"built index.html: {len(games)} games, "
          f"{sum(len(v) for v in published.values())} media links, {len(exceptions)} exceptions")


if __name__ == "__main__":
    main()
