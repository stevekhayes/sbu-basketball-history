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
    "the-buffalo-enquirer": "Buffalo Enquirer", "buffalo-courier": "Buffalo Courier",
    "the-ithaca-journal": "Ithaca Journal", "the-brooklyn-daily-times": "Brooklyn Daily Times",
    "the-herald-statesman": "Yonkers Herald Statesman", "the-knickerbocker-press": "Albany Knickerbocker Press",
    "the-washington-post": "Washington Post", "the-baltimore-sun": "Baltimore Sun",
    "poughkeepsie-eagle-news": "Poughkeepsie Eagle-News",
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
        # Unknown paper: use the slug before the game text, e.g. "the-leader-bona-..." -> "The Leader"
        paper = re.split(r"-(?:bona|sbu|st-bonaventure)\b", m.group(1))[0]
        if paper and paper != m.group(1):
            return "newspaper", paper.replace("-", " ").title()
        return "newspaper", "Newspaper clipping"
    if "historyarchives" in url:
        return "newspaper", "The Bona Venture (campus paper)"
    if "newspapers.com/image" in url:
        return "newspaper", "Newspaper page (Newspapers.com)"
    return "link", "Related link"


RESEARCH_FLAGS = {  # web_display_source values shown as research games
    "non-varsity": "Non-varsity",
    "varsity-per-media": "Varsity per media",
}
SITE_CODES = {"home": "HOME", "h": "HOME", "away": "AWAY", "a": "AWAY", "road": "AWAY",
              "neutral": "NEUTRAL", "n": "NEUTRAL"}


def media_refs(cell) -> list[str]:
    """All URLs / media/ paths in a cell (one per line); any other text is a note and ignored."""
    refs = []
    for line in str(cell or "").splitlines():
        line = line.strip()
        found = [u.rstrip(".,;:)]'\"") for u in re.findall(r"https?://\S+", line)]
        if found:
            refs += found
            continue
        path = line.replace("\\", "/").lstrip("./")
        if path.startswith("media/"):
            refs.append(path.split()[0])
    return refs


def sheet_rows(ws):
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h else "" for h in rows[0]]
    col = {h: i for i, h in enumerate(header) if h}

    def getter(r):
        def get(*names):
            for k in names:
                i = col.get(k)
                if i is not None and i < len(r) and r[i] is not None and str(r[i]).strip():
                    return r[i]
            return None
        return get
    return col, [(n, getter(r)) for n, r in enumerate(rows[1:], start=2)]


def read_workbook():
    """Return (media rows, research games) from the workbook's sbu_games tab.

    Media: every URL or media/ path in a row's sbu_media cell, attached to the row's
    canonical_game_id (or its research game ID, for research games).
    Research games: rows with no canonical_game_id whose web_display_source is a
    RESEARCH_FLAGS value. They are listed in the game table but never change CBBH
    data, records, opponent breakdowns or matchups."""
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
    source_tab = "sbu_games"
    cols, rows = sheet_rows(wb["sbu_games"])
    if "sbu_media" not in cols:
        print("note: sbu_games has no sbu_media column; reading the sbu_media tab")
        source_tab = "sbu_media"
        cols, rows = sheet_rows(wb["sbu_media"])
    media, research = [], []
    for n, get in rows:
        cid = str(get("canonical_game_id") or "").strip()
        ref = str(get("sbu_historic_research_game_id", "sbu_game_reference") or "").strip()
        flag = str(get("web_display_source") or "").strip().lower()
        season = str(get("sbu_season_label") or "").strip()
        is_research = bool(not cid and ref and flag in RESEARCH_FLAGS and source_tab == "sbu_games")
        if is_research:
            d = get("sbu_game_date_researched")
            date = d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else None
            pts, opp = get("sbu_pts"), get("sbu_opp_pts")
            num = lambda v: isinstance(v, (int, float))
            result = str(get("sbu_result") or "").strip().upper()[:1] or None
            if not result and num(pts) and num(opp):
                result = "W" if pts > opp else "L" if pts < opp else "T"
            opponent = str(get("sbu_opponent") or "Unknown opponent").strip()
            research.append({
                "canonicalGameId": ref, "research": flag, "researchLabel": RESEARCH_FLAGS[flag],
                "season": season, "date": date, "datePrecision": "EXACT" if date else "SEASON",
                "opponent": opponent,
                "opponentKey": "research:" + re.sub(r"[^a-z0-9]+", "-", opponent.lower()).strip("-"),
                "teamScore": int(pts) if num(pts) else None,
                "oppScore": int(opp) if num(opp) else None,
                "scoreKnown": bool(num(pts) and num(opp)),
                "result": result, "overtimePeriods": 0,
                "site": SITE_CODES.get(str(get("sbu_site") or "").strip().lower(), "UNKNOWN"),
                "venue": str(get("sbu_venue") or "—").strip(), "location": "",
                "gameType": "REGULAR_SEASON", "postseasonRound": None,
            })
        cell = get("sbu_media")
        if not cell:
            continue
        refs = media_refs(cell) or [str(cell).strip()]  # unparseable cells go to the report
        for url in refs:
            mtype, label = label_for(url)
            media.append(dict(sheet_row=f"{source_tab}!{n}",
                              canonical_game_id=cid or (ref if is_research else ""),
                              research_game_id=ref, media_type=mtype, label=label, url=url,
                              flag=flag))
    return media, research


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
    # --- Research games (web_display_source = non-varsity / varsity-per-media) ---
    # Shown in the Documented Game History table only; never added to DB.games, so
    # CBBH records, opponent breakdowns, matchups and streaks stay exactly upstream.
    ("  let games = [...allGames].sort((a, b) => gameSortValue(b).localeCompare(gameSortValue(a)));",
     "  let games = [...allGames, ...(window.SBU_RESEARCH || [])].sort((a, b) => gameSortValue(b).localeCompare(gameSortValue(a)));", 1),
    ("  for (const game of games) if (record[game.result] != null) record[game.result] += 1;",
     "  for (const game of games) if (!game.research && record[game.result] != null) record[game.result] += 1;\n  const researchShown = games.filter((game) => game.research).length;", 1),
    ("${fmtRecord(record.W, record.L, record.T)} · ${fmtNum(games.length)} games shown`;",
     "${games.length === researchShown && researchShown ? \"\" : `${fmtRecord(record.W, record.L, record.T)} · ${fmtNum(games.length - researchShown)} games shown`}${researchShown ? `${games.length === researchShown ? \"\" : \" · \"}<span class=\"research-note\">${games.length === researchShown ? \"\" : \"+ \"}${fmtNum(researchShown)} research game${researchShown === 1 ? \"\" : \"s\"} (not in record)</span>` : \"\"}`;", 1),
    ('function opponentLinkMarkup(teamKey, game, extraClass = "") {',
     'function opponentLinkMarkup(teamKey, game, extraClass = "") {\n  if (game.research) return `<span class="research-opp ${extraClass}">${esc(game.opponent)}</span>`;', 1),
    ("function gameTypeLabel(game, teamKey) {",
     "function gameTypeLabel(game, teamKey) {\nif (game.research) return `Research · ${game.researchLabel}`;", 1),
    ("function mobileGameTypeLabel(game, teamKey) {",
     "function mobileGameTypeLabel(game, teamKey) {\n  if (game.research) return `Research · ${game.researchLabel}`;", 1),
    ("    html += `<tr><td>${esc(formatGameDate(game))}</td>",
     "    html += `<tr${game.research ? ` class=\"research-row\" title=\"SBU historic research (${esc(game.researchLabel)}); not yet in the College Basketball History record and not counted in records\"` : \"\"}><td>${esc(formatGameDate(game))}</td>", 1),
    ("function seasonsFor(key) {\n  return (DB.seasons[key] || [])\n    .map((season) => season.season_label)\n    .filter(Boolean)",
     "function seasonsFor(key) {\n  return [...new Set([...(DB.seasons[key] || []).map((season) => season.season_label), ...(window.SBU_RESEARCH || []).map((game) => game.season)])]\n    .filter(Boolean)", 1),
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
.media-none{color:#9a948c}\n.research-row td{background:#faf6ea!important;font-style:italic;color:#4a4540}\n.research-row td:first-child{box-shadow:inset 3px 0 0 #BDB680}\n.research-opp{font-weight:600}\n.research-note{color:#7a6a3a}\n.team-credit{margin-top:6px;font-size:12px;color:#6b645c;line-height:1.4}\n.team-credit a{color:inherit;text-decoration:underline}
</style>""", 1),
    ("<script>", "<script>window.SBU_MEDIA = /*__MEDIA__*/null;\nwindow.SBU_DATA = /*__SITEDATA__*/null;\nwindow.SBU_RESEARCH = /*__RESEARCH__*/[];</script>\n<script>", 1),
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
    media, research = read_workbook()
    research_ids = {g["canonicalGameId"] for g in research}

    exceptions, published, seen = [], {}, set()
    for m in media:
        problem = None
        if not m["url"]:
            problem = "missing URL or file path"
        elif not m["url"].startswith("http") and not m["url"].startswith("media/"):
            problem = "not a URL, and file paths must start with media/"
        elif not m["url"].startswith("http") and Path(m["url"]).suffix.lower() not in FILE_EXT:
            problem = "unsupported file type (use .jpg, .png, .gif, .webp or .pdf)"
        elif not m["url"].startswith("http") and not (ROOT / m["url"]).is_file():
            problem = "file not found in repo (check spelling and capitals)"
        elif not m["canonical_game_id"]:
            problem = (f"no canonical_game_id and web_display_source '{m['flag']}' is not shown"
                       if m["flag"] else
                       "no canonical_game_id; set web_display_source to non-varsity or "
                       "varsity-per-media to show it as a research game")
        elif m["canonical_game_id"] not in games and m["canonical_game_id"] not in research_ids:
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
             f"Media links in workbook: {len(media)}  ",
             f"Published: {sum(len(v) for v in published.values())} links on {len(published)} games  ",
             f"Research games shown: {len(research)} "
             f"({', '.join(f'{v} {k}' for k, v in sorted(__import__('collections').Counter(g['research'] for g in research).items()))})  ",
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
    research_blob = json.dumps(sorted(research, key=lambda g: (g["season"], g["date"] or "")),
                               separators=(",", ":")).replace("</", "<\\/")
    html = html.replace("/*__RESEARCH__*/[]", research_blob)
    # Embed the data files so the page works on any host (and when opened from disk).
    site_data = {f"data/{name}": json.loads((SITE_DATA / name).read_text()) for name in SITE_FILES}
    html = html.replace("/*__SITEDATA__*/null",
                        json.dumps(site_data, separators=(",", ":")).replace("</", "<\\/"))
    (ROOT / "index.html").write_text(html)
    print(f"built index.html: {len(games)} games, "
          f"{sum(len(v) for v in published.values())} media links, {len(research)} research games, "
          f"{len(exceptions)} exceptions")


if __name__ == "__main__":
    main()
