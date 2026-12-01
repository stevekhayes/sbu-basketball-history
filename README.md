# St. Bonaventure Men's Basketball — Season History

A public site for browsing every St. Bonaventure men's basketball season, game by game, with newspaper clippings and other media linked to individual games.

**The site is `index.html`.** It uses the [College Basketball History](https://college-basketball-history.vercel.app/#team/st-bonaventure) team-page layout (MIT), limited to St. Bonaventure, with a **Media Coverage** column (link icon to the sbu_media URL) in place of Administrative. All data is embedded, so the single file works on any host or opened straight from disk.

## How it works

| Layer | Source | Notes |
|---|---|---|
| Game facts (dates, opponents, scores, sites) | [College Basketball History](https://github.com/pollackelliott/college-basketball-history) (CBBH) feed `st-bonaventure.json` | Upstream always wins. Send corrections there as GitHub issues. |
| Media links | `data/sbu_game_log.xlsx`, **`sbu_games` tab, `sbu_media` column** | One URL or `media/` path per line; several per cell are allowed. Other text in the cell is treated as a note and not published. |
| Research games | `sbu_games` rows with **no** `canonical_game_id` and `web_display_source` = `non-varsity` or `varsity-per-media` | Shown in the game table as "Research · …" rows, shaded, with no opponent link. **Not counted** in any record, opponent breakdown or matchup. |
| Join key | `canonical_game_id` (CBBG-xxxxxxx), or the research game ID for research games | |

`web_display_source` values: `CBBH-Project` (or blank) for upstream games; `non-varsity` or `varsity-per-media` to show a game upstream doesn't have. A row with no canonical ID and any other value is left off the site and listed in `reports/exceptions.md`. When upstream adds a game, fill in its `canonical_game_id`: the upstream version then replaces the research row automatically.

`scripts/build.py` reads the workbook and the upstream feed. It writes:

- `index.html`: the site (`site/template.html` patched by `PATCHES` in the build script). If upstream redesigns its page and you re-copy it, the build stops with a clear message when a patch no longer matches.
- `data/media.csv`: a flat list of every published media link, so changes show up in diffs
- `reports/exceptions.md`: media rows that were skipped (orphan IDs, bad URLs, duplicates)
- `data/manifest.json`, `programs.json`, `teams/st-bonaventure.json`, etc.: upstream data files the page loads, refreshed each build (cached copies are used if the download fails)

## Adding media

1. Put the URL or `media/` path in the game's `sbu_media` cell on the `sbu_games` tab (one per line).
2. Commit the updated `data/sbu_game_log.xlsx`, either from the GitHub web UI ("Add file → Upload files") or with git.
3. The **Build site** action rebuilds `index.html` and commits it. Check `reports/exceptions.md` for any skipped rows.

Every row in `sbu_media` is published. Keep links you haven't checked yet in another tab until they are verified.

## Adding an image or PDF you host

Put the file in `media/<season>/` named `<research-game-id>_<source>_<date>.ext`, e.g. `media/1932-33/BBH-MBB-1932-33-005_olean-times-herald_1933-01-15.jpg`. Then put that path in the game's `sbu_media` cell on `sbu_games`. See `media/README.md` for the full naming rules. Hosted files get an image or PDF icon on the site; outside links keep the link icon.

## Build locally

```bash
pip install openpyxl
python scripts/build.py            # fetches the latest upstream feed
python scripts/build.py --offline  # uses the cached feed
```

## GitHub Pages setup

Settings → Pages → Source: **Deploy from a branch** → `main` / `/ (root)`.
Settings → Actions → General → Workflow permissions: **Read and write**, so the build can commit.

Game data: College Basketball History project, MIT license.
