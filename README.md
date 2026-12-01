# St. Bonaventure Men's Basketball — Season History

A public site for browsing every St. Bonaventure men's basketball season, game by game, with newspaper clippings and other media linked to individual games.

**The site is `index.html`.** It uses the [College Basketball History](https://college-basketball-history.vercel.app/#team/st-bonaventure) team-page layout (MIT), limited to St. Bonaventure, with a **Media Coverage** column (link icon to the sbu_media URL) in place of Administrative. All data is embedded, so the single file works on any host or opened straight from disk.

## How it works

| Layer | Source | Notes |
|---|---|---|
| Game facts (dates, opponents, scores, sites) | [College Basketball History](https://github.com/pollackelliott/college-basketball-history) feed `st-bonaventure.json` | Upstream always wins. Send score or date corrections there as GitHub issues. Don't edit them here. |
| Media links | `data/sbu_game_log.xlsx`, **`sbu_media` tab** | One row per link. You can add more than one row for the same game. |
| Join key | `canonical_game_id` (CBBG-xxxxxxx) | Must match a game in the upstream feed. |

`scripts/build.py` reads the workbook and the upstream feed. It writes:

- `index.html`: the site (`site/template.html` patched by `PATCHES` in the build script). If upstream redesigns its page and you re-copy it, the build stops with a clear message when a patch no longer matches.
- `data/media.csv`: a flat copy of the `sbu_media` tab, so changes show up in diffs
- `reports/exceptions.md`: media rows that were skipped (orphan IDs, bad URLs, duplicates)
- `data/manifest.json`, `programs.json`, `teams/st-bonaventure.json`, etc.: upstream data files the page loads, refreshed each build (cached copies are used if the download fails)

## Adding media

1. Add a row to the `sbu_media` tab: `sbu_season_label`, `sbu_historic_research_game_id`, `canonical_game_id`, `sbu_media` (URL or `media/` path).
2. Commit the updated `data/sbu_game_log.xlsx`, either from the GitHub web UI ("Add file → Upload files") or with git.
3. The **Build site** action rebuilds `index.html` and commits it. Check `reports/exceptions.md` for any skipped rows.

Every row in `sbu_media` is published. Keep links you haven't checked yet in another tab until they are verified.

## Adding an image or PDF you host

Put the file in `media/<season>/` named `<research-game-id>_<source>_<date>.ext`, e.g. `media/1932-33/BBH-MBB-1932-33-005_olean-times-herald_1933-01-15.jpg`. Then add a `sbu_media` row whose `sbu_media` value is that path. See `media/README.md` for the full naming rules. Hosted files get an image or PDF icon on the site; outside links keep the link icon.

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
