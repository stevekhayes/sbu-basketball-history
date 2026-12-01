# Hosted media

Images and PDFs that the site links to directly (instead of an outside URL).

## Folder and file naming

```
media/<season>/<research-game-id>_<source>_<date>.<ext>
media/1932-33/BBH-MBB-1932-33-005_olean-times-herald_1933-01-15.jpg
media/1932-33/BBH-MBB-1932-33-009_bona-venture_1933-02.pdf
```

- **season**: `YYYY-YY`, e.g. `1932-33`
- **research-game-id**: the game's `sbu_historic_research_game_id`, e.g. `BBH-MBB-1932-33-005` (hyphens only, no underscores)
- **source**: publication or collection, lowercase with hyphens (`olean-times-herald`, `bona-venture`, `sbu-archives`, `program`)
- **date**: `YYYY-MM-DD`, or `YYYY-MM` / `YYYY` if that's all you know
- Second item from the same source and date: add `-2` to the date (`1933-01-15-2`)
- Lowercase only, no spaces. Paths are case-sensitive.
- File types: `.jpg` (preferred for scans), `.png`, `.gif`, `.webp`, `.pdf`. Keep files under 25 MB, ideally 0.3–1.5 MB.

The site label is built from the name, e.g. "Olean Times Herald, Jan 15, 1933 (image)".

## Linking a file to a game

In the workbook's `sbu_media` tab, make sure the game has its `sbu_historic_research_game_id` and `canonical_game_id`. In the `sbu_media` column, put the path where a URL would go:

`media/1932-33/BBH-MBB-1932-33-005_olean-times-herald_1933-01-15.jpg`

Upload the file and the updated workbook. The build checks that each path exists. Anything it can't find is listed in `reports/exceptions.md` and left off the site.

## Rights

Host only material you have the right to publish: SBU archives, *The Bona Venture*, programs, your own photos or scans of originals you own, or public-domain items. For Newspapers.com clippings, keep using their share links.
