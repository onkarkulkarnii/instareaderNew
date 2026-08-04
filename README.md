# InstaReader

A small .NET 9 console app that logs into Instagram with Selenium (using a
persistent Chrome profile), reads one or more pages listed in an Excel file, and
saves each page's per-post likes/comments engagement to a dated Excel workbook.

## Configuration — `accounts.xlsx`

On first run the app creates `accounts.xlsx` next to the executable and exits.
Fill it in, then run again. It has two sheets:

- **Login** — one shared `IG_Username` / `IG_Password` used for every page.
- **Pages** — one row per Instagram page: `SearchTerm` (search by name) **or**
  `PageURL` (direct profile link), plus an optional `OutputFile`.

Credentials live only in this file — they are **not** stored in the source code.
`accounts.xlsx` and the `ChromeProfile/` session folder are git-ignored.

## Output

For each page the app writes:

- `<page>.txt` — page title, capture time, notification badge counts, body text.
- `<page>_posts_<date>.xlsx` — a **Summary** sheet (totals/averages) and a
  **Posts** sheet with every post's date, likes, comments, URL and caption.

## Requirements

- Google Chrome installed.
- Internet access (Selenium Manager fetches the matching ChromeDriver on first
  run; Instagram itself on every run).
- .NET 9 runtime — unless you use a self-contained build (see below).

## Build & run

```bash
dotnet run
```

## Make a portable, self-contained share folder

Bundles the .NET runtime so the target machine only needs Chrome + internet:

```bash
dotnet publish -c Release -r win-x64 --self-contained true -o ..\instareader-share
```
