# ScrapperTrademark

Searches the USPTO trademark database ([tmsearch.uspto.gov](https://tmsearch.uspto.gov/search/search-results)) for a list of keywords and saves the results to Excel. You get one `.xlsx` file per keyword.

## What you need

- **Windows 10 or 11** (Mac and Linux also work, see [Mac and Linux](#mac-and-linux))
- **Node.js 18 or newer.** Download the LTS installer from [nodejs.org](https://nodejs.org) and accept the defaults.
- **Microsoft Edge**, which comes with Windows, or Google Chrome. You don't need to download a separate browser.

You don't need Python or any accounts.

## Setup (once)

1. Download this repo. Either click **Code → Download ZIP** on GitHub and unzip it, or run:
   ```
   git clone https://github.com/leostark221/ScrapperTrademark.git
   ```
2. Open a terminal in the folder. In File Explorer, open the folder, click the address bar, type `cmd` and press Enter.
3. Install the two packages it uses:
   ```
   npm install
   ```

## Running it

1. Put your search terms in **column A** of an Excel file, one per row. A header in the first row such as `keyword` is fine; the script skips it. `keywords.xlsx` in this repo is an example you can edit.
2. Run:
   ```
   node tm_search_scrape.js keywords.xlsx
   ```
3. An Edge window opens and the script runs the searches. Leave the window open and don't click in it. Progress shows in the terminal:
   ```
   [1/5] zebra yoga ... 6718 rows -> zebra yoga.xlsx
   ```
4. The results are in the `results` folder:
   - `<keyword>.xlsx`: one row per trademark, with serial number, wordmark, owner, filing date, abandonment date, live or dead status, goods and services, classes, attorney and more.
   - `_summary.xlsx`: one row per keyword, with how many results it found and any error.

## Options

Add these after the file name, for example `node tm_search_scrape.js keywords.xlsx --max 500 --delay 8`.

| Option | What it does | Default |
|---|---|---|
| `--max 500` | Most results to save per keyword | 10000, the site's limit |
| `--delay 8` | Seconds to wait between requests. Raise it if you get blocked | 5 |
| `--out myfolder` | Folder to save the files in | `results` |
| `--skip-existing` | Skip keywords that already have a file in the output folder. Use it to finish a run that was interrupted | off |
| `--headless` | Hide the browser window. This gets blocked by the site more often, so it's not recommended | off |

A `.csv` file with keywords in the first column also works as input. Old `.xls` files don't; save them as `.xlsx` first.

## Good to know

- **Multi-word keywords match either word.** `zebra yoga` finds marks containing "zebra" or "yoga", ranked best match first. This is how the USPTO site's own search works.
- **10,000 results per keyword at most.** The site doesn't return more than that.
- **The site limits automated use.** If you send too many searches too fast, USPTO's bot protection blocks your internet connection for a while (HTTP 403). The script slows down, waits and retries on its own. If it still gets blocked:
  - wait 15 to 60 minutes; the block lifts by itself
  - run again with a bigger delay, such as `--delay 10`
  - add `--skip-existing` so finished keywords aren't searched again
- **If the page shows a security check,** complete it in the browser window. The script waits for you.
- Results are **overwritten** when you run the same keyword again into the same folder.

## Troubleshooting

| Message | What to do |
|---|---|
| `'node' is not recognized` | Install Node.js, then open a new terminal |
| `Cannot find module 'exceljs'` or `'playwright'` | Run `npm install` in this folder |
| `USPTO is temporarily blocking this internet connection` | Wait 15 to 60 minutes and try again with a bigger `--delay` |
| `Could not detect the site's search request` | The site may have changed. Open `results/_debug_screenshot.png` to see what the browser showed |
| `No browser found` | Install Microsoft Edge or Google Chrome, or run `npx playwright install chromium` |

## Mac and Linux

Install Google Chrome; the steps are otherwise the same. If you don't have Chrome, run `npx playwright install chromium` once after `npm install`.

## How it works

The script opens the real USPTO search page in Edge and types a placeholder search into it. It records the request the site sends to its own search server. It then sends that same request from inside the browser for each of your keywords, 100 results at a time, and writes the results to Excel with [ExcelJS](https://github.com/exceljs/exceljs). Because the requests come from a real browser session, they pass the site's security check the same way a normal visitor does.
