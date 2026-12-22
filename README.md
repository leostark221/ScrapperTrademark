# ScrapperTrademark

Searches the USPTO trademark database ([tmsearch.uspto.gov](https://tmsearch.uspto.gov/search/search-results)) for a list of keywords and saves each trademark's **owner name, contact email and phone number** to Excel. You get one `.xlsx` file per keyword.

## What you need

- **Windows 10 or 11** (Mac and Linux also work, see [Mac and Linux](#mac-and-linux))
- **Node.js 18 or newer.** Download the LTS installer from [nodejs.org](https://nodejs.org) and accept the defaults.
- **Microsoft Edge** (comes with Windows) or Google Chrome, as a backup only. The script normally runs without opening any browser. It only opens one if USPTO's bot check asks for a real browser.
- **A free USPTO API key** (strongly recommended). With it, contact lookups are about 6 times faster and include phone numbers. Without it, the script still works, but slowly and without phone numbers. See [Getting a USPTO API key](#getting-a-uspto-api-key).

You don't need Python.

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
4. Save your USPTO API key in a file named `api-key.txt` in this folder, with just the key on one line. This file is ignored by git, so it never gets uploaded.

## Getting a USPTO API key

1. Sign in, or create a free account, at [MyUSPTO](https://my.uspto.gov).
2. Open the API Key Manager at **https://account.uspto.gov/profile/api-manager**.
3. In **Select an API**, pick **TSDR (Trademark Search and Data Retrieval) API** from the list. If it already looks selected, pick it again anyway, or you'll get "No API has been selected". Then click **Request API key**.
4. The key appears under **My API keys**. Copy it into `api-key.txt`.

Keep the key private. Don't commit it or paste it anywhere public. If it leaks, delete it in the API Key Manager and request a new one.

## Running it

1. Put your search terms in **column A** of an Excel file, one per row. A header in the first row such as `keyword` is fine; the script skips it. `keywords.xlsx` in this repo is an example you can edit.
2. Run:
   ```
   node tm_search_scrape.js keywords.xlsx
   ```
3. The script runs in the terminal; normally no window opens. If USPTO asks for a real browser, an Edge window opens instead. Leave it open and don't click in it. Progress looks like this:
   ```
   Contacts: official USPTO API (key found) - fast, includes phone numbers.
   Searching USPTO directly (no browser needed).
   [1/5] moonlight coffee ... 300 trademarks, looking up contacts (about 2 min)... 103/291... 216/291... 300 rows -> moonlight coffee.xlsx
   ```
4. The results are in the `results` folder:
   - `<keyword>.xlsx`: one row per trademark:

     | Name | Email | Phone | Contact name | Law firm | Trademark | Serial number |
     |---|---|---|---|---|---|---|
     | Doe, Jane | jane.doe@example.com | 555-0100 | Doe, Jane | | EXAMPLE COFFEE | 12345678 |
     | Example Brands Inc | docket@examplelaw.example | 555-0199 | John Smith | Example Law LLP | EXAMPLE TEA | 87654321 |

     (Made-up example values.)

     - **Name**: the current trademark owner, a person or a company.
     - **Email**: the email USPTO corresponds with, sometimes several. If an attorney filed the trademark, these are the attorney's or law firm's emails, not the owner's.
     - **Phone**: the correspondent's phone number. This needs the API key.
     - **Contact name** and **Law firm**: who the email and phone belong to. Law firm needs the API key.
   - `_summary.xlsx`: one row per keyword, with how many results it found and any error.

## Options

Add these after the file name, for example `node tm_search_scrape.js keywords.xlsx --max 500 --delay 8`.

| Option | What it does | Default |
|---|---|---|
| `--max 500` | Most trademarks to save per keyword (up to 10000) | 200 |
| `--delay 8` | Seconds to wait between searches. Raise it if you get blocked | 5 |
| `--api-key KEY` | Your USPTO API key, if it isn't in `api-key.txt` or the `USPTO_API_KEY` environment variable | from `api-key.txt` |
| `--batches-per-minute 4` | API batches of 25 per minute. The default follows USPTO's published limit. Higher is faster, but USPTO may reject the extra requests (the script then waits and retries) | 4 |
| `--no-api` | Ignore the API key and use the slow website lookups | off |
| `--lookup-delay 3` | Without an API key only: seconds between website lookups. Raise it if you get blocked | 2 |
| `--all-fields` | Save every search field (status, dates, goods and services, classes and more) instead of contacts. This is much faster because it skips the contact lookups | off |
| `--out myfolder` | Folder to save the files in | `results` |
| `--skip-existing` | Skip keywords that already have a file in the output folder. Use it to finish a run that was interrupted | off |
| `--browser` | Always search through a browser window instead of direct requests | off |
| `--headless` | When a browser is used, hide its window. This gets blocked by the site more often, so it's not recommended | off |

A `.csv` file with keywords in the first column also works as input. Old `.xls` files don't; save them as `.xlsx` first.

## Good to know

- **Some emails and phones are blank.** Older trademarks, mostly from before about 2005, often have none on file. In a test, about 70% of rows had an email and phone.
- **Speed.** With the API key, contacts take about 155 trademarks a minute, so 1,000 trademarks take about 7 minutes. Without the key, it's about 24 a minute. A trademark that shows up under several keywords is only looked up once per run.
- **If the run gets blocked for good,** the contacts found so far for that keyword are saved as `<keyword> (partial).xlsx` and the run stops. Wait, then run again with `--skip-existing`.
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
| `the USPTO API key was rejected` | Check `api-key.txt` contains only the key. Request a new key if it was deleted or expired |
| `No browser found` | Install Microsoft Edge or Google Chrome, or run `npx playwright install chromium` |

## Mac and Linux

Install Google Chrome; the steps are otherwise the same. If you don't have Chrome, run `npx playwright install chromium` once after `npm install`.

## How it works

USPTO has no official keyword-search API, so the keyword search uses the same search service the USPTO website uses. The script sends it the same request the website sends, for each of your keywords, 100 results at a time. If the site ever refuses plain requests, the script opens the search page in Edge, types a placeholder search to learn the request, and sends the searches from inside that browser instead. For each trademark found, it fetches the case details and takes out the owner, correspondent, email and phone. With an API key, the details come from USPTO's official [TSDR API](https://developer.uspto.gov/node/165462), 25 trademarks per request plus single lookups in parallel, within USPTO's published limits. Without a key, they come from the search site, one at a time. It writes the results to Excel with [ExcelJS](https://github.com/exceljs/exceljs). Because the requests come from a real browser session, they pass the site's security check the same way a normal visitor does.
