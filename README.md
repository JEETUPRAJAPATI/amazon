# amazon

Upload an Excel/CSV sheet of Amazon product links. Each product opens in an incognito Chrome window, the product images are viewed and the whole page is scrolled up and down for the time you set. With loop on, it starts again from the first product after the last one, until you press Stop. A notification appears when it stops or finishes.

## Requirements

- Node.js 18 or newer
- Google Chrome (or Microsoft Edge) installed. Another path can be set with the `CHROME_PATH` environment variable.

## Run

```bash
npm install
npm start
```

On Windows you can double-click `start.bat` instead. The page opens at http://localhost:4300.

## Sheet format

| Product URL | Time | Unit |
|---|---|---|
| https://www.amazon.in/dp/B0FPRNQ21M | 2 | min |
| https://www.amazon.in/dp/B0FPRNQ21M | 90 | sec |

- **Time** can also be written as `90s`, `2m` or `1:30`.
- Rows without a time use the default time set on the page.
- Use **Template download karo** on the page to get a sample sheet.

## What happens for each product

1. A new incognito window opens the product.
2. The product images are viewed for a few seconds.
3. The whole page is scrolled down to the bottom.
4. The page is scrolled up and down until the product's time is over.
5. The window closes and the next product opens, after the gap you set.

## Page controls

- **Start / Stop / Resume / Run all again**
- **Loop:** keep running from the first product again until Stop.
- Time per product, or **Sab ka time** to set every product at once.
- **⬇ Download Excel:** the list with status and seconds viewed. The file can be uploaded again.

The product list is saved in `data/items.json`, so it survives a server restart. It is committed, so a fresh clone opens with the same list.

## Settings (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `PORT` | `4300` | Server port |
| `CHROME_PATH` | auto | Path to chrome.exe |
| `NO_OPEN` | not set | Set to `1` to stop the page opening in your browser on start |
| `DATA_FILE` | `data/items.json` | Where the list is saved |
