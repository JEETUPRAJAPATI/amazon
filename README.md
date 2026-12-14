# amazon

Upload an Excel/CSV sheet of Amazon product links. Each product opens in an incognito Chrome window, the product images are viewed and the whole page is scrolled up and down for the time you set. With loop on, it starts again from the first product after the last one, until you press Stop. A notification appears when it stops or finishes.

## Setup aur run karne ke steps

### Step 1: Ye do cheezein install karo (sirf pehli baar)

1. **Node.js:** https://nodejs.org se **LTS** version download karke install karo. Saare options default rehne do.
   Check karne ke liye terminal (Command Prompt / PowerShell) kholo aur likho:
   ```
   node -v
   ```
   `v18` ya usse bada number aana chahiye, jaise `v20.11.0`.
2. **Google Chrome:** pehle se installed na ho to https://www.google.com/chrome se install karo. Microsoft Edge bhi chalega.

### Step 2: Code download karo

Neeche ke do tareekon me se **koi ek** chuno.

**Tareeka A: ZIP download (git ki zaroorat nahi)**

1. https://github.com/JEETUPRAJAPATI/amazon kholo.
2. Hare (green) **Code** button pe click karo, phir **Download ZIP** pe.
3. ZIP file pe right-click karke **Extract All** karo, jaise `D:\amazon` me.
   Extract karne ke baad folder ka naam `amazon-main` ho sakta hai, wo theek hai.

**Tareeka B: git clone**

```
git clone https://github.com/JEETUPRAJAPATI/amazon.git
cd amazon
```

### Step 3: Packages install karo (sirf pehli baar)

Terminal me project folder kholo aur ye chalao:

```
cd D:\amazon
npm install
```

`cd` ke baad wahi path likho jahan aapne folder rakha hai.
Ise 1-2 minute lagenge. Ye Chrome download **nahi** karta, aapka installed Chrome hi use hota hai.

### Step 4: Run karo

**Windows:** project folder me `start.bat` pe **double-click** karo.
Pehli baar `npm install` nahi kiya ho to ye khud kar lega.

**Ya terminal se (Windows / Mac / Linux):**

```
npm start
```

Browser me http://localhost:4300 apne aap khul jayega. Na khule to khud ye address kholo.

> Jab tak tool use kar rahe ho, ye terminal / black window **khuli rakho**. Band karoge to tool ruk jayega.

### Step 5: Use karo

1. **Template download karo** pe click karke sample Excel lo.
2. Usme apne Amazon product links, time aur unit (sec ya min) bharo.
3. Sheet ko page pe drop ya upload karo. Neeche har product ka preview (photo, naam, price) aa jayega.
4. Har product ka time list me hi badal sakte ho, ya **Sab ka time** se sabka ek saath.
5. **Loop** tick rakho, agar chahte ho ki Stop dabane tak baar-baar chalta rahe.
6. **▶ Start** dabao. Har product ek incognito Chrome window me khulega.
7. Rokne ke liye **■ Stop** dabao. Run rukne ya khatam hone par notification aayega.

### Band kaise karein

Terminal / black window me `Ctrl + C` dabao, ya window band kar do.

### Code update karna ho (naya version)

- ZIP wale: Step 2 phir se karo. Apna `data/items.json` (aapki list) chahiye to naye folder me copy kar lo.
- git wale:
  ```
  git pull
  npm install
  ```

### Problem aaye to

| Problem | Hal |
|---|---|
| `node` is not recognized | Node.js install nahi hua. Step 1 karo, phir terminal band karke dobara kholo. |
| `Chrome nahi mila` page pe dikhe | Chrome install karo. Kisi aur jagah installed ho to `CHROME_PATH` set karo (neeche Settings dekho). |
| `EADDRINUSE` / port 4300 busy | Tool pehle se chal raha hai, http://localhost:4300 kholo. Ya purani window band karo. |
| Preview me "captcha" aaye | Amazon ne check lagaya hai. **Retry preview** dabao, ya Start karke Chrome window me captcha khud solve karo. |
| Chrome window band ho gayi aur run ruk gaya | Run chalte waqt Chrome window band mat karo. Dobara **Start** dabao. |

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

Example (PowerShell): `$env:PORT="5000"; npm start`. Command Prompt me: `set PORT=5000 && npm start`.

| Variable | Default | Meaning |
|---|---|---|
| `PORT` | `4300` | Server port |
| `CHROME_PATH` | auto | Path to chrome.exe |
| `NO_OPEN` | not set | Set to `1` to stop the page opening in your browser on start |
| `DATA_FILE` | `data/items.json` | Where the list is saved |
