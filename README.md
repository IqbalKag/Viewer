# Workshop Inventory Viewer (phone app)

A small app for **looking up** what is in the workshop inventory on your phone: search by name,
filter by box, category and filament, see what's in a box, and see what's low on stock.
It only reads the master workbook (`Iqbal Master Inventry.xlsx`). It never changes anything.
It works without internet once the data has been loaded.

This is a separate app from the collector ("Workshop Inventory"). It has a teal icon
(the collector's is blue) and is called **Inv Viewer** on the home screen.

## 1. Upload

1. Create a **new public** repository on GitHub, e.g. `inventory-viewer`. Don't use the collector's repository.
2. Upload these files from the `Viewer` folder (the files themselves, not the folder):
   `index.html`, `core.js`, `xlsx.mini.min.js`, `sw.js`, `manifest.json` and the three `.png` icons.
   This README is optional.
3. In the repository, go to **Settings → Pages**. Choose **Deploy from a branch → main → /(root)** and save.
4. Wait about a minute. The page shows your link, e.g. `https://yourname.github.io/inventory-viewer/`.

## 2. Install

- **Android:** open the link in Chrome, tap **⋮**, then **Install app** / **Add to Home screen**.
- **iPhone:** open the link in Safari, tap **Share**, then **Add to Home Screen**.

Always open the app from the home-screen icon. The first time, it opens on the **Data** tab.

## 3. Loading the data

The app keeps its own copy of the inventory on the phone. Load it once, and again whenever you
want newer data. The header always says how many items there are and when the data is from.

**Option A: from a OneDrive share link**
1. In OneDrive, share `Data/Iqbal Master Inventry.xlsx` and copy the link.
2. In the app, open **Data**, paste the link, and tap **Download from link**.
   The link is remembered; later just tap the button again.

> IIT Delhi's OneDrive may refuse to let another website download the file, or may only allow
> links that need sign-in. If the app says the download was refused or gave a web page, use Option B.
> This has not been tried with a real link yet.

**Option B: pick the file**
1. In the app, open **Data** and tap **Pick workbook**.
2. In the file picker, open OneDrive (or Files → OneDrive on iPhone) → `Inventory/Data`
   and choose `Iqbal Master Inventry.xlsx`. A CSV export of the table also works.

**Photos**
1. Tap **Pick photos**, open `Inventory/Temp`, and select the item photos (JPG).
   Select several at once if your picker allows it; otherwise repeat for each.
2. The app matches each photo to its item by the **Photo File** name. The Data tab shows how many
   items have their photo stored. Items without a stored photo show the file name instead.

Refresh the workbook in Excel (**Data → Refresh All**) and save it **before** loading it in the app,
so it includes the latest pushes from the collector.

## 4. Using it

- **Items:** type in the search box to filter by item name; use **Box**, **Category**, **Filament** to narrow down.
  A filter that is on turns teal. Tap an item for all its details and the photo.
- **Boxes:** tap a box to see everything in it.
- **Low:** items whose Quantity is at or below Min Alert. The red number on the tab is how many.
  An item with Min Alert 0 shows here only when its Quantity is 0.
- Cells with an Excel error (like `#N/A`) are marked **error in workbook**. Dates that can't be read
  are shown exactly as written.

## 5. Updating the app

After you upload a changed file to GitHub, the update shows the **second** time the app is opened.
To force it, increase the number at the end of `CACHE_NAME` in `sw.js` (e.g. `inventory-viewer-v2`)
and upload `sw.js` too. Your loaded data and photos are kept.

## 6. Limits

- The data is only as new as the last time you loaded it: check the date in the header.
- Photos take about 30 KB each, so hundreds of items are fine.
- If the phone runs very short of space, the browser may clear the app's data. Just load it again.
