# Sales backup in Google Sheets · setup (about 10 minutes, once)

Do this while signed in to the **owner's Google account**, so the Sheet belongs to the restaurant.

## 1. Make the Sheet
1. Go to sheets.new and name it **Coastal Biryani Sales**.

## 2. Add the script
1. In the Sheet: **Extensions → Apps Script**.
2. Delete everything in `Code.gs`, then paste in all of `Code.gs` from this folder.
3. Click **Save** (the disk icon).

## 3. Try it
1. In the bar at the top, choose the function **setupSheet**, then click **Run**. This makes this month's tab with the three columns.
2. Optional: choose **testSale** and click **Run** to add a sample name.
2. Google asks for permission the first time: **Review permissions** → pick the owner's account → **Advanced** → **Go to (project name)** → **Allow**.
3. Go back to the Sheet. A new tab named after this month appears, with **Test Customer** under *Delivery / Pick-up*. (The link opens only after step 4.)

## 4. Turn it on for the counter
1. In Apps Script: **Deploy → New deployment**.
2. Click the gear ⚙ next to *Select type* → **Web app**.
3. Set **Execute as: Me** and **Who has access: Anyone**.
4. Click **Deploy** and copy the **Web app URL** (it ends with `/exec`).
5. Send that link to Catherine. She puts it in the counter, and from then on every finished sale is saved by itself.

## How it works
- **Walk-in:** orders at the counter, saved when they're paid at the counter.
- **Delivery / Pick-up:** online orders, saved when marked Delivered / Picked up.
- **Reservation:** saved when the bill is closed, or when marked No-show.
- There's one tab per month and a date row for each day.
- **Click a name** and then the link that pops up to open the receipt. You can print it.
- Hover over a name to see its code and total.
- The hidden **_data** tab keeps every receipt's details. Don't edit or delete it.

## If you edit the script later
Use **Deploy → Manage deployments → ✏ Edit → Version: New version → Deploy**. That way the link stays the same.

## Updating the script
Paste the new Code.gs, Save, run **setupSheet**, then **Deploy → Manage deployments → ✏ Edit → Version: New version → Deploy**. The /exec link stays the same.

## Bookings calendar (side panel)
After pasting the newest Code.gs: choose **setupSheet** and click **Run** once (allow the new permission). From then on the calendar panel opens on the right every time the Sheet is opened. You can also open it from the menu **Coastal Biryani → 📅 Open bookings calendar**.
Use ‹ › to change the month and tap a day to see its bookings. The panel works in a computer browser; the Google Sheets phone app doesn't show side panels.
