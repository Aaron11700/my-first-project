# 🏠 Host Manager

A free tool for managing short-stay units listed on **Airbnb, Booking.com, Agoda and Trip.com**.
Everything runs inside your own Google account, using Google Sheets plus Google Apps Script.
There is no server to rent and no monthly fee.

**What you get**
- **Google Sheet** with these tabs: Today · Bookings · Calendar · Expenses · Units · Monthly Report.
- **Web dashboard** on a private link for you and your owner/manager. It shows today's check-ins and check-outs,
  cleaning status, a 14-day calendar for all units, and the monthly owner report.
- **Amounts in MYR**, with the currency you actually received shown next to them (USD, EUR, CNY and so on).
  Exchange rates come from Google Finance, and each booking keeps the rate from the day it was recorded.
- **Monthly report** emailed to the owner as a PDF on the 1st of each month.

**How bookings get in**
1. **Calendar links (iCal)** from each platform give dates, check-ins, check-outs and blocks.
2. **Booking emails in Gmail** give guest name, booking number, amount and currency, plus cancellations.
3. **You** add expenses, cleaning status and notes, and fix anything marked *details pending*.

**When it updates**
It updates when a new booking, change or cancellation email arrives. A quick check runs every 10 minutes and does
nothing if there are no new emails. There is also one full refresh at 6am daily, and you can run
**🏠 Host Manager → Sync now** at any time.

---

## Setup (about 30 minutes, one time)

### 1. Create the Sheet and paste the code
1. On a computer, open <https://sheets.new> and sign in with the **Gmail account that receives your booking emails**.
   Name the sheet **Host Manager**.
2. Menu **Extensions → Apps Script**.
3. In `Code.gs`, delete everything and paste in the contents of [`Code.gs`](Code.gs).
4. Click **＋ → HTML**, name it `Dashboard` (exactly), delete what's there, and paste in [`Dashboard.html`](Dashboard.html).
5. Click ⚙️ **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, go back to the editor,
   open `appsscript.json`, and replace its contents with [`appsscript.json`](appsscript.json).
6. Click 💾 **Save**.

### 2. Run first-time setup
1. Go back to the Sheet and reload the page. A new menu **🏠 Host Manager** appears.
2. Click **🏠 Host Manager → First-time setup**.
3. Google asks for permission. Click **Continue**, choose your account, then **Advanced → Go to Host Manager (unsafe)** → **Allow**.
   It says "unsafe" only because this is your own script and Google hasn't reviewed it. Nobody else gets access.

### 3. Fill in the **Units** tab (one row per unit)
| Column | What to put |
|---|---|
| Unit | Short name you use, e.g. `A-12-3` |
| Default cleaning fee (MYR) | Your cleaning cost per stay |
| Email match words | Optional fallback: words found in booking emails from *any* platform for this unit. One per line. |
| Airbnb / Booking.com / Agoda / Trip.com iCal URL | The calendar **export** link for that unit (see below). Several links? Put one per line in the same cell (Alt+Enter). Leave blank if the unit isn't on that platform. |
| Airbnb / Booking.com / Agoda / Trip.com listing name (columns K–N) | The **listing / property name exactly as that platform writes it in booking emails**. This is how emails are matched to units. Several names? One per line. Symbols like • or \| don't matter. |

**Where to find the calendar (iCal) export links**
- **Airbnb**: Calendar → pick the listing → *Availability* → *Connect calendars* (or *Sync calendars*) → copy the Airbnb calendar link.
- **Booking.com** (Extranet): *Rates & Availability* → *Sync calendars* → *Add calendar connection* → copy the **export** link.
- **Agoda** (YCS / Agoda Homes): *Calendar* → *Calendar sync / iCal* → copy the export link.
- **Trip.com** (eBooking): look for *Calendar sync / iCal*. If your property type doesn't have it, leave the column blank.
  Trip.com bookings will still come in from the emails.

> 💡 **Avoid double bookings.** On each platform, also **import** the other platforms' links for the same unit.
> For example, paste the Booking.com and Agoda links into Airbnb's "Import calendar". The platforms then block each other's dates.

### 4. Settings tab
- **Owner email**: where the monthly report is sent. **Manager email** gets a copy (optional).
- Default commission % per platform is used when an email doesn't show the commission.
  Airbnb is 0 because Airbnb emails already show your payout after fees.

### 5. Publish the dashboard
1. In Apps Script: **Deploy → New deployment** → ⚙️ type **Web app**.
2. *Execute as*: **Me**. *Who has access*: **Anyone**. Click **Deploy** and copy the **Web app URL**.
3. Paste that URL into **Settings → Dashboard URL**.
4. In the Sheet: **🏠 Host Manager → Show dashboard link**. This is the full private link with the secret key. Send it to your owner/manager.
   To revoke old links later, change **Dashboard key** in Settings.

> After any later code update: **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. The link stays the same.

### 6. Turn on automatic updates
1. **🏠 Host Manager → Sync now** once, and check the Bookings and Today tabs.
2. **🏠 Host Manager → Turn ON automatic sync**.

---

## Daily use
- Open the **dashboard** (phone or computer) or the **Today** tab.
- Mark **Cleaning status → Done** in the Bookings tab after each turnover.
- Add costs in **Expenses**: date, unit (leave blank for shared costs), category and amount.
- Check the ⚠️ **Needs attention** list. These are stays with *details pending* (calendar only, no email yet),
  unknown unit, missing amount, or **Cancelled?** (the stay vanished from the calendar). Fix or confirm them in Bookings.
  You can type any value yourself, and the script won't overwrite it.
- **Monthly report**: **🏠 Host Manager → Build monthly report…**, or **Email monthly report to owner…**.
  It is sent automatically on the 1st for the previous month.

## Good to know
- **Email formats.** Each platform words its emails differently and changes them from time to time. Check the **Email Log** tab:
  any line saying *needs review* means something wasn't read. Send a sample of that email (remove personal details)
  so the reader can be adjusted.
- **Emails in a different inbox?** Set up Gmail forwarding from that inbox to the account that owns this Sheet.
- **Stays that cross month-end** are split by nights in the report.
- **Free Google limits** are far above what 11 or more units need.

## For developers
The pure logic (iCal parsing, merging, email parsing, report maths) is tested offline:
```
node host-manager/test/run-tests.js
```
