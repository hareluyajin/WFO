# Work-from-office tracker

Counts the days you are in the office and checks them against the monthly
50% rule, using your state's or territory's public holidays. Runs entirely as
your own Windows user: no admin rights needed.

> **Self-use beta.** This is a personal estimate from this laptop's network
> connections. It is not an official attendance count; your company's own
> records always take precedence.

## Setting up

1. Unzip the folder somewhere you'll keep it, for example `Documents\WFO`.
   Don't run it from inside the zip or from Downloads, because the setup remembers where the folder is.
2. Double-click **`install.cmd`**.
   If Windows warns that the file came from another computer, choose **Run**.
3. Type the state or territory you work in: ACT, NSW, NT, QLD, SA, TAS, VIC or WA.

Setup then:
- finds your past office days in the Windows logs (usually the last few months)
- sets up a background check that records new office days automatically
- adds **WFO Calendar** to the Start menu

You can run `install.cmd` again at any time; it keeps your data.

To pass the tracker on to a colleague, run `.\wfo.cmd share`. It creates `WFO-share.zip` with the
program only: none of your office days, leave or settings.

## How it knows you're in the office

It looks at the laptop's own network connections:

| Signal | Counts as office? |
|---|---|
| Docked / LAN cable, and that **wired** adapter is on the `NECAU.NEC.COM.AU` domain network | Yes |
| Wi-Fi connected to the corporate SSID `NECA-WLAN-AAD` | Yes |
| Wi-Fi connected to **any other SSID** (home, café, hotel, phone hotspot, guest Wi-Fi), with or without the VPN | No |
| VPN / virtual adapters (Fortinet, SonicWall, Citrix, …) | Never |

On Wi-Fi only the SSID matters, so being connected to the corporate domain over the
VPN from anywhere else can't make a day count.

**Travel, customer sites and suppliers** can't be detected from the network: those networks look
the same as working from home. Mark those days as **Off-site work**. They count toward the target
exactly like a day in the office, and show in their own colour (teal). Each month shows the split and,
if you give the days a type, how many of each: "8 in the office + 3 off-site work: 2 Customer site, 1 Travel".
Classic Outlook can suggest them for you (see below), and you can paste a whole spreadsheet of them.

### Off-site work types

When you choose **Off-site work**, a row of type buttons appears: **Travel, Customer site, Supplier,
Conference, Training, Other**. They are optional:

* One click puts the type at the start of the note, and the box below is for the details,
  so "Customer site" + "Telstra, Docklands" is saved as "Customer site - Telstra, Docklands".
* Click the lit type again to take it off, or another type to switch.
* With several days selected, one click gives them all that type and keeps each day's own details.
* A day without a type is still sorted when its note says what it was: "Flight to Sydney" counts as
  Travel and "Visiting clients in Geelong" as Customer site. Anything else counts as Other.

Change the list in `config.json` under `offsiteTypes`: rename a type, add one (for example
`"Trade show": ["trade show", "expo"]`) or remove one. The words after each type sort notes and Outlook
events into it, and also make an Out of office event in Outlook count as off-site work instead of leave.

If your office's Wi-Fi has a different name, add it to `officeWifiSsids` in `config.json`.
You can change the target % there too.

## Everyday use

Open **WFO Calendar** from the Start menu (or double-click **`wfo.cmd`**). Your calendar opens in the browser, and you can click days to change them:

1. Click a day to select it. Shift+click a second day to select every weekday in between (good for a block of leave).
2. Choose **Leave** (your own time off), **Office closed** (a day the whole office has off: shutdown, local public holiday), **In office**, **Off-site work** (travel, customer site, supplier: counted like the office), **Not in office**, or **Automatic** (undo your change and go back to what the laptop detected). Leave and Office closed both take the day out of the month's working days.
   A note box then appears (except for Automatic). Type a note if you like, for example "Annual leave"; it goes with the change as you type. For Off-site work you can also pick a type (see above). Press Enter or **Done** to close the picker.
3. The days change colour with a dashed outline: that's an **unsaved** change. Repeat steps 1–2 for as many days as you like. Clicking another day also starts a new selection.
4. Press **Save** (or Ctrl+S) to keep them, or **Discard** to throw them away. The month's numbers update after saving.
   If you try to close the tab with unsaved changes, the browser asks first.

Only weekdays that aren't public holidays can be clicked, since those are the only days that change the count.

The page shows the next three months too, so you can enter planned leave in advance.

**Paste from spreadsheet** (top right of the page) marks many days at once, for example from a travel log
you kept in Excel. Copy the rows and paste them in:

* The first column is the date: 15/12/2026, 15-12-26, 2026-12-15, 15 Dec 2026 and "Tue 15/12/2026" all work, as do Excel's own date numbers. Day comes before month, as in Australia.
* If the second column is also a date, the row is a trip and every weekday up to that date is included.
* Any other columns become the note, for example "Customer site - Telstra".
* Choose what to mark them as (Off-site work, In office, Leave or Office closed), then **Show on calendar**.
  For off-site work you can also choose a **Type** to put on every row that doesn't name one itself,
  for example Customer site when the sheet only has customer names. Left as "From the note", a note that
  mentions travel, a customer, a conference and so on is sorted by itself.
  The days show dashed until you press **Save**. Headings, weekends, public holidays and dates more than a year from today are skipped.

The **Public holidays** menu at the top of the page sets your state or territory. Changing it takes effect straight away.

Behind the page is a small helper that runs as you, only on this laptop (127.0.0.1), so nothing can reach it
from the network. It shows as a minimised "WFO calendar" window and closes by itself about 10 seconds after
you close the last calendar tab. Saving or reloading the page does not close it. If it has closed while the
page is still open (for example after the laptop slept), a red bar at the top says so: open WFO Calendar again.

From a terminal in this folder:

```powershell
.\wfo.cmd                                 # the clickable calendar (same as double-click)
.\wfo.cmd report                          # this month
.\wfo.cmd report -Html                    # read-only calendar file (data\report.html)
.\wfo.cmd report 2026-11                  # another month
.\wfo.cmd mark 2026-12-24 Leave "Annual leave"
.\wfo.cmd mark 2026-12-11 Offsite "Customer site - Telstra"   # counts like an office day
.\wfo.cmd mark 2026-12-11 Office "Came in for a workshop"
.\wfo.cmd mark 2026-12-11 Remote          # detected, but shouldn't count
.\wfo.cmd mark 2026-12-11 Clear           # undo a correction
.\wfo.cmd state NSW                       # use another state's public holidays
.\wfo.cmd outlook                         # leave and off-site work found in classic Outlook (changes nothing)
.\wfo.cmd status                          # what it sees right now
.\wfo.cmd share                           # WFO-share.zip for colleagues
```

Use `.\wfo.cmd`, not `.\wfo.ps1`: Windows blocks `.ps1` scripts by default,
and the `.cmd` launcher runs it with a one-off bypass without changing any setting.

**Leave and office closures** come out of the month's working days. Full-day leave in classic
Outlook is offered automatically (see below); anything else, mark in the calendar as Leave or
Office closed (or with `mark ... Leave` / `mark ... Holiday`).

## Leave and off-site work from Outlook

Each time the calendar opens, it reads your calendar in **classic Outlook** and offers what it finds.
The bar at the top of the page says what it found.

* **Classic Outlook only, and only while it's open.** The new Outlook can't be read by programs on the
  laptop, so with it you mark the days yourself. The tracker never starts Outlook, and it only reads.
* **Leave: full days only.** Events shown as **Out of office** that cover the whole day, such as an
  all-day "Annual leave" or a block of days.
* **Off-site work: half a day or more.** Events shown as **Working elsewhere**, and Out of office events whose
  subject has one of the off-site type words (travel, flight, customer, client, supplier, conference,
  training and so on), when they cover at least 4 hours of the day. A day's events add up, so a 2-hour
  flight plus a 3-hour customer meeting counts. A subject that also says leave ("Annual leave - travelling")
  stays leave. The words are under `offsiteTypes` and the hours under `offsiteMinHours` in `config.json`.
  The Outlook subject becomes the note, so the day is sorted into a type by the same words.
* **Skipped:** events shown as Busy or Free (for example a colleague's leave invite), invitations you
  declined, cancelled meetings, weekends and public holidays.
* **You confirm it.** Found days show dashed, with the Outlook subject as the note. Press
  **Save** to add them. Click a day to change it instead, or press **Ignore these** to leave them as they are.
  A day you turn down isn't offered again.
* **Cancelled events.** If a day saved from Outlook disappears there, it is offered back as Automatic.
* **Turn it off** with the link in that bar, or `.\wfo.cmd outlook off` (`on` to turn it back on).
  `.\wfo.cmd outlook` lists what Outlook has, without changing anything.

## How the month is counted

* Working days = weekdays − public holidays − days marked Leave/Holiday
* Target = 50% of working days, rounded **up** (19 working days → 10 office days)
* Office days = detected office days + days marked In office or Off-site work
* Weekend office days are shown but not counted

## Public holidays

`holidays.json` has every state's and territory's public holidays for 2026 and 2027, from the
Fair Work Ombudsman's official lists. It includes statewide holidays and the capital city's ones
(for example Melbourne Cup, the Brisbane Ekka, the Hobart Regatta and Show). It leaves out:

* part-day holidays (Christmas Eve and New Year's Eve evenings), because they don't remove a working day
* days only for some workers (NSW Bank Holiday, Tasmania's Easter Tuesday)
* regional days (show days, Tasmania's Recreation Day, regional Melbourne Cup substitutes)

If one of those applies to you, mark it in the calendar as **Office closed**.

From 2028 the dates are worked out from each state's rules (Easter, "second Monday in March",
an extra day when a holiday falls on a weekend). Those rules give exactly the official 2026 and 2027
dates. Days announced each year, such as the AFL Grand Final Friday, WA's King's Birthday and show days,
are estimates: the month shows "Estimated public holiday ... check once it is announced".
The 2027 AFL Grand Final Friday (24 Sep) is one of those.

## Automatic logging

The background check is a Windows scheduled task under your own account (no admin). It checks
at logon, on unlock, every 30 minutes between 07:00 and 19:00, and when a network connects.
Each check takes about a second and only writes to `data\`.
`.\wfo.cmd uninstall` removes it and the Start menu entry; your data is kept.

`.\wfo.cmd backfill` re-reads Windows' own event logs to recover past office
days. Windows only keeps a few months of these logs; setup does this once,
and the background check records new days from then on.

## Files

| File | What it is |
|---|---|
| `install.cmd` | First-time setup (double-click) |
| `wfo.cmd` | Opens the calendar; runs the commands above |
| `wfo.ps1` | The program |
| `config.json` | Your state, office networks, target %, Outlook on/off, off-site types, their words and the hours |
| `holidays.json` | Public holidays for every state and territory |
| `data\office-days.csv` | One row per detected office day, with first/last seen time and evidence |
| `data\overrides.csv` | Your manual corrections, including leave you saved |
| `data\outlook-leave.csv` | Which leave days are also in Outlook, and Outlook suggestions you turned down |
| `data\report.html` | Read-only calendar page (from `report -Html`) |
| `data\calendar.log` | What the clickable calendar's helper did (pages opened and closed, saves, why it stopped), for troubleshooting |
| `data\last-check.txt` | Result of the most recent automatic check |

The Start menu entry is `%APPDATA%\Microsoft\Windows\Start Menu\Programs\WFO Calendar.lnk`.
