# Seoi6 Finances: install on Excel for Mac

You only do this once. It takes about 3 minutes.

## 1. Get the add-in file
Download **manifest.xml** from
https://franklinwan927-boop.github.io/seoi6-finances-addin/manifest.xml
(it lands in your Downloads folder).

## 2. Put it where Excel looks for add-ins
1. Quit Excel completely (Excel menu > Quit Excel).
2. In Finder, choose **Go > Go to Folder…** (Shift + Command + G).
3. Paste this and press Return:
   `~/Library/Containers/com.microsoft.Excel/Data/Documents/`
4. If there is no folder called **wef** there, create one (File > New Folder, name it `wef`).
5. Drag **manifest.xml** into the **wef** folder.

## 3. Open it in Excel
1. Open Excel and create or open your attendance workbook (for example "Seoi6 Attendance.xlsx").
2. On the **Home** tab, at the right, click **考勤 Attendance**.
   If you don't see it: **Insert > Add-ins > My Add-ins**, then under "Developer Add-ins" pick **Seoi6 Finances**.
3. The Seoi6 Finances panel opens on the right.

## Using it every day
- **员工 Staff tab:** add each staff member once (hourly rate is optional, used to estimate pay).
- **打卡 Clock tab:** pick a name, press **上班 Clock in** when they arrive and **下班 Clock out** when they leave. "On shift now" shows who is in.
- **每周 Weekly tab:** pick a week to see hours and pay per person, or press **Build "Weekly Hours" sheet** for a table of every week.

The add-in writes into three sheets in your workbook: **Staff**, **Attendance** and **Weekly Hours**. You can correct a time directly in the Attendance sheet; hours recalculate by themselves. Your data stays in your own Excel file and is never sent anywhere.

Keep using the same workbook so the history stays in one place. Save it as usual (Command + S).

## If something goes wrong
- Panel is blank: check you're online (the panel loads from the web), then close and reopen it.
- Button missing after an update: quit Excel and reopen it.
