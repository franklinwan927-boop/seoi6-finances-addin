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

## Using it every month
1. Open the DingTalk (钉钉) attendance export your finance person sends (e.g. 考勤报表_20261001-20261031.xlsx).
2. Click **考勤 Attendance** on the Home tab (or the brown "S" under Add-ins).
3. Press **一键分析考勤 Analyze attendance**.

It reads the 每日统计 sheet (and 原始记录 if present) and writes four new sheets:
- **打印报告**: a print-ready report for management (A4 landscape): monthly overview, staff to follow up with a suggested action, key anomalies, a table of everyone, and sign-off lines (制表 / 审核 / 批准). Print it with File > Print (Command + P).
- **考勤分析**: one row per person with a label: 问题 Problem / 需关注 Watch / 基本正常 Mostly OK / 正常(有请假) / 全勤 Perfect, plus days, hours, overtime, late, early leave, missed punches, absences, leave.
- **异常明细**: every anomaly, most serious first (absent, missed punches, very late, clock-in carried over from the night before, very long shifts, often late, many days without rest, off-site punches, a phone shared by two people).
- **每日标签**: one row per person per day with a plain label.

Your original sheets are never changed. Thresholds (long shift hours, what counts as "often", etc.) are under **规则设置 Rules** in the panel.

## If something goes wrong
- Panel is blank: check you're online (the panel loads from the web), then close and reopen it.
- Button missing after an update: quit Excel and reopen it.
