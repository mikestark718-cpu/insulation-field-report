# Insulation Field Report (V1 — T&M)

Offline-first PWA for industrial & mechanical insulation crews: fast daily T&M work reports, multi-thickness pipe insulation logging, shop-configurable materials, running weekly/monthly billing tallies, and 1-tap offline 3-tab Excel (`.xlsx`) export.

**Live App:** https://mikestark718-cpu.github.io/insulation-field-report/

## Features
- **100% Offline-First PWA:** Installs to iPhone or Android home screens and works inside chemical plants/refineries with zero cell signal.
- **Multi-Thickness Pipe Insulation Picker:** Switch cleanly between `1"`, `1-1/2"`, `2"`, `2-1/2"`, and `3"` without losing entries across thicknesses. Anything `>3"` or double-layer goes in Section `5b` (*Misc / Special sizes*).
- **Shop-Configurable Materials (`Setup`):** Toggle any combination of `PI`, `MW`, `FG`, `CG`, `EF`, plus custom material codes — your daily grid, email summary, Tally view, and Excel export all adapt automatically.
- **Jacketing & PVC Fittings:** `.030 PVC`, `Aluminum`, and optional `Stainless Steel (SS)` jacketing (LF + bands by vendor OD), plus PVC fittings (`#9`–`#25` End Caps, 90s, 45s) and sundries.
- **Running T&M Tally & Offline 3-Tab `.xlsx` Export:** Filter by This Week / This Month / All Time / Custom dates and by Tag / WO, then export a ready-to-bill 3-tab Excel workbook (`Billing Summary`, `Crew Hours`, `Daily Log`) completely offline.
- **Optional Live Google Sheet Sync + JSON Backup/Restore** built into `Setup`.

## Demo regression checks

Run `node --test tests/demo.test.mjs` with Node 20 or newer. No installation or real job data is needed. The tests execute the app's inline calculation/filter functions and export handlers with disposable DOM/storage fixtures. They check the three-shift totals, date boundaries (including year changes, leap years and DST), stale stored hours, and the offline XLSX ZIP contents.

The clean three-shift demo remains **68 crew hours (64 ST / 4 OT), 96 LF structured insulation (PI 75 / MW 21), 96 LF jacketing and 114 bands**. The **9 LF double-layer MW** remains separate miscellaneous text in Billing Summary and now also exports in the appended `Misc / Special Sizes` column of the Daily Log XLSX tab (column O) and CSV export (column N), preserving commas, quotes, Unicode and line breaks (LF, CRLF and standalone CR normalized and wrapped in XLSX, plus automatic wrapping for long single-line text exceeding the 48-char column cap) without changing structured numeric totals. Choose **All Time** after loading samples into a fresh private browser session using a local app copy. The sample dates are today and the previous two days.

Week filters include Monday through Sunday. Month filters include the current calendar month. Export/report totals derive from crew entries, so stale `totalHrs` fields in restored records do not override them. Reading a saved report does not rewrite its stored data.

Before merging, manually open the local app and its exported workbook in a browser and Excel. The automated checks do not verify full browser interactions, service-worker installation or native Excel behavior. No deployment is needed to run them.

