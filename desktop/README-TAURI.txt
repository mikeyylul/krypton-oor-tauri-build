Krypton Solutions OOR 85.1.0 for Windows 11 x64
Rebuilt from Version 69 with the requested Version 70–83 changes.

Open Overview and click Weekly Report below the overview summary cards.
The Excel workbook contains Commercial, Aerospace, Customer Supplied, and Need Shortage Report sheets. It includes unreceived KSPs overdue or due through Sunday of the current Chicago calendar week and undated KSPs. Each sheet groups KSPs into one multiline row per job. Issued-part due dates use MM/DD/YYYY, and KS Purchasing Team Comments is included as a blank column. Undated entries sort last. Missing lists use the existing business-day calendar and a two-business-day purchasing target, including overdue targets.

Customer supplied dates are retained and copied as dates or Not Set.
Dock calculations use the latest dated outstanding material or PCB date, with existing assembly and special-process turnaround and overrides.
SMT status checks Kitting; later SMT stages also check SMT.
Organization membership survives whitespace normalization and restart.
Text editing commits after a 500 ms pause, with pending changes flushed on blur and native close. Workflow controls remain immediate.
Action Items have separate PN Name and PN columns, and Follow Ups include both.
The quote section and its saved records are removed; job Quote# fields remain.
No AI or email rewrite feature is included.

Version 75 adds reorderable special-process workflow stages and matching status values. CCA/LRU timelines and Krypton Dock Dates remain Not Set - Awaiting PCBAs until Mechanical Assembly begins. Job Excel Format now has a search bar, job-list dates show Krypton Dock, completed projects are hidden from No Follow Ups, excluded jobs are omitted from Shortage List Report, and shortage components can be deleted in one confirmed action.

Version 76 renames Shortage List Report to Weekly Report and adds an On Schedule Builds sheet. Export Excel now groups active jobs by Organization Folder or Customer Sub-Category, keeps completed jobs on a separate sheet, and includes an editable delivery-validation column with an Early / On Time / Past Due chart. Complete Backup uses the verified Windows-safe download path and is covered by export-and-restore testing.

Version 77 fixes Excel exports in the installed Windows app. Export Complete Backup and the other Excel exports now use a native Windows Save As dialog and write the workbook through the desktop application instead of relying on a WebView download link.

Version 78 keeps completed jobs in their own Completed section and excludes them from Job Excel Format. The Job Excel Format date column is now Krypton Dock Date and uses the calculated or overridden Krypton Dock Date for each active job.

Version 79 makes Complete Backup save directly into the current Windows user's Downloads folder, avoids the hidden PowerShell Save As dialog, uses a unique filename when a backup already exists, opens File Explorer with the saved backup selected, and reports the exact saved path or the actual Windows error.

Version 80 opens an editable Outlook project-confirmation draft after a project family is created. The To field remains blank, Commercial and Aerospace recipients and delivery addresses are selected automatically, LRU/CCA/PCBA rows use the requested colors and order, zero turn times are hidden, and special processes remain listed even without a turn time. Auto-Fill Project recognizes the Krypton booking screen, uses Job Match ID with Child Job handling, imports Customer Due Date without its time, and leaves every extracted field on the form for review before the job is created.

Version 81 adds targeted field-by-field OCR for Krypton booking screenshots, prioritizes the actual Project Part Number and Rev No fields, reports how many fields were populated, and keeps the form editable for review. Classic Outlook drafts now use late-bound Windows automation to avoid Outlook interop type-library errors, and an Open email draft button allows any saved job or project family to retry the draft without creating another job.

Version 82 formats standard project-confirmation subjects as PN Rev, such as JAUD2042 Rev A, without a slash and without duplicating the Rev prefix.

Version 83 splits oversized backup records across numbered Excel rows so long notes and other large records do not exceed Excel's per-cell text limit. Import reassembles and validates every part, while Version 1 backups remain supported. Complete-backup round-trip coverage now verifies jobs, assembly configurations, organization folders, Weekly Actions, and Meeting Notes. Creating a job no longer opens Outlook automatically; use the existing Open email draft button when needed.

Use the installer under Installer, or run Portable/KryptonOOR.exe.
The application identifier and existing job storage keys are retained.
Export a complete backup before moving between computers.
Offline OCR and the offline WebView2 installer remain included.

Version 84: Kitting completion advances to SMT; customer OOR worksheets and inline Job Excel Format selection; shortage-only Part Kit projects; FAI/Other process turnaround; faster calendar/date edits; and customer shortage clipboard message with Pending rows highlighted yellow.

Version 84.1: Job Excel Format starts in normal layout; click once to show selection controls, then click again to copy selected active jobs and restore the layout, or exit without copying if no jobs are selected.

Version 85: Branded customer OOR Excel tables with logo, Comments and manufacturer PN/PCB longest lead material. CCA/LRU-specific statuses and chronological one-shipment workflow with split shipment turn times and dock dates.

Version 85.1: Copy Customer Table now selects the approved single-paragraph message based on PCB and shortage receipt status, omitting the table when no items remain.
