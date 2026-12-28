# Monday Red Onion pilot

The Windows pilot runs Mondays at noon Eastern with hourly same-day retries for a held report. It uses the signed-in operator’s existing Red Onion runtime and Gmail/AOL bridge. The operator’s regular weekly launcher and the restricted management master retain their established workflows. The automation uses the same business configuration as the operator, including private local display exclusions.

The pilot looks for original Marketing Vitals daily workbooks and validates their internal `Date(s)` against the requested Tuesday–Sunday business period. Partial deliveries and exports with no usable data do not count toward coverage. Explicitly authorized restaurant closures can be recorded for that one week under the local pilot state at `weeks\YYYY-MM-DD\confirmed-closures.json`. Each entry identifies a `location`, `business_date`, and `confirmed_by`, with the reporting Sunday in the top-level `week_end`. The reporting workflow verifies the resulting set before a scheduled run can publish.

After a verified publication, the pilot records the accepted sources and marks those unread Gmail/AOL messages read. The owner-only AOL digest attaches the two published Check & Wine Excel workbooks. It verifies the attached bytes using the publication receipt. The management master and private evidence are kept in the reporting workspace. An incomplete report can send a separate, attachment-free notice at the last Monday retry.

The pilot renders two 1920×1080 Server Performance images from the verified store snapshots and records them in a private `ez-ad-tv-pending.json` receipt with the publication ID. Only the location, display name, check average, and wine percentage appear. The images target the existing Richmond and Virginia Beach kitchen screens. A separate device-only Codex automation is scheduled for Mondays at 3:30 p.m. Eastern to verify the weekly receipt and assign the images in the signed-in EZ-AD TV dashboard. An offline player may display an earlier slide until it reconnects and syncs. Rendering problems are recorded separately from workbook delivery.

## Setup verification

From the installed release’s `_program` directory, use the existing Dropbox operations root, the canonical `red_onion_config.json`, and a separate machine-local pilot state root such as `%LOCALAPPDATA%\RedOnionMetrics\pilot`.

```powershell
.\Run-MondayPilot.ps1 -OperationsRoot $OperationsRoot -ConfigPath $ConfigPath `
    -StateRoot $StateRoot -WeekEnding $WeekEnding -VerifyDelivery
```

The dry run leaves email flags, incoming files, published workbooks, and accepted reporting state untouched. It saves `weeks\YYYY-MM-DD\dry-run.json`. The launcher only registers the task after that receipt shows a ready or already-processed reporting set and verified AOL access.

```powershell
.\Run-MondayPilot.ps1 -OperationsRoot $OperationsRoot -ConfigPath $ConfigPath `
    -StateRoot $StateRoot -RegisterFromReceipt $DryRunReceipt
```

The operator must remain signed in during the Monday start window. The local `weeks\YYYY-MM-DD\last-run.json` records publication and delivery, and `last-scheduled-console.log` retains the most recent scheduled console result. A pending email is checked against Gmail Sent before any duplicate delivery is considered.
