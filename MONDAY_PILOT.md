# Monday Red Onion pilot

The Windows pilot runs Mondays at noon Eastern with hourly same-day retries for a held report. It uses the signed-in operator’s existing Red Onion runtime and Gmail/AOL bridge. The operator’s regular weekly launcher and the restricted management master retain their established workflows. The automation uses the same business configuration as the operator, including private local display exclusions.

The pilot looks for original Marketing Vitals daily workbooks and validates their internal `Date(s)` against the requested Tuesday–Sunday business period. Partial deliveries and exports with no usable data do not count toward coverage. Explicitly authorized restaurant closures can be recorded for that one week under the local pilot state at `weeks\YYYY-MM-DD\confirmed-closures.json`. Each entry identifies a `location`, `business_date`, and `confirmed_by`, with the reporting Sunday in the top-level `week_end`. The reporting workflow verifies the resulting set before a scheduled run can publish.

After a verified publication, the pilot records the accepted sources and marks those unread Gmail/AOL messages read. The owner-only AOL digest attaches the two published Check & Wine Excel workbooks. It verifies the attached bytes using the publication receipt. The management master and private evidence are kept in the reporting workspace. An incomplete report can send a separate, attachment-free notice at the last Monday retry.

The pilot creates a private `ez-ad-tv-pending.json` receipt for each completed week. It records the publication ID and the two store snapshots suitable for the existing display-update workflow. Screen publishing requires a verified EZ-AD TV account, correct existing playlist targets, and a supported update method. An offline player can remain on a previous slide after the dashboard has updated.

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
