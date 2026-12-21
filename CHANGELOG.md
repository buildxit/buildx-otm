# Changelog

All notable changes to **BuildX OTM Tender Evaluation PRO (250 Bidders)** are documented in this file.

## [3.5.0] - 2026-12-21
### Added
- **Consistent Print Header Branding:** Standardized `PageSetup` headers and print logo placement (`PrintObject = True`) across `Dashboard`, `Data Sheet`, and `Saved Tenders` showing `BuildX Engineering Ltd.`, `Choto Chowrasta, Patuakhali Sadar`, and `BuildX OTM Tender Evaluation System — v3.5.0`.
- **Strict Fail-Closed Subscription Gate (`IsSubscriptionActive`):** Enforced active, non-expired, device-bound subscription checks on `Workbook_Open`, `Workbook_SheetActivate`, and core macro entry points (`ImportOpeningPDF`, `ExportDashboardPDF`, `ExportDataSheetPDF`, `SaveOrUpdateTender`, `ResetDataSheetInputsCore`, `NewBlankTender`).

## [3.4.0] - 2026-12-21
### Added
- **In-App GitHub Auto-Updater (`modBuildX_Updater`):** Automatic non-blocking update check on startup, manual `Check for Updates` button on `About Us`, and `Update Now` / `Remind Later` modal (`frmUpdateNotice`) with detached `.vbs` replacement that migrates `Saved Tenders` (`Database`), active `Data Sheet` inputs, `LicenseData` activation state, and remembered login credentials.
- **Dual-Format Opening PDF Import (`modBuildX_OTM`):** Supports both standard e-GP Opening Report 2 PDFs and `wkhtmltopdf` `TOR2` reports (repeating `S. No`, `BeginBFRange` array CMaps, wrapped multi-line bidder names, and multi-line `Lot No. and Description`).
- **Remember Me Login Persistence (`frmLogin`):** Optional `"Remember Username & Password"` checkbox persisted safely in `LicenseData`.
- **Formula-Safe `Reset` Button (`Data Sheet`):** Clears only non-formula user input cells with confirmation while leaving all formulas and `Saved Tenders` untouched.
- **GitHub Release Automation:** Added `version.json`, `build_clean_release.py`, and `.github/workflows/release.yml`.

### Fixed
- Aligned `Upper Quoted Cap %` (`10.00%` / `1.10x OCE`), `Less / Above %`, `Dashboard!H20:H34` `SLT Status`, and `Data Sheet!J5:J7` summary guards with PPR 2025 (Schedule-18).
- Hid empty `Position` rank labels (`A20:A34`) on `Dashboard` when `Bidder Name` is blank/`"-"`.
- Enforced `"S@3700"` sheet protection (`UserInterfaceOnly:=True`) across all 6 worksheets and verified once-per-PC license persistence.

## [3.3.0] - 2026-12-07
### Added
- `<300 KB` vector PDF export buttons on `Dashboard` (`Tender Evaluation sheet [ID].pdf`) and `Data Sheet` (`Tender Evaluation data sheet [ID].pdf`).
- `Open e-GP Portal` button on `Dashboard`.
- `S01–S99` sequential license key superseding and one-time username lock.
