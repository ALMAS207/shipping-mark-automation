# Shipping Mark Automation Pro — Safety & Release Policy

## Non-negotiable rule
Do not edit or replace the production `main` branch directly for feature work or fixes. Preserve the existing Shipping Mark, Packing List, and Barcode Scan workflows unless a change is explicitly approved and regression-tested.

## Recovery point
A pre-hardening snapshot was created from `main` on 2026-12-28:
- Branch: `backup/pre-protection-2026-12-28`

Keep this branch unchanged. Create a new backup tag/branch before every production release.

## Required change process
1. Create a dedicated branch from the current `main`.
2. Make the smallest possible change; avoid unrelated refactors and dependency upgrades.
3. Run the GitHub Actions Safety checks. They install the pinned/ranged requirements, compile every Python module, and run `pip check`.
4. Test the Streamlit app in a staging deployment with representative real-format copies (never overwrite original customer files).
5. Run regression checks for:
   - Existing Shipping Mark generation and template preservation (logo, print setup, dimensions, borders, row/column sizing).
   - Packing List generation, style/colour/size ordering, loose cartons, carton totals and serial ranges.
   - Barcode scan report and multi-style processing.
   - AU destinations and NZ/Auckland handling.
   - QC warnings and failure behavior for missing/ambiguous data.
6. Compare generated Excel/PDF output with approved baseline files. Confirm carton counts and totals before release.
7. Merge to `main` only after review and passing checks. Confirm Streamlit deployment health after merge; keep the previous deployment/revision available for rollback.

## Data and file safety
- Never overwrite an uploaded source workbook.
- Keep customer/order files private; do not commit them to GitHub.
- Do not log workbook contents, personal data, credentials, or secrets.
- Treat an output as unverified until QC totals and sample labels are checked.
- Fail closed on ambiguous style matches, missing critical fields, duplicate cartons, or count mismatches; do not guess values.

## GitHub settings to enable manually
Enable branch protection / a ruleset for `main`:
- Require a pull request before merging.
- Require the `Safety checks / compile-and-dependency-check` status check.
- Require at least one approval if a second reviewer is available.
- Block force pushes and branch deletion.
- Restrict direct pushes to `main` where practical.

The connected GitHub integration could not read the current branch-protection endpoint (HTTP 403), so these settings are documented for an owner to enable in GitHub Settings. Do not claim they are active until verified.

## Scope of this hardening change
This change adds process documentation and a non-destructive CI check only. It does not alter application logic, workbook generation, templates, or production deployment configuration.
