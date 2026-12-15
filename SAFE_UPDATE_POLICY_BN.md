# Safe Update Policy — Packing List & Shipping Mark Automation Pro

This repository contains two production workflows that must remain independent:

1. **Shipping Mark Automation** — existing Excel/PDF generation, carton numbering, dimensions, print layout, hanger logo placement, and QC.
2. **Packing List Automation Pro** — Order PDF + Packing List Format processing, port-wise carton generation, and QC report.

## Protected release workflow

- Do not develop directly on `main`.
- Make every future change on `dev/safe-updates` or a short-lived feature branch.
- Keep `backup/stable-2026-12-15` as the known-good recovery point created from the production main commit on 2026-12-15.
- Do not merge a change into `main` until syntax checks and regression tests pass, and both workflows have been tested with representative real files.
- If a change is only for Packing List generation, do not edit Shipping Mark generation functions in `streamlit_app.py`.
- If a change is only for Shipping Mark generation, do not edit `packing_list_automation.py`.
- Shared UI or dependency changes must be reviewed for effects on both workflows.

## Required pre-release checks

1. Python compile check for `streamlit_app.py` and `packing_list_automation.py`.
2. Run `python -m unittest discover -s tests -v`.
3. Shipping Mark regression: generate at least one previously working AU/NZ sample; verify all format fields, carton serials, dimensions, hanger logo position, Excel output, and PDF output.
4. Packing List regression: generate at least one previously working AU sample and one Auckland sample; verify order totals, each active port total, keycode/size blister lookup, ascending size order, full/loose carton quantities, template layout, and QC report.
5. Compare output files with the supplied templates. A green syntax/test result alone is not proof of correct Excel layout.
6. Merge to `main` only after the checks above pass.

## Recovery

If a release breaks production, restore the `main` branch from the last verified backup/release commit. Do not delete the backup branch. Check Streamlit Cloud deployment after any main-branch update; a GitHub commit alone does not prove the live app is healthy.

## Current baseline

- Production baseline: `d4ad856443378cb4c77e5772fe636a27d3e8f207`
- Recovery branch: `backup/stable-2026-12-15`
- Development branch: `dev/safe-updates`
