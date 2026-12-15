## Release checklist — Shipping Mark & Packing List Automation Pro

Do not merge until every applicable check is completed.

### Scope
- [ ] This change is limited to the intended workflow.
- [ ] Shipping Mark legacy generation code is unchanged unless the PR explicitly changes Shipping Mark.
- [ ] Packing List generation code is unchanged unless the PR explicitly changes Packing List.
- [ ] Shared dependencies/UI changes were reviewed for both workflows.

### Automated checks
- [ ] GitHub Actions syntax and regression guard passed.
- [ ] Python compile check passed.
- [ ] No secrets, credentials, or customer data were committed.

### Real-file regression checks
- [ ] Shipping Mark: known-good AU sample generated; Excel and PDF opened successfully.
- [ ] Shipping Mark: carton numbering, dimensions, required fields, print layout and hanger logo checked.
- [ ] Packing List: known-good AU sample generated; totals, carton count, size order and template layout checked.
- [ ] Packing List: Auckland sample generated; port totals, keycode/size/unit blister rule and loose cartons checked.
- [ ] QC report shows PASS for all applicable order and port totals.
- [ ] Output files were visually compared with the source templates.

### Release and rollback
- [ ] Backup branch/release commit is recorded.
- [ ] Streamlit deployment was checked after merge.
- [ ] Rollback commit is known.

**Important:** A passing syntax test is not proof that the Excel/PDF output is correct. Attach sanitized test evidence or describe the exact test files and results.
