# Sample Dummy Data

This folder is strictly for **fake, synthetic test files** (no real client data).

You can regenerate fresh dummy PDF, Excel, Word, CSV, and GSTR-2B JSON files at any time by running the included test suites:

- `python test_suite.py` — Phase 1 document collection & sorting
- `python test_phase2.py` — Phase 2 GST extraction, validation & GSTR-2B reconciliation
- `python test_phase3_4.py` — Phase 3 TallyPrime XML (mock server) & Phase 4 Bank Statement Automation

All three test suites create and clean up isolated temporary directories automatically.
