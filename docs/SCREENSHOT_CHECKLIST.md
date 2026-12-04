# Screenshot capture checklist

Screenshots are intentionally not included in this repository. After technical review, capture the real terminal output and the actual generated workbook with these checks:

1. Run the fixed-ID command from the README in a clean checkout.
2. Capture the terminal summary with no local usernames or absolute paths visible.
3. Open `artifacts/demo/workflow_report.xlsx` and capture the Summary and Exceptions sheets at readable zoom.
4. Confirm all values are from the included synthetic data and that no system file picker, unrelated window, or private workspace path is visible.
5. Save unaltered captures under `docs/images/`; do not fabricate, restyle, or selectively hide exception rows.
