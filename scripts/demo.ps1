$ErrorActionPreference = "Stop"
python -m reliable_data_workflow run `
  --config examples/demo/config.yml `
  --input examples/demo/input `
  --output artifacts/demo `
  --run-id demo-2026-12 `
  --as-of 2026-12-01T12:00:00Z
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
