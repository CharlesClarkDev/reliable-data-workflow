"""Command-line entry point."""

import argparse
import sys
from pathlib import Path

from .config import ConfigurationError, load_config
from .workflow import WorkflowError, run_workflow


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="reliable-data-workflow",
        description="Normalize and reconcile recurring order exports.",
    )
    commands = parser.add_subparsers(dest="command", required=True)
    validate = commands.add_parser(
        "validate-config", help="Validate workflow YAML without reading data inputs."
    )
    validate.add_argument("--config", required=True, type=Path)
    run = commands.add_parser("run", help="Run the complete configured workflow.")
    run.add_argument("--config", required=True, type=Path)
    run.add_argument("--input", required=True, type=Path)
    run.add_argument("--output", required=True, type=Path)
    run.add_argument("--run-id", help="Stable, filesystem-safe ID; optional for routine runs.")
    run.add_argument("--as-of", help="ISO-8601 timestamp for deterministic run metadata.")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        if args.command == "validate-config":
            load_config(args.config)
            print(f"Configuration valid: {args.config}")
            return 0
        summary = run_workflow(args.config, args.input, args.output, args.run_id, args.as_of)
    except (ConfigurationError, WorkflowError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    exception_total = sum(summary["exception_counts"].values())
    print(
        f"Run {summary['run_id']} complete: "
        f"{summary['accepted_order_count']} accepted orders, {exception_total} exceptions."
    )
    print(f"Workbook: {args.output / 'workflow_report.xlsx'}")
    print(f"Summary:  {args.output / 'run_summary.json'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
