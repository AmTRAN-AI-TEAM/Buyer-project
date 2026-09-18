#!/usr/bin/env python3
"""Probe ERP BOM views through Oracle JDBC from Python.

Example usage from the project root:

    cd ~/buyer-reports

    .venv/bin/python -m pip install JayDeBeApi JPype1

    .venv/bin/python tools/erp_jdbc_probe.py \
      --view both \
      --fg CXXUSLO2----.SANAKL4 \
      --limit 200 \
      --host 10.11.5.24 \
      --port 1523 \
      --service TEST2

The program prompts for the ERP password at runtime. Do not save the password in
this file or in shell history. CSV files are written to tools/output/erp_probe/.
Note: CXXUSLO2 contains the letter O, not the digit 0.
"""

from __future__ import annotations

import argparse
import csv
import getpass
import os
import sys
from pathlib import Path
from typing import Any, Iterable, Sequence


VIEWS = {
    "raken": "XXMFG_BOM_EXPAND_ALL_RK1_V",
    "avtc": "XXMFG_BOM_EXPAND_ALL_VN1_V",
}

DEFAULT_OUTPUT_DIR = Path("tools") / "output" / "erp_probe"
DEFAULT_JAR = Path("tools") / "vendor" / "oracle" / "ojdbc6-11.2.0.4.jar"
JDBC_DRIVER = "oracle.jdbc.OracleDriver"


def parse_args(argv: Sequence[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Connect to Oracle ERP through JDBC and export BOM View CSV files.",
    )
    parser.add_argument(
        "--view",
        choices=("raken", "avtc", "both"),
        default="both",
        help="ERP BOM view to inspect. Default: both.",
    )
    parser.add_argument(
        "--fg",
        help="Optional TOP_ASSEMBLY_ITEM exact match, for example CXXUSLO2----.SANAKL4.",
    )
    parser.add_argument(
        "--fg-like",
        help="Optional TOP_ASSEMBLY_ITEM LIKE pattern, for example CXXUSLO2%%.",
    )
    parser.add_argument(
        "--component",
        help="Optional COMPONENT_ITEM exact match for reverse lookup.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=50,
        help="Maximum rows to export per view. Default: 50.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help=f"Directory for CSV output. Default: {DEFAULT_OUTPUT_DIR}.",
    )
    parser.add_argument(
        "--jar",
        type=Path,
        default=DEFAULT_JAR,
        help=f"Oracle JDBC jar path. Default: {DEFAULT_JAR}.",
    )
    parser.add_argument(
        "--user",
        default=os.environ.get("ERP_USER", "AIRO"),
        help="Oracle username. Default: ERP_USER env var, then AIRO.",
    )
    parser.add_argument(
        "--host",
        default=os.environ.get("ERP_HOST", "10.11.5.24"),
        help="Oracle host. Default: ERP_HOST env var, then 10.11.5.24.",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=int(os.environ.get("ERP_PORT", "1523")),
        help="Oracle port. Default: ERP_PORT env var, then 1523.",
    )
    parser.add_argument(
        "--service",
        default=os.environ.get("ERP_SERVICE", "TEST2"),
        help="Oracle service name. Default: ERP_SERVICE env var, then TEST2.",
    )
    parser.add_argument(
        "--no-data",
        action="store_true",
        help="Only export column metadata; skip SELECT sample rows.",
    )
    return parser.parse_args(argv)


def validate_args(args: argparse.Namespace) -> None:
    if args.limit < 1:
        raise SystemExit("--limit must be at least 1")
    filters = sum(bool(value) for value in (args.fg, args.fg_like, args.component))
    if filters > 1:
        raise SystemExit("Use only one of --fg, --fg-like, or --component")
    if not args.jar.is_file():
        raise SystemExit(
            f"Oracle JDBC jar not found: {args.jar}\n"
            "Download or place ojdbc6-11.2.0.4.jar there first."
        )


def selected_views(view_arg: str) -> list[tuple[str, str]]:
    if view_arg == "both":
        return list(VIEWS.items())
    return [(view_arg, VIEWS[view_arg])]


def import_jaydebeapi() -> Any:
    try:
        import jaydebeapi  # type: ignore[import-not-found]
    except ModuleNotFoundError as exc:
        raise SystemExit(
            "Missing dependency: JayDeBeApi.\n"
            "Install it first with: .venv/bin/python -m pip install JayDeBeApi JPype1"
        ) from exc
    return jaydebeapi


def password_from_env_or_prompt() -> str:
    password = os.environ.get("ERP_PASSWORD")
    if password:
        return password
    return getpass.getpass("ERP password: ")


def jdbc_url(args: argparse.Namespace) -> str:
    return f"jdbc:oracle:thin:@//{args.host}:{args.port}/{args.service}"


def connect(args: argparse.Namespace) -> Any:
    jaydebeapi = import_jaydebeapi()
    password = password_from_env_or_prompt()
    url = jdbc_url(args)
    print(f"Connecting as {args.user} to {url}")
    return jaydebeapi.connect(
        JDBC_DRIVER,
        url,
        [args.user, password],
        str(args.jar),
    )


def write_csv(path: Path, headers: Sequence[str], rows: Iterable[Sequence[Any]]) -> int:
    path.parent.mkdir(parents=True, exist_ok=True)
    count = 0
    with path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(headers)
        for row in rows:
            writer.writerow("" if value is None else value for value in row)
            count += 1
    return count


def cursor_headers(cursor: Any) -> list[str]:
    return [description[0] for description in cursor.description]


def fetch_view_columns(cursor: Any, view_name: str) -> list[tuple[Any, ...]]:
    cursor.execute(
        """
        SELECT owner, table_name, column_id, column_name, data_type
        FROM all_tab_columns
        WHERE table_name = ?
        ORDER BY owner, table_name, column_id
        """,
        (view_name,),
    )
    return list(cursor.fetchall())


def export_view_columns(cursor: Any, output_dir: Path, label: str, view_name: str) -> int:
    rows = fetch_view_columns(cursor, view_name)
    path = output_dir / f"{label}_columns.csv"
    return write_csv(
        path,
        ("OWNER", "TABLE_NAME", "COLUMN_ID", "COLUMN_NAME", "DATA_TYPE"),
        rows,
    )


def sample_query(args: argparse.Namespace, view_name: str) -> tuple[str, tuple[Any, ...], str]:
    if args.fg:
        return (
            f"SELECT * FROM {view_name} WHERE TOP_ASSEMBLY_ITEM = ? AND ROWNUM <= ?",
            (args.fg, args.limit),
            "fg_sample",
        )
    if args.fg_like:
        return (
            f"SELECT * FROM {view_name} WHERE TOP_ASSEMBLY_ITEM LIKE ? AND ROWNUM <= ?",
            (args.fg_like, args.limit),
            "fg_like_sample",
        )
    if args.component:
        return (
            f"SELECT * FROM {view_name} WHERE COMPONENT_ITEM = ? AND ROWNUM <= ?",
            (args.component, args.limit),
            "component_sample",
        )
    return (
        f"SELECT * FROM {view_name} WHERE ROWNUM <= ?",
        (args.limit,),
        "sample",
    )


def export_view_sample(
    cursor: Any,
    output_dir: Path,
    label: str,
    view_name: str,
    args: argparse.Namespace,
) -> tuple[int, Path]:
    sql, params, suffix = sample_query(args, view_name)
    cursor.execute(sql, params)
    headers = cursor_headers(cursor)
    rows = cursor.fetchall()
    path = output_dir / f"{label}_{suffix}.csv"
    return write_csv(path, headers, rows), path


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    validate_args(args)

    try:
        with connect(args) as conn:
            print("Connected.")
            with conn.cursor() as cursor:
                for label, view_name in selected_views(args.view):
                    print(f"\n[{label}] {view_name}")
                    column_count = export_view_columns(cursor, args.output_dir, label, view_name)
                    print(
                        f"  columns: {column_count} -> "
                        f"{args.output_dir / f'{label}_columns.csv'}"
                    )
                    if not args.no_data:
                        row_count, path = export_view_sample(
                            cursor,
                            args.output_dir,
                            label,
                            view_name,
                            args,
                        )
                        print(f"  rows:    {row_count} -> {path}")
    except Exception as exc:  # noqa: BLE001 - CLI probe should print actionable hints.
        print(f"\nERP JDBC probe failed: {exc}", file=sys.stderr)
        print(
            "\nHints:\n"
            "- Confirm VPN/company network access and host/port/service.\n"
            "- Confirm JayDeBeApi and JPype1 are installed in this Python env.\n"
            "- Confirm tools/vendor/oracle/ojdbc6-11.2.0.4.jar exists.\n"
            "- Keep ERP_PASSWORD in your shell only; do not save it in this repo.",
            file=sys.stderr,
        )
        return 1

    print(f"\nDone. CSV files written to {args.output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
