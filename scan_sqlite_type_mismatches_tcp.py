from __future__ import annotations

import argparse
import configparser
import datetime as dt
import os
import pathlib
import re
import sys
from dataclasses import dataclass
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DB_ATTRS_FALLBACK = [
    "db_naryad", "db_files", "db_kplan", "db_users", "db_resxml", "db_nomen",
    "db_dse", "db_flet", "db_act", "db_invest",
    # legacy CFG.cfg aliases
    "Naryad", "files", "DB_kplan", "BD_users", "db_resxml", "BD_dse", "nomenklatura_erp",
]

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:\d+(?:[.,]\d+)?|[.,]\d+)$", re.ASCII)
_BOOL_TRUE = {"1", "true", "t", "yes", "y", "да", "истина", "on"}
_BOOL_FALSE = {"0", "false", "f", "no", "n", "нет", "ложь", "off"}


def _normalize_path(value: str) -> str:
    return str(pathlib.Path(value.strip().strip('"').strip("'")))


def _to_srv_db(db_value: str) -> str:
    """Convert path/alias to SRV:<file.db> accepted by Cust_client_socket.db_path()."""
    if not isinstance(db_value, str):
        return ""
    v = db_value.strip()
    if not v:
        return ""
    if v.startswith("SRV:"):
        return v
    base = os.path.basename(_normalize_path(v))
    if base.lower().endswith(".db"):
        return f"SRV:{base}"
    return ""


def _load_project_db_refs() -> list[tuple[str, str, str]]:
    """Returns list of (source, alias, srv_db_ref)."""
    results: list[tuple[str, str, str]] = []
    seen: set[tuple[str, str]] = set()

    def add(source: str, alias: str, raw: Any):
        if not isinstance(raw, str):
            return
        srv = _to_srv_db(raw)
        if not srv:
            return
        key = (alias, srv)
        if key in seen:
            return
        seen.add(key)
        results.append((source, alias, srv))

    # Preferred: Cust_config.Config.project
    for mod_name in ("project_cust_38.Cust_config", "Cust_config"):
        try:
            CFG = __import__(mod_name, fromlist=["*"])
        except Exception:
            continue
        project = None
        try:
            project = getattr(getattr(CFG, "Config", None), "project", None)
        except Exception:
            project = None
        if project is not None:
            for attr in dir(project):
                if attr.startswith("_"):
                    continue
                try:
                    add("Cust_config.Config.project", attr, getattr(project, attr))
                except Exception:
                    pass
        if results:
            return results

    # Fallback: CFG.cfg
    cfg_candidates = [pathlib.Path("CFG.cfg"), pathlib.Path(__file__).resolve().parent / "CFG.cfg"]
    cfg_path = next((p for p in cfg_candidates if p.exists()), None)
    if cfg_path:
        parser = configparser.ConfigParser(strict=False)
        parser.read_string("[root]\n" + cfg_path.read_text(encoding="utf-8", errors="ignore"))
        root = parser["root"]
        for key in DB_ATTRS_FALLBACK:
            if key in root:
                add(f"CFG.cfg:{cfg_path}", key, root.get(key))
    return results


def _get_custom_request():
    """Get CSQ.custom_request_c and unwrap StatisticDecorator if present."""
    try:
        from project_cust_38 import Cust_SQLite as CSQ
        from project_cust_38 import Cust_Functions as F
    except Exception:
        import Cust_SQLite as CSQ  # type: ignore
        import Cust_Functions as F  # type: ignore

    fn = CSQ.custom_request_c
    if isinstance(fn, getattr(F, "StatisticDecorator", object)):
        fn = fn.function  # type: ignore[attr-defined]
    return fn


CUSTOM_REQUEST = _get_custom_request()


def q(bd: str, sql: str, *, rez_dict: bool = False, one: bool = False, one_column: bool = False, hat_c: bool = True):
    return CUSTOM_REQUEST(bd, sql, rez_dict=rez_dict, one=one, one_column=one_column, hat_c=hat_c)


def _declared_kind(declared: str) -> str:
    t = (declared or "").strip().upper()
    if not t:
        return "unknown"
    if "INT" in t:
        return "int"
    if any(x in t for x in ("REAL", "FLOA", "DOUB", "NUM")):
        return "float"
    if "BLOB" in t:
        return "blob"
    if "BOOL" in t:
        return "bool"
    return "text"


def _is_int_like(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, bool):
        return True
    if isinstance(v, int):
        return True
    if isinstance(v, float):
        return v.is_integer()
    s = str(v).strip()
    if s == "":
        return True
    return bool(_INT_RE.match(s))


def _is_float_like(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, bool):
        return True
    if isinstance(v, (int, float)):
        return True
    s = str(v).strip().replace(",", ".")
    if s == "":
        return True
    if _INT_RE.match(s):
        return True
    return bool(_FLOAT_RE.match(s))


def _is_bool_like(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, bool):
        return True
    if isinstance(v, int):
        return v in (0, 1)
    s = str(v).strip().lower()
    if s == "":
        return True
    return s in _BOOL_TRUE or s in _BOOL_FALSE


def _is_blob_like(v: Any) -> bool:
    if v is None:
        return True
    return isinstance(v, (bytes, bytearray, memoryview))


def _value_preview(v: Any, max_len: int = 120) -> str:
    if v is None:
        return "NULL"
    if isinstance(v, (bytes, bytearray, memoryview)):
        b = bytes(v)
        return f"<bytes:{len(b)}>"
    s = str(v).replace("\n", "\\n")
    return s[:max_len] + ("…" if len(s) > max_len else "")


@dataclass
class MismatchRow:
    db_alias: str
    db_srv: str
    table: str
    column: str
    declared_type: str
    declared_kind: str
    sample_size: int
    checked: int
    mismatches: int
    mismatch_rate: float
    severity: str
    suggested_pg_type: str
    examples: str


@dataclass
class ErrorRow:
    db_alias: str
    db_srv: str
    step: str
    message: str


class Scanner:
    def __init__(self, sample: int = 800, max_tables: int | None = None, include_text_blobs: bool = False) -> None:
        self.sample = int(sample)
        self.max_tables = max_tables
        self.include_text_blobs = bool(include_text_blobs)
        self.mismatches: list[MismatchRow] = []
        self.errors: list[ErrorRow] = []

    def scan_db(self, db_alias: str, db_srv: str) -> None:
        try:
            rows = q(
                db_srv,
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name",
                rez_dict=True,
            )
            if not isinstance(rows, list):
                raise RuntimeError(f"Unexpected response type: {type(rows)}")
            tables = [r.get("name") for r in rows if isinstance(r, dict) and r.get("name")]
        except Exception as e:
            self.errors.append(ErrorRow(db_alias, db_srv, "list_tables", str(e)))
            return

        if self.max_tables is not None:
            tables = tables[: int(self.max_tables)]

        for table in tables:
            self.scan_table(db_alias, db_srv, str(table))

    def scan_table(self, db_alias: str, db_srv: str, table: str) -> None:
        try:
            cols = q(db_srv, f'PRAGMA table_info("{table}")', rez_dict=True)
            if not isinstance(cols, list):
                raise RuntimeError(f"Unexpected PRAGMA response type: {type(cols)}")
        except Exception as e:
            self.errors.append(ErrorRow(db_alias, db_srv, f"pragma_table_info:{table}", str(e)))
            return

        for c in cols:
            if not isinstance(c, dict):
                continue
            col_name = str(c.get("name") or "")
            declared = str(c.get("type") or "")
            if not col_name:
                continue
            kind = _declared_kind(declared)

            # Most important: numeric/bool/blob. Optional: TEXT that actually contains blobs.
            if kind == "text" and not self.include_text_blobs:
                continue

            self.scan_column(db_alias, db_srv, table, col_name, declared, kind)

    def scan_column(self, db_alias: str, db_srv: str, table: str, column: str, declared: str, kind: str) -> None:
        where = f'"{column}" IS NOT NULL'
        if kind in ("int", "float", "bool", "text"):
            where = f'{where} AND TRIM(CAST("{column}" AS TEXT)) <> ""'

        sql = f'SELECT "{column}" AS v FROM "{table}" WHERE {where} LIMIT {self.sample}'
        try:
            rows = q(db_srv, sql, rez_dict=True, hat_c=True)
            if rows in (None, False):
                return
            if not isinstance(rows, list):
                raise RuntimeError(f"Unexpected sample response type: {type(rows)}")
        except Exception as e:
            self.errors.append(ErrorRow(db_alias, db_srv, f"sample:{table}.{column}", str(e)))
            return

        values = []
        for r in rows:
            if isinstance(r, dict) and "v" in r:
                values.append(r["v"])
            elif isinstance(r, (list, tuple)) and r:
                values.append(r[0])

        checked = len(values)
        if checked == 0:
            return

        if kind == "int":
            bad = [v for v in values if not _is_int_like(v)]
            suggested = "INTEGER"
            severity = "BLOCKER"
        elif kind == "float":
            bad = [v for v in values if not _is_float_like(v)]
            suggested = "DOUBLE PRECISION"
            severity = "BLOCKER"
        elif kind == "bool":
            bad = [v for v in values if not _is_bool_like(v)]
            suggested = "BOOLEAN"
            severity = "BLOCKER"
        elif kind == "blob":
            bad = [v for v in values if not _is_blob_like(v)]
            suggested = "BYTEA"
            severity = "REVIEW"
        else:  # text
            bad = [v for v in values if _is_blob_like(v)]
            suggested = "TEXT"
            severity = "REVIEW"

        mismatches = len(bad)
        if mismatches == 0:
            return

        self.mismatches.append(
            MismatchRow(
                db_alias=db_alias,
                db_srv=db_srv,
                table=table,
                column=column,
                declared_type=declared,
                declared_kind=kind,
                sample_size=self.sample,
                checked=checked,
                mismatches=mismatches,
                mismatch_rate=mismatches / checked,
                severity=severity,
                suggested_pg_type=suggested,
                examples="; ".join(_value_preview(v) for v in bad[:6]),
            )
        )


def _style_header(ws, row: int, cols: int):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(color="FFFFFF", bold=True)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    border = Border(
        left=Side(style="thin", color="D0D0D0"),
        right=Side(style="thin", color="D0D0D0"),
        top=Side(style="thin", color="D0D0D0"),
        bottom=Side(style="thin", color="D0D0D0"),
    )
    ws.row_dimensions[row].height = 22
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = border


def _auto_width(ws, max_col: int, min_w: int = 10, max_w: int = 70):
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        max_len = 0
        for cell in ws[letter]:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = max(min_w, min(max_w, max_len + 2))


def write_xlsx(out_path: str, dbs: list[tuple[str, str, str]], scanner: Scanner):
    wb = Workbook()
    wb.remove(wb.active)

    # Summary
    ws = wb.create_sheet("Summary")
    ws.append(["DB alias", "DB srv ref", "Mismatched columns", "Errors"])
    _style_header(ws, 1, 4)
    mismatch_by_db = {}
    for m in scanner.mismatches:
        mismatch_by_db[(m.db_alias, m.db_srv)] = mismatch_by_db.get((m.db_alias, m.db_srv), 0) + 1
    err_by_db = {}
    for e in scanner.errors:
        err_by_db[(e.db_alias, e.db_srv)] = err_by_db.get((e.db_alias, e.db_srv), 0) + 1

    for _src, alias, srv in dbs:
        ws.append([alias, srv, mismatch_by_db.get((alias, srv), 0), err_by_db.get((alias, srv), 0)])

    ws.freeze_panes = "A2"
    _auto_width(ws, 4)

    # Mismatches
    ws = wb.create_sheet("Mismatches")
    headers = [
        "db_alias", "db_srv", "table", "column",
        "declared_type", "declared_kind",
        "sample_size", "checked", "mismatches", "mismatch_rate",
        "severity", "suggested_pg_type",
        "examples",
    ]
    ws.append(headers)
    _style_header(ws, 1, len(headers))

    for m in sorted(scanner.mismatches, key=lambda x: (x.db_alias, x.table, x.column)):
        ws.append([
            m.db_alias, m.db_srv, m.table, m.column,
            m.declared_type, m.declared_kind,
            m.sample_size, m.checked, m.mismatches, round(m.mismatch_rate, 4),
            m.severity, m.suggested_pg_type,
            m.examples,
        ])

    ws.freeze_panes = "A2"
    _auto_width(ws, len(headers), max_w=100)
    ws.column_dimensions[get_column_letter(headers.index("examples") + 1)].width = 100

    # Table styling
    last_row = ws.max_row
    last_col = ws.max_column
    table = Table(displayName="MismatchesTable", ref=f"A1:{get_column_letter(last_col)}{last_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    ws.add_table(table)

    # Errors
    ws = wb.create_sheet("Errors")
    ws.append(["db_alias", "db_srv", "step", "message"])
    _style_header(ws, 1, 4)
    for e in scanner.errors:
        ws.append([e.db_alias, e.db_srv, e.step, e.message])
    ws.freeze_panes = "A2"
    _auto_width(ws, 4, max_w=120)
    ws.column_dimensions["D"].width = 120

    # Meta
    ws = wb.create_sheet("Meta")
    ws.append(["Generated at", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append(["Sample size per column", scanner.sample])
    ws.append(["Max tables per DB", "" if scanner.max_tables is None else scanner.max_tables])
    ws.append(["include_text_blobs", int(scanner.include_text_blobs)])
    ws.append(["DBs discovered", len(dbs)])
    ws.append(["Total mismatches", len(scanner.mismatches)])
    ws.append(["Total errors", len(scanner.errors)])
    _auto_width(ws, 2)

    wb.save(out_path)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        description="Scan SQLite DBs via TCP (Cust_SQLite.custom_request_c) for declared-vs-actual type mismatches."
    )
    p.add_argument("--out", default="sqlite_type_mismatch_report.xlsx", help="Output xlsx path.")
    p.add_argument("--sample", type=int, default=800, help="Sample size per column (LIMIT N).")

    p.add_argument("--max-tables", type=int, default=0, help="If >0, limit number of tables per DB.")
    p.add_argument("--include-text-blobs", action="store_true", help="Also flag TEXT columns containing bytes-like values.")
    p.add_argument("--only", default="", help="Comma-separated db aliases to scan (e.g. db_naryad,db_kplan).")

    args = p.parse_args(argv)

    dbs = _load_project_db_refs()
    if args.only.strip():
        allow = {x.strip() for x in args.only.split(",") if x.strip()}
        dbs = [x for x in dbs if x[1] in allow or x[2] in allow]

    if not dbs:
        print("[scan] No DBs discovered. Ensure project_cust_38 is importable or CFG.cfg is рядом со скриптом.")
        return 2

    scanner = Scanner(
        sample=args.sample,
        max_tables=None if args.max_tables <= 0 else args.max_tables,
        include_text_blobs=bool(args.include_text_blobs),
    )

    for _src, alias, srv in dbs:
        print(f"[scan] {alias} -> {srv}")
        scanner.scan_db(alias, srv)

    write_xlsx(args.out, dbs, scanner)
    print(f"[ok] saved: {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
