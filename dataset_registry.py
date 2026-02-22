"""
DatasetRegistry
===============
A class to manage deep-learning dataset addresses and their metadata labels
in a JSON file, with full CRUD operations and Excel export.

Supported label fields
----------------------
  Core / user-defined:
    database_name   – logical name of the dataset (e.g. "ImageNet-1K")
    terminal_type   – acquisition terminal ("camera", "LiDAR", "radar", …)
    feature_tag     – comma-separated feature keywords ("cls", "det", "seg", …)
    gps             – dict  {"lat": float, "lon": float, "alt": float}
    srs_period      – sampling / recording period  (ISO-8601 string or free text)
    aging_factor    – data age / staleness weight  (float, 0-1 recommended)
    presinr         – pre-processing SNR value in dB (float)
    data_shape      – dict  {"H": int, "W": int, "C": int, "N": int}
    split           – dataset split  "train" | "val" | "test" | "all"
    license         – SPDX identifier or free text  (e.g. "CC-BY-4.0")
    num_classes     – number of target categories (int)
    annotation_fmt  – annotation format  "COCO" | "YOLO" | "VOC" | …
    created_at      – ISO-8601 timestamp (set automatically on add)
    updated_at      – ISO-8601 timestamp (updated automatically on modify)
    tags            – list[str]  arbitrary extra tags
    notes           – free-text notes

Usage example
-------------
    from dataset_registry import DatasetRegistry

    reg = DatasetRegistry("my_datasets.json")
    reg.add(
        address="/data/imagenet/train",
        database_name="ImageNet-1K",
        terminal_type="camera",
        feature_tag="cls",
        gps={"lat": 37.77, "lon": -122.42, "alt": 10.0},
        srs_period="2011-2012",
        aging_factor=0.85,
        presinr=32.4,
        data_shape={"H": 224, "W": 224, "C": 3, "N": 1281167},
        split="train",
        license="custom",
        num_classes=1000,
        annotation_fmt="ImageFolder",
        tags=["benchmark", "large-scale"],
        notes="Original ILSVRC challenge training set.",
    )
    reg.to_excel("my_datasets.xlsx")
"""

from __future__ import annotations

import json
import os
import uuid
from datetime import datetime, timezone
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ── helpers ──────────────────────────────────────────────────────────────────

_LABEL_FIELDS: list[str] = [
    "database_name",
    "terminal_type",
    "feature_tag",
    "gps",
    "srs_period",
    "aging_factor",
    "presinr",
    "data_shape",
    "split",
    "license",
    "num_classes",
    "annotation_fmt",
    "created_at",
    "updated_at",
    "tags",
    "notes",
]

_EXCEL_COLUMNS: list[str] = ["id", "address"] + _LABEL_FIELDS


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _flat(value: Any) -> str:
    """Flatten nested dicts / lists to a readable string for Excel."""
    if isinstance(value, dict):
        return ", ".join(f"{k}={v}" for k, v in value.items())
    if isinstance(value, list):
        return ", ".join(str(v) for v in value)
    return "" if value is None else str(value)


# ── main class ────────────────────────────────────────────────────────────────

class DatasetRegistry:
    """
    Persistent registry of dataset addresses and metadata labels.

    Parameters
    ----------
    filepath : str
        Path to the JSON file used for storage (created if absent).
    """

    def __init__(self, filepath: str = "datasets.json") -> None:
        self.filepath = filepath
        self._data: dict[str, dict] = {}  # id → record
        self._load()

    # ── persistence ──────────────────────────────────────────────────────────

    def _load(self) -> None:
        if os.path.exists(self.filepath):
            with open(self.filepath, "r", encoding="utf-8") as f:
                self._data = json.load(f)
        else:
            self._data = {}
            self._save()

    def _save(self) -> None:
        with open(self.filepath, "w", encoding="utf-8") as f:
            json.dump(self._data, f, indent=2, ensure_ascii=False)

    # ── CRUD ─────────────────────────────────────────────────────────────────

    def add(self, address: str, **labels) -> str:
        """
        Add a new record.

        Parameters
        ----------
        address : str
            File-system path or URL of the dataset.
        **labels
            Any subset of the supported label fields (see module docstring).

        Returns
        -------
        str
            The auto-generated record ID.

        Raises
        ------
        ValueError
            If *address* is empty or already registered.
        """
        if not address:
            raise ValueError("address must not be empty.")
        if self._find_by_address(address) is not None:
            raise ValueError(f"Address already registered: {address!r}")

        record_id = str(uuid.uuid4())
        record: dict[str, Any] = {"id": record_id, "address": address}

        for field in _LABEL_FIELDS:
            record[field] = labels.get(field)

        record["created_at"] = _now()
        record["updated_at"] = _now()

        self._data[record_id] = record
        self._save()
        print(f"[add] ✓  id={record_id}  address={address!r}")
        return record_id

    def modify(self, record_id: str, **updates) -> None:
        """
        Update one or more label fields of an existing record.

        Parameters
        ----------
        record_id : str
            The ID returned by :meth:`add`.
        **updates
            Label fields and their new values.

        Raises
        ------
        KeyError
            If *record_id* does not exist.
        ValueError
            If an update key is not a recognised label field.
        """
        record = self._get_or_raise(record_id)
        invalid = set(updates) - {"address"} - set(_LABEL_FIELDS)
        if invalid:
            raise ValueError(f"Unknown label fields: {invalid}")

        for key, value in updates.items():
            record[key] = value
        record["updated_at"] = _now()

        self._save()
        print(f"[modify] ✓  id={record_id}  updated={list(updates.keys())}")

    def delete(self, record_id: str) -> None:
        """
        Remove a record from the registry.

        Raises
        ------
        KeyError
            If *record_id* does not exist.
        """
        self._get_or_raise(record_id)
        del self._data[record_id]
        self._save()
        print(f"[delete] ✓  id={record_id}")

    def query(
        self,
        *,
        address: str | None = None,
        database_name: str | None = None,
        terminal_type: str | None = None,
        feature_tag: str | None = None,
        split: str | None = None,
        annotation_fmt: str | None = None,
        tags: list[str] | None = None,
        min_aging_factor: float | None = None,
        max_aging_factor: float | None = None,
        min_presinr: float | None = None,
        max_presinr: float | None = None,
        min_num_classes: int | None = None,
    ) -> list[dict]:
        """
        Filter records by any combination of label criteria.

        All filters are ANDed together.  String comparisons are
        case-insensitive substring matches unless the field is an
        exact enumeration (split, annotation_fmt).

        Returns
        -------
        list[dict]
            Matching records (copies, safe to mutate).
        """
        results = []
        for record in self._data.values():
            if address and address.lower() not in record.get("address", "").lower():
                continue
            if database_name and database_name.lower() not in (record.get("database_name") or "").lower():
                continue
            if terminal_type and terminal_type.lower() not in (record.get("terminal_type") or "").lower():
                continue
            if feature_tag and feature_tag.lower() not in (record.get("feature_tag") or "").lower():
                continue
            if split and record.get("split") != split:
                continue
            if annotation_fmt and record.get("annotation_fmt") != annotation_fmt:
                continue
            if tags:
                rec_tags = record.get("tags") or []
                if not all(t in rec_tags for t in tags):
                    continue
            af = record.get("aging_factor")
            if min_aging_factor is not None and (af is None or af < min_aging_factor):
                continue
            if max_aging_factor is not None and (af is None or af > max_aging_factor):
                continue
            snr = record.get("presinr")
            if min_presinr is not None and (snr is None or snr < min_presinr):
                continue
            if max_presinr is not None and (snr is None or snr > max_presinr):
                continue
            nc = record.get("num_classes")
            if min_num_classes is not None and (nc is None or nc < min_num_classes):
                continue
            results.append(dict(record))
        return results

    def get(self, record_id: str) -> dict:
        """Return a single record by ID (copy)."""
        return dict(self._get_or_raise(record_id))

    # ── listing ──────────────────────────────────────────────────────────────

    def list_addresses(
        self,
        filter_labels: dict[str, Any] | None = None,
    ) -> list[tuple[str, str]]:
        """
        Return ``(address, database_name)`` pairs, optionally filtered.

        Parameters
        ----------
        filter_labels : dict, optional
            ``{field: value}`` pairs.  Values are compared with
            case-insensitive substring matching for strings, or
            exact equality for other types.

        Returns
        -------
        list[tuple[str, str]]
            Sorted by address.
        """
        filter_labels = filter_labels or {}
        out = []
        for record in self._data.values():
            if self._matches(record, filter_labels):
                out.append((record["address"], record.get("database_name") or ""))
        return sorted(out, key=lambda t: t[0])

    def list_by_label(self, label_field: str) -> dict[str, list[str]]:
        """
        Group dataset addresses by unique values of *label_field*.

        Returns
        -------
        dict[str, list[str]]
            ``{label_value: [address, …]}``
        """
        if label_field not in _LABEL_FIELDS:
            raise ValueError(f"Unknown label field: {label_field!r}.  Choose from {_LABEL_FIELDS}")
        groups: dict[str, list[str]] = {}
        for record in self._data.values():
            val = _flat(record.get(label_field))
            groups.setdefault(val or "(none)", []).append(record["address"])
        return dict(sorted(groups.items()))

    def summary(self) -> None:
        """Print a human-readable summary of all records."""
        print(f"\n{'='*70}")
        print(f"  DatasetRegistry  •  {len(self._data)} record(s)  •  {self.filepath}")
        print(f"{'='*70}")
        for record in sorted(self._data.values(), key=lambda r: r["address"]):
            print(f"\n  ID            : {record['id']}")
            print(f"  Address       : {record['address']}")
            for field in _LABEL_FIELDS:
                val = record.get(field)
                if val is not None:
                    print(f"  {field:<14}: {_flat(val)}")
        print()

    # ── Excel export ─────────────────────────────────────────────────────────

    def to_excel(self, output_path: str = "datasets.xlsx") -> str:
        """
        Export the registry to a formatted Excel workbook.

        The workbook contains two sheets:
        - **Datasets**  – one row per record, all label columns.
        - **Label Groups** – one sheet per label field showing address
          groupings (written to separate sheets named after each field).

        Returns
        -------
        str
            Absolute path of the saved workbook.
        """
        wb = openpyxl.Workbook()

        # ── Sheet 1: all records ──────────────────────────────────────────
        ws = wb.active
        ws.title = "Datasets"

        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        alt_fill    = PatternFill("solid", fgColor="D6E4F0")
        body_font   = Font(name="Arial", size=10)
        center      = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left        = Alignment(horizontal="left",   vertical="center", wrap_text=True)

        # Write headers
        for col_idx, col_name in enumerate(_EXCEL_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name.replace("_", " ").title())
            cell.fill   = header_fill
            cell.font   = header_font
            cell.alignment = center

        # Write data rows
        records = sorted(self._data.values(), key=lambda r: r.get("address", ""))
        for row_idx, record in enumerate(records, start=2):
            fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
            for col_idx, col_name in enumerate(_EXCEL_COLUMNS, start=1):
                raw = record.get(col_name)
                val = _flat(raw)
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.fill      = fill
                cell.font      = body_font
                cell.alignment = center if col_name in ("id", "split", "num_classes") else left

        # Auto-fit column widths (heuristic)
        col_widths = {"id": 38, "address": 45, "notes": 35, "gps": 28, "data_shape": 28,
                      "tags": 25, "created_at": 22, "updated_at": 22}
        for col_idx, col_name in enumerate(_EXCEL_COLUMNS, start=1):
            width = col_widths.get(col_name, 18)
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

        # ── Sheet 2: Label Groups ─────────────────────────────────────────
        group_fields = [
            "database_name", "terminal_type", "feature_tag",
            "split", "annotation_fmt", "license",
        ]
        for field in group_fields:
            groups = self.list_by_label(field)
            ws2 = wb.create_sheet(title=field[:28])  # sheet names ≤31 chars
            ws2.column_dimensions["A"].width = 25
            ws2.column_dimensions["B"].width = 50

            ws2.cell(1, 1, field.replace("_", " ").title()).font = Font(bold=True, name="Arial", size=11, color="1F4E79")
            ws2.cell(1, 2, "Addresses").font                      = Font(bold=True, name="Arial", size=11, color="1F4E79")

            row = 2
            for label_val, addresses in groups.items():
                ws2.cell(row, 1, label_val).font      = Font(name="Arial", size=10)
                ws2.cell(row, 2, "\n".join(addresses)).font = Font(name="Arial", size=10)
                ws2.cell(row, 2).alignment              = Alignment(wrap_text=True, vertical="top")
                row += 1

        # ── save ──────────────────────────────────────────────────────────
        wb.save(output_path)
        abs_path = os.path.abspath(output_path)
        print(f"[to_excel] ✓  saved → {abs_path}")
        return abs_path

    # ── internals ────────────────────────────────────────────────────────────

    def _get_or_raise(self, record_id: str) -> dict:
        if record_id not in self._data:
            raise KeyError(f"No record with id={record_id!r}")
        return self._data[record_id]

    def _find_by_address(self, address: str) -> str | None:
        for rid, record in self._data.items():
            if record.get("address") == address:
                return rid
        return None

    @staticmethod
    def _matches(record: dict, filter_labels: dict) -> bool:
        for field, want in filter_labels.items():
            val = record.get(field)
            if isinstance(want, str):
                if want.lower() not in (val or "").lower():
                    return False
            else:
                if val != want:
                    return False
        return True

    # ── dunder ───────────────────────────────────────────────────────────────

    def __len__(self) -> int:
        return len(self._data)

    def __repr__(self) -> str:
        return f"DatasetRegistry(filepath={self.filepath!r}, records={len(self)})"
