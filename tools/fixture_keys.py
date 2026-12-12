"""Read the prototype's input keys and output quantities from TEST_CASES.md.

The section "Prototype input keys" of docs/methodology/TEST_CASES.md holds
three tables: which workbook column each fixture key fills, which workbook
product code each fixture product stands for, and which workbook output each
expected quantity is read from. This module parses them, so that the document
is the single definition, and turns a fixture into the rows the prototype
workbook reads (the shape of tests/derivations/prototype/demo-portfolio.json).

It holds no formula and no regulatory value. tools/run_fixtures.py (the
workbook runner) and tests/derivations/sft_reference.py (the independent
reference) both read fixtures through it; they share nothing else.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
DOCUMENT = Path("docs/methodology/TEST_CASES.md")
SECTION = "Prototype input keys"

LEVELS = frozenset({"fixture", "netting_set", "transaction", "collateral", "leg"})
WHERE = frozenset({"field", "inputs", "derived"})
ENCODINGS = frozenset({"text", "flag", "date", "number", "count", "product"})
SOURCES = frozenset({"Results", "Positions"})
UNITS = frozenset({"currency", "business_days", "1", "text"})
DOMAINS = frozenset({"non-negative", "any"})
NO_RULE = "-"


class FixtureError(ValueError):
    """A fixture holds something the prototype workbook cannot be given."""


@dataclass(frozen=True)
class InputKey:
    """One row of the input table: where a fixture key goes in the workbook."""

    level: str
    key: str
    where: str
    sheet: str
    column: str
    header: str
    field: str
    encoding: str


@dataclass(frozen=True)
class Quantity:
    """One row of the output table: where an expected quantity is read from."""

    quantity: str
    source: str
    column: str
    field: str
    unit: str
    domain: str
    rule_netted: str | None
    rule_single: str | None


@dataclass(frozen=True)
class KeyTables:
    """The parsed tables."""

    inputs: tuple[InputKey, ...]
    products: Mapping[str, str]
    quantities: tuple[Quantity, ...]

    def keys_for(self, level: str, where: str | None = None) -> list[InputKey]:
        """The rows that apply to a level; the `leg` rows apply to transactions and collateral."""
        levels = {level, "leg"} if level in ("transaction", "collateral") else {level}
        return [k for k in self.inputs
                if k.level in levels and (where is None or k.where == where)]

    def quantity(self, name: str) -> Quantity | None:
        return next((q for q in self.quantities if q.quantity == name), None)

    def sheet_columns(self, sheet: str) -> list[InputKey]:
        """The columns of a sheet in sheet order, one row per field."""
        by_field: dict[str, InputKey] = {}
        for key in self.inputs:
            if key.sheet == sheet and key.field not in by_field:
                by_field[key.field] = key
        return sorted(by_field.values(), key=lambda k: column_index(k.column))


@dataclass
class PrototypeInputs:
    """What the prototype workbook reads, in the shape of the demo portfolio."""

    params: dict[str, Any]
    fx: dict[str, float]
    netting_sets: list[dict[str, Any]]
    legs: list[dict[str, Any]]


def column_index(letters: str) -> int:
    """Zero-based index of a column letter: A is 0, C is 2, AA is 26."""
    index = 0
    for letter in letters:
        index = index * 26 + ord(letter) - ord("A") + 1
    return index - 1


def cells(line: str) -> list[str]:
    return [cell.strip().strip("`").strip() for cell in line.strip().strip("|").split("|")]


def section_lines(text: str) -> list[str]:
    """The lines of the section, from its heading to the next level-2 heading."""
    lines = text.splitlines()
    start = next((i for i, line in enumerate(lines)
                  if line.startswith("## ") and SECTION in line), None)
    if start is None:
        raise FixtureError(f"{DOCUMENT}: no section {SECTION!r}")
    end = next((i for i in range(start + 1, len(lines)) if lines[i].startswith("## ")), len(lines))
    return lines[start:end]


def tables(lines: Sequence[str]) -> list[list[list[str]]]:
    """Every table of the lines as rows of cells, the header row first, rule row dropped."""
    found: list[list[list[str]]] = []
    current: list[list[str]] = []
    for line in lines:
        if line.startswith("|"):
            row = cells(line)
            if not all(re.fullmatch(r":?-{3,}:?", cell) for cell in row):
                current.append(row)
        elif current:
            found.append(current)
            current = []
    if current:
        found.append(current)
    return found


def rule_cell(text: str) -> str | None:
    return None if text == NO_RULE else text


def parse_inputs(rows: Sequence[Sequence[str]]) -> tuple[InputKey, ...]:
    keys = []
    for row in rows[1:]:
        if len(row) != 8:
            raise FixtureError(f"{DOCUMENT}: input row {list(row)} does not have 8 cells")
        key = InputKey(*row)
        if key.level not in LEVELS or key.where not in WHERE or key.encoding not in ENCODINGS:
            raise FixtureError(f"{DOCUMENT}: input row {list(row)} has an unknown level, "
                               "placement or encoding")
        keys.append(key)
    return tuple(keys)


def parse_quantities(rows: Sequence[Sequence[str]]) -> tuple[Quantity, ...]:
    quantities = []
    for row in rows[1:]:
        if len(row) != 8:
            raise FixtureError(f"{DOCUMENT}: output row {list(row)} does not have 8 cells")
        item = Quantity(row[0], row[1], row[2], row[3], row[4], row[5],
                        rule_cell(row[6]), rule_cell(row[7]))
        if item.source not in SOURCES or item.unit not in UNITS or item.domain not in DOMAINS:
            raise FixtureError(f"{DOCUMENT}: output row {list(row)} has an unknown source, "
                               "unit or domain")
        quantities.append(item)
    return tuple(quantities)


def load_mapping(root: Path = ROOT) -> KeyTables:
    """Parse the three tables of TEST_CASES.md."""
    found = tables(section_lines((root / DOCUMENT).read_text(encoding="utf-8")))
    by_header = {table[0][0]: table for table in found if table}
    for header in ("Level", "Product", "Quantity"):
        if header not in by_header:
            raise FixtureError(f"{DOCUMENT}: no table headed {header!r} under {SECTION!r}")
    products = {row[0]: row[1] for row in by_header["Product"][1:]}
    return KeyTables(parse_inputs(by_header["Level"]), products,
                    parse_quantities(by_header["Quantity"]))


def encode(value: object, encoding: str, mapping: KeyTables, where: str) -> Any:
    """A fixture value as the prototype's input cell holds it; `null` is a blank cell."""
    if value is None:
        return ""
    if encoding == "flag":
        if not isinstance(value, bool):
            raise FixtureError(f"{where}: {value!r} is not true or false")
        return "Y" if value else "N"
    if encoding == "product":
        return mapping.products.get(str(value), str(value).upper())
    if encoding in ("number", "count"):
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise FixtureError(f"{where}: {value!r} is not a number")
        return value
    return value


def read_fields(item: Mapping[str, Any], keys: Sequence[InputKey], mapping: KeyTables,
                where: str) -> dict[str, Any]:
    """The legacy fields of one fixture object: every mapped field, blank when absent."""
    inputs = item.get("inputs") or {}
    fields: dict[str, Any] = {}
    for key in keys:
        if key.where == "field":
            raw = item.get(key.key)
        elif key.where == "inputs":
            raw = inputs.get(key.key)
        else:
            continue
        fields[key.field] = encode(raw, key.encoding, mapping, f"{where}.{key.key}")
    return fields


def collect_rate(fx: dict[str, float], code: object, rate: object, calculation: str,
                 where: str) -> None:
    """Record the rate of a currency, in units of it per 1 unit of the calculation currency (as the market
    quotes it: EUR/USD 1.16 is 1.16 with EUR); the same one wherever it is."""
    if not isinstance(code, str):
        return
    if rate is None and code == calculation:
        rate = 1
    if rate is None:
        raise FixtureError(f"{where}: currency {code} needs an fx_rate into {calculation}")
    if isinstance(rate, bool) or not isinstance(rate, (int, float)):
        raise FixtureError(f"{where}: fx_rate {rate!r} is not a number")
    if code == calculation and rate != 1:
        raise FixtureError(f"{where}: the calculation currency {code} has the rate 1, not {rate!r}")
    if code in fx and fx[code] != rate:
        raise FixtureError(f"{where}: currency {code} has the rates {fx[code]!r} and {rate!r}; "
                           "the workbook has one FX table")
    fx[code] = rate


def legs_of(netting_set: Mapping[str, Any], mapping: KeyTables, calculation: str,
            fx: dict[str, float], where: str) -> list[dict[str, Any]]:
    """The legs of a netting set: each transaction's lent leg, then the legs received for it."""
    legs: list[dict[str, Any]] = []
    collateral = netting_set["collateral"]
    for t_index, transaction in enumerate(netting_set["transactions"]):
        at = f"{where}.transactions[{t_index}]"
        base = read_fields(transaction, mapping.keys_for("transaction"), mapping, at)
        lent = {**base, "ns": netting_set["id"], "side": "LENT"}
        legs.append(lent)
        collect_rate(fx, (transaction.get("inputs") or {}).get("currency_code"),
                     (transaction.get("inputs") or {}).get("fx_rate"), calculation, at)
        for c_index, item in enumerate(collateral):
            if item["transaction_id"] != transaction["id"]:
                continue
            ac = f"{where}.collateral[{c_index}]"
            received = read_fields(item, mapping.keys_for("collateral"), mapping, ac)
            received.update({"ns": netting_set["id"], "side": "RECEIVED", "type": lent["type"],
                             "start": lent["start"], "maturity": lent["maturity"]})
            legs.append(received)
            collect_rate(fx, (item.get("inputs") or {}).get("currency_code"),
                         (item.get("inputs") or {}).get("fx_rate"), calculation, ac)
    known = {str(t["id"]) for t in netting_set["transactions"]}
    for c_index, item in enumerate(collateral):
        if item["transaction_id"] not in known:
            raise FixtureError(f"{where}.collateral[{c_index}]: the prototype workbook holds only "
                               "legs of a transaction; transaction_id must name one of this "
                               "netting set")
    return legs


def prototype_inputs(fixture: Mapping[str, Any], mapping: KeyTables) -> PrototypeInputs:
    """Turn a fixture into the inputs of the prototype workbook, in the order of the fixture."""
    calculation = str(fixture["calculation_currency_code"])
    params: dict[str, Any] = {}
    for key in mapping.keys_for("fixture"):
        params[key.field] = encode(fixture.get(key.key), key.encoding, mapping, key.key)
    fx: dict[str, float] = {calculation: 1}
    netting_sets: list[dict[str, Any]] = []
    legs: list[dict[str, Any]] = []
    for index, netting_set in enumerate(fixture["netting_sets"]):
        where = f"netting_sets[{index}]"
        row = read_fields(netting_set, mapping.keys_for("netting_set"), mapping, where)
        netting_sets.append(row)
        legs.extend(legs_of(netting_set, mapping, calculation, fx, where))
    return PrototypeInputs(params, fx, netting_sets, legs)
