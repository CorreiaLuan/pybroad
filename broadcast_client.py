"""
Python helpers for AE Broadcast Simple Protocol (AESP).

This module wraps the working AESpcNET connection used by rtd_client.py and
exposes a small, Python-friendly API for:

- BC real-time field subscriptions, equivalent to Excel BC("SYMBOL", "FIELD")
- BC quote/asset row subscriptions
- raw Request/Execute/Poke calls for advanced AE Broadcast functions
- field discovery through AESpcNET.QuoteManager
- exploratory BCS/BCSERVER probes for asset search and dataset discovery

AE Broadcast must be installed and bcsys32.exe must be running.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
import os
from pathlib import Path
import sys
import threading
import time
from typing import Any, Callable, Iterable

from dotenv import load_dotenv
import pandas as pd


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")


load_dotenv(Path(__file__).parent / ".env")

AE_DIR = os.environ.get("AE_BROADCAST_DIR", r"C:\Program Files (x86)\AE Broadcast")

import clr  # noqa: E402

clr.AddReference(os.path.join(AE_DIR, "AESpcNET.dll"))
clr.AddReference(os.path.join(AE_DIR, "AESpcNETWrapper64.dll"))

from AESpcNET import (  # noqa: E402
    AdviseCallback,
    BoolResponseCallback,
    ConnectionStatusCallback,
    ContentProxyCommand,
    ContentProxyType,
    Factory,
    ParameterType,
    QuoteManager,
    SPConnectionStatus,
    TableResponseCallback,
    TextResponseCallback,
)
from System.Collections.Generic import List  # noqa: E402
from System.Reflection import BindingFlags  # noqa: E402


QUOTE_FIELDS = [
    "SYM",
    "ULT",
    "HORA",
    "VAR",
    "MAX",
    "MIN",
    "ABR",
    "FEC",
    "BID",
    "ASK",
]


def default_logger(message: str = "") -> None:
    print(message, flush=True)


def parse_quote_row(data: str, fields: Iterable[str] = QUOTE_FIELDS) -> dict[str, str]:
    """Parse a tab-separated BC|QUOTE or BC|ATIVO row into a dictionary."""
    parts = data.split("\t")
    result: dict[str, str] = {}
    for index, name in enumerate(fields):
        result[name] = parts[index].strip() if index < len(parts) else ""
    if len(parts) > len(result):
        result["_extra"] = "\t".join(parts[len(result):]).strip()
    return result


def dotnet_object_to_dict(obj: Any) -> dict[str, Any]:
    """Best-effort conversion of a .NET object into a Python dictionary."""
    result: dict[str, Any] = {}
    try:
        props = obj.GetType().GetProperties()
    except Exception:
        return {"value": str(obj)}

    for prop in props:
        try:
            value = prop.GetValue(obj, None)
        except Exception:
            continue
        result[prop.Name] = str(value) if value is not None else None

    try:
        fields = obj.GetType().GetFields(
            BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance
        )
    except Exception:
        fields = []

    for field in fields:
        name = field.Name
        if name in result:
            continue
        try:
            value = field.GetValue(obj)
        except Exception:
            continue
        result[name] = str(value) if value is not None else None

    return result


def table_to_rows(table: Any) -> list[dict[str, Any]]:
    """
    Best-effort converter for AESpcNET.ContentProxyTable responses.

    Some server functions return a ContentProxyTable. Its shape depends on the
    AE endpoint. When the table is not enumerable from pythonnet, this returns
    a diagnostic row with the table status instead of raising.
    """
    rows: list[dict[str, Any]] = []

    try:
        flags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance
        header = table.GetType().GetField("Header", flags).GetValue(table)
        lines = table.GetType().GetField("Lines", flags).GetValue(table)
        header_names = sorted(list(header.Keys), key=lambda key: int(header[key]))
        for line in lines:
            values = line.GetType().GetProperty("Values").GetValue(line, None)
            row: dict[str, Any] = {}
            for index, name in enumerate(header_names):
                row[name] = str(values[index]) if index < values.Length else ""
            rows.append(row)
        return rows
    except Exception:
        pass

    try:
        for line in table:
            rows.append(dotnet_object_to_dict(line))
        return rows
    except Exception:
        pass

    return [{
        "is_valid": str(getattr(table, "IsValid", "")),
        "empty": str(getattr(table, "Empty", "")),
        "error": str(getattr(table, "Error", "")),
        "error_code": str(getattr(table, "ErrorCode", "")),
        "raw_type": str(type(table)),
    }]


def is_success_response(data: Any) -> bool:
    """Return False for empty responses and AE NOK/error payloads."""
    if data in (None, "", []):
        return False
    if isinstance(data, str):
        return not data.strip().upper().startswith("NOK=")
    if isinstance(data, list) and data:
        first = data[0]
        if isinstance(first, dict):
            is_valid = str(first.get("is_valid", "")).upper()
            error = str(first.get("error", ""))
            if is_valid == "FALSE" or error:
                return False
    return True


def content_proxy_command(
    call_id: int | str,
    *values: Any,
    metadata: bool = False,
    named: dict[str | int, Any] | None = None,
) -> tuple[str, str, str]:
    """
    Build an AETP ContentProxyCall command.

    AE's Excel add-in uses this protocol for many non-streaming functions such
    as catalogs, datasets, and historical requests.
    """
    command = ContentProxyCommand(
        str(call_id),
        ContentProxyType.Metadata if metadata else ContentProxyType.Standard,
    )
    for value in values:
        command.Add(str(value), ParameterType.QuotedText)
    for key, value in (named or {}).items():
        command.Add(str(key), str(value), ParameterType.QuotedText)
    return command.Service, command.Topic, command.CommandText


def format_aetp_date(value: date | datetime | str) -> str:
    """Format dates as YYYYMMDD, the date format expected by AETP history."""
    if isinstance(value, datetime):
        return value.strftime("%Y%m%d")
    if isinstance(value, date):
        return value.strftime("%Y%m%d")
    text = str(value).strip()
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    raise ValueError(f"Unsupported date format: {value!r}")


def parse_aetp_date(value: str) -> date:
    """Parse an AETP YYYYMMDD date."""
    return datetime.strptime(str(value), "%Y%m%d").date()


def parse_float(value: Any) -> float | None:
    """Parse AE numeric strings into Python floats."""
    if value in (None, ""):
        return None
    text = str(value).strip().replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


@dataclass(frozen=True)
class ProbeResult:
    """Result of a low-level Request/Execute/Poke probe."""

    method: str
    service: str
    topic: str
    item: str
    ok: bool
    data: Any = None
    error: str | None = None


class BroadcastClient:
    """
    High-level AE Broadcast client.

    Typical usage:

        from broadcast_client import BroadcastClient

        with BroadcastClient() as bc:
            bc.subscribe_field("USDBRL", "ULT")
            print(bc.wait_for_field("USDBRL", "ULT"))

    Main concepts:

    - service: first Simple Protocol namespace, confirmed service is "BC"
    - topic: operation under the service, confirmed topics include FIELD, QUOTE
    - item: symbol, field, or command payload depending on topic

    Known Excel add-in functions found locally:

    - BC: real-time data
    - BCH: historical data
    - BCS: dataset/search/list function
    - BCSERVER: generic server function
    - BCSTART/BCSTOP/BCSTATUS/BCMONITOR: contribution/link functions
    """

    def __init__(
        self,
        client_id: str = "pybroad",
        logger: Callable[[str], None] | None = default_logger,
    ) -> None:
        self.client_id = client_id
        self.log = logger or (lambda _message="": None)
        self._spc = None
        self._instance = None
        self._callbacks: list[Any] = []
        self._initialized = threading.Event()
        self._connected = False
        self._lock = threading.Lock()
        self._field_subs: list[tuple[str, str]] = []
        self._quote_subs: list[tuple[str, str]] = []
        self._fields: dict[tuple[str, str], str] = {}
        self._quotes: dict[tuple[str, str], dict[str, str]] = {}
        self._raw_rows: dict[tuple[str, str], str] = {}

    def __enter__(self) -> "BroadcastClient":
        self.connect()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.disconnect()

    @property
    def connected(self) -> bool:
        return self._connected

    @property
    def spc(self) -> Any:
        if not self._spc:
            raise RuntimeError("Client is not connected. Call connect() first.")
        return self._spc

    def connect(self, timeout: float = 20.0) -> None:
        """
        Connect to bcsys32.exe and start any queued subscriptions.

        AE drops idle Simple Protocol sessions quickly, so queued subscriptions
        are started immediately inside the Initialized callback.
        """
        if self._connected:
            return

        self.log("[aesp] Connecting to bcsys32.exe ...")

        def on_status(spc, status, msg):
            self.log(f"[status] {status} - {str(msg).strip()!r}")
            if status == SPConnectionStatus.Initialized:
                self._spc = spc
                self._connected = True
                self._start_queued_subscriptions()
                self._initialized.set()
            elif status == SPConnectionStatus.SessionOnline:
                self._spc = spc
                self._connected = True
                self._initialized.set()
            elif status == SPConnectionStatus.Disconnected:
                self._connected = False
                self.log("[aesp] Connection dropped.")

        cb = ConnectionStatusCallback(on_status)
        self._callbacks.append(cb)
        self._instance = Factory.CreateSpcInstance(self.client_id, cb)
        self.log(f"[aesp] Created: {type(self._instance).__name__}")

        if not self._initialized.wait(timeout=timeout):
            raise TimeoutError(
                "Did not reach Initialized. Check that AE Broadcast/bcsys32.exe is running."
            )

    def disconnect(self) -> None:
        spc = self._spc or self._instance
        if spc:
            try:
                spc.Dispose()
            except Exception:
                pass
        self._spc = None
        self._instance = None
        self._connected = False
        self.log("[aesp] Disconnected.")

    def subscribe_field(self, symbol: str, field: str = "ULT") -> None:
        """
        Subscribe to one real-time BC field.

        Equivalent Excel formula:

            =BC("USDBRL", "ULT")

        Common fields include ULT, MAX, MIN, ABR, FEC, VAR, VOL, BID, ASK.
        Use discover_fields() to inspect the local AE field catalog.
        """
        symbol = symbol.strip().upper()
        field = field.strip().upper()
        self._field_subs.append((symbol, field))
        if self._connected:
            self._start_field_sub(symbol, field)

    def subscribe_quote(self, symbol: str, topic: str = "QUOTE") -> None:
        """
        Subscribe to a full real-time quote row.

        Confirmed topics are QUOTE and ATIVO. Both return tab-separated rows
        for many symbols. Parsed fields are available through get_quote().
        """
        symbol = symbol.strip().upper()
        topic = topic.strip().upper()
        self._quote_subs.append((symbol, topic))
        if self._connected:
            self._start_quote_sub(symbol, topic)

    def subscribe_ativo(self, symbol: str) -> None:
        """Shortcut for subscribe_quote(symbol, topic="ATIVO")."""
        self.subscribe_quote(symbol, topic="ATIVO")

    def get_field(self, symbol: str, field: str = "ULT") -> str | None:
        """Return the latest value from a BC|FIELD subscription."""
        key = (symbol.strip().upper(), field.strip().upper())
        with self._lock:
            return self._fields.get(key)

    def get_quote(self, symbol: str, topic: str = "QUOTE") -> dict[str, str] | None:
        """Return the latest parsed BC|QUOTE or BC|ATIVO row."""
        key = (symbol.strip().upper(), topic.strip().upper())
        with self._lock:
            row = self._quotes.get(key)
            return dict(row) if row else None

    def get_raw_row(self, symbol: str, topic: str = "QUOTE") -> str | None:
        """Return the latest raw tab-separated row for a quote subscription."""
        key = (symbol.strip().upper(), topic.strip().upper())
        with self._lock:
            return self._raw_rows.get(key)

    def wait_for_field(
        self,
        symbol: str,
        field: str = "ULT",
        timeout: float = 10.0,
    ) -> str | None:
        """Wait until a field subscription receives its first value."""
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            value = self.get_field(symbol, field)
            if value not in (None, ""):
                return value
            time.sleep(0.05)
        return None

    def wait_for_quote(
        self,
        symbol: str,
        topic: str = "QUOTE",
        timeout: float = 10.0,
    ) -> dict[str, str] | None:
        """Wait until a quote subscription receives its first parsed row."""
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            value = self.get_quote(symbol, topic)
            if value:
                return value
            time.sleep(0.05)
        return None

    def request_text(self, service: str, topic: str, item: str, timeout: float = 8.0) -> str | None:
        """Call ISimpleProtocolClient.Request and wait for a text response."""
        event = threading.Event()
        result: dict[str, str | None] = {"data": None}

        def on_text(data):
            result["data"] = str(data) if data is not None else ""
            event.set()

        cb = TextResponseCallback(on_text)
        self._callbacks.append(cb)
        self.spc.Request(service, topic, item, cb)
        event.wait(timeout)
        return result["data"]

    def execute_text(
        self,
        service: str,
        topic: str,
        command: str,
        timeout: float = 8.0,
    ) -> str | None:
        """Call ISimpleProtocolClient.Execute and wait for a text response."""
        event = threading.Event()
        result: dict[str, str | None] = {"data": None}

        def on_text(data):
            result["data"] = str(data) if data is not None else ""
            event.set()

        cb = TextResponseCallback(on_text)
        self._callbacks.append(cb)
        self.spc.Execute(service, topic, command, cb)
        event.wait(timeout)
        return result["data"]

    def execute_table(
        self,
        service: str,
        topic: str,
        command: str,
        timeout: float = 8.0,
    ) -> list[dict[str, Any]] | None:
        """Call ISimpleProtocolClient.Execute and convert a table response if possible."""
        event = threading.Event()
        result: dict[str, list[dict[str, Any]] | None] = {"data": None}

        def on_table(table):
            result["data"] = table_to_rows(table)
            event.set()

        cb = TableResponseCallback(on_table)
        self._callbacks.append(cb)
        self.spc.Execute(service, topic, command, cb)
        event.wait(timeout)
        return result["data"]

    def poke_text(
        self,
        service: str,
        topic: str,
        item: str,
        data: str,
        timeout: float = 8.0,
    ) -> bool | None:
        """
        Send data to a server item.

        This is mainly useful for contribution/link workflows exposed by
        BCSTART, BCSTOP, BCSTATUS, and BCMONITOR in the Excel add-in.
        """
        event = threading.Event()
        result: dict[str, bool | None] = {"accepted": None}

        def on_bool(accepted):
            result["accepted"] = bool(accepted)
            event.set()

        cb = BoolResponseCallback(on_bool)
        self._callbacks.append(cb)
        self.spc.Poke(service, topic, item, data, cb)
        event.wait(timeout)
        return result["accepted"]

    def bc(self, symbol: str, field: str = "ULT", timeout: float = 10.0) -> str | None:
        """
        Convenience one-liner for Excel BC("SYMBOL", "FIELD").

        This creates a live subscription if needed, waits for the first value,
        and returns the latest value.
        """
        key = (symbol.strip().upper(), field.strip().upper())
        if key not in self._field_subs:
            self.subscribe_field(*key)
        return self.wait_for_field(*key, timeout=timeout)

    def bch(self, symbol: str, fields: str, start: str, end: str = "", df: bool = True, **options):
        """
        Compatibility helper for the Excel BCH historical-data function.

        For daily data this uses the AETP historical endpoint discovered from
        the installed Broadcast add-in: ContentProxyCall(142).
        
        Args:
            symbol: Stock symbol (e.g., "PETR4")
            fields: Semicolon-separated fields (e.g., "ULT;MAX;MIN")
            start: Start date string
            end: End date string (defaults to today)
            df: If True, return pandas DataFrame; if False, return ProbeResult (default: True)
        """
        # Map Portuguese/Excel field abbreviations to internal field names
        field_mapping = {
            "ult": "close",      # Último = Last/Close
            "max": "high",       # Máximo = High
            "min": "low",        # Mínimo = Low
            "aber": "open",      # Abertura = Open
            "fech": "close",     # Fechamento = Close
            "vol": "quantity",   # Volume = Quantity
            "volume": "quantity",
            "close": "close",
            "open": "open",
            "high": "high",
            "low": "low",
        }
        
        rows = self.historical_daily(symbol, start, end or datetime.now().date(), df=False)
        requested = [field.strip().lower() for field in fields.split(";") if field.strip()]
        
        if requested:
            rows = [
                {
                    "date": row["date"],
                    **{
                        field: row.get(field_mapping.get(field, field))
                        for field in requested
                        if field_mapping.get(field, field) in row
                    }
                }
                for row in rows
            ]
        
        if df:
            result_df = pd.DataFrame(rows)
            if not result_df.empty:
                result_df['date'] = pd.to_datetime(result_df['date'])
                result_df = result_df.set_index('date').sort_index()
            return result_df
        else:
            return ProbeResult("execute_table", "AETP", "AETP", "ContentProxyCall(142)", bool(rows), data=rows)

    def historical_daily(
        self,
        symbol: str,
        start: date | datetime | str,
        end: date | datetime | str,
        period: str = "D",
        nominal: bool = False,
        timeout: float = 20.0,
        df: bool = True,
    ):
        """
        Return daily historical rows from AE Broadcast AETP history.

        The endpoint was derived from the installed BCH implementation:

            AETP|AETP ContentProxyCall(142, ...)

        Useful normalized keys:

        - date
        - open
        - high
        - low
        - close
        - trades
        - quantity
        - financial_volume

        The raw AETP row is preserved under "raw".
        
        Args:
            df: If True, return pandas DataFrame; if False, return list of dicts (default: True)
        """
        service, topic, command = content_proxy_command(
            142,
            named={
                10029: period,
                961: format_aetp_date(start),
                1789: format_aetp_date(end),
                305: symbol.strip().upper(),
                10022: "1" if nominal else "0",
            },
        )
        rows = self.execute_table(service, topic, command, timeout=timeout) or []
        if not is_success_response(rows):
            raise RuntimeError(f"AE historical request failed: {rows}")

        normalized: list[dict[str, Any]] = []
        for row in rows:
            try:
                row_date = parse_aetp_date(row["476"])
            except Exception:
                continue
            normalized.append({
                "date": row_date,
                "open": parse_float(row.get("407")),
                "high": parse_float(row.get("278")),
                "low": parse_float(row.get("327")),
                "close": parse_float(row.get("2663")),
                "trades": parse_float(row.get("901")),
                "quantity": parse_float(row.get("475")),
                "financial_volume": parse_float(row.get("474")),
                "raw": row,
            })

        normalized.sort(key=lambda item: item["date"])
        
        if df:
            result_df = pd.DataFrame(normalized)
            if not result_df.empty:
                result_df['date'] = pd.to_datetime(result_df['date'])
                result_df = result_df.set_index('date').sort_index()
            return result_df
        else:
            return normalized

    def bcs(self, query: str, **options) -> list[ProbeResult]:
        """
        Experimental helper for the Excel BCS dataset/search function.

        Use this to look for assets or datasets. Because the local DLL exposes
        BCS but not public documentation for its payload shape, this tries a
        small set of likely Request/Execute forms and returns every response.
        """
        command = query
        if options:
            suffix = ";".join(f"{key}={value}" for key, value in options.items())
            command = f"{query};{suffix}"
        return self.discover_assets(command)

    def bcserver(self, service: str, topic: str, item: str, subitem: str = "") -> list[ProbeResult]:
        """
        Generic server-function helper inspired by Excel BCSERVER.

        It tests Request and Execute using the supplied service/topic/item. Use
        this when you know the protocol coordinates but not which call style the
        endpoint expects.
        """
        command = item if not subitem else f"{item};{subitem}"
        return [
            self.probe("request_text", service, topic, command),
            self.probe("execute_text", service, topic, command),
            self.probe("execute_table", service, topic, command),
        ]

    def discover_fields(self, extra_fields: Iterable[str] | None = None, timeout: float = 15.0) -> list[dict[str, Any]]:
        """
        Load AE's quote field catalog through AESpcNET.QuoteManager.

        This is the recommended way to find valid BC field names. Returned rows
        usually include properties such as field id, description, AETP id, and
        data type, depending on your installed AE version.
        """
        event = threading.Event()
        result: dict[str, Any] = {"ok": False, "manager": None}

        def on_loaded(manager, ok):
            result["ok"] = bool(ok)
            result["manager"] = manager
            event.set()

        cb = QuoteManager.LoadedCallback(on_loaded)
        self._callbacks.append(cb)
        extras = List[str]()
        for field in extra_fields or []:
            extras.Add(str(field))
        manager = QuoteManager(self.spc, cb, extras)
        self._callbacks.append(manager)
        event.wait(timeout)

        if not result["ok"]:
            return []

        fields: list[dict[str, Any]] = []
        try:
            for field_info in result["manager"].GetQuoteFields():
                row = dotnet_object_to_dict(field_info)
                row.setdefault("text", str(field_info))
                fields.append(row)
        except Exception as exc:
            fields.append({"error": str(exc), "manager": str(result["manager"])})
        return fields

    def find_fields(self, text: str, timeout: float = 15.0) -> list[dict[str, Any]]:
        """Search the local quote field catalog by id, description, or text."""
        needle = text.upper()
        matches: list[dict[str, Any]] = []
        for row in self.discover_fields(timeout=timeout):
            haystack = " ".join(str(value) for value in row.values()).upper()
            if needle in haystack:
                matches.append(row)
        return matches

    def discover_assets(self, query: str, timeout: float = 8.0) -> list[ProbeResult]:
        """
        Try common BCS/asset-search protocol shapes for a query string.

        This is intentionally exploratory. It does not assume one undocumented
        BCS command format. Inspect returned ProbeResult values and keep the
        service/topic/item combination that returns useful data on your terminal.
        """
        candidates = [
            ("request_text", "BC", "BCS", query),
            ("execute_text", "BC", "BCS", query),
            ("execute_table", "BC", "BCS", query),
            ("request_text", "BC", "SEARCH", query),
            ("execute_text", "BC", "SEARCH", query),
            ("request_text", "BCS", "FIELD", query),
            ("execute_text", "BCS", "FIELD", query),
            ("execute_table", "BCS", "FIELD", query),
            ("request_text", "BCS", "SEARCH", query),
            ("execute_text", "BCS", "SEARCH", query),
            ("execute_table", "BCS", "SEARCH", query),
        ]
        return [
            self.probe(method, service, topic, item, timeout=timeout)
            for method, service, topic, item in candidates
        ]

    def probe(
        self,
        method: str,
        service: str,
        topic: str,
        item: str,
        timeout: float = 8.0,
    ) -> ProbeResult:
        """Run one low-level probe and capture errors as data."""
        try:
            if method == "request_text":
                data = self.request_text(service, topic, item, timeout)
            elif method == "execute_text":
                data = self.execute_text(service, topic, item, timeout)
            elif method == "execute_table":
                data = self.execute_table(service, topic, item, timeout)
            else:
                raise ValueError(f"Unknown probe method: {method}")
            ok = is_success_response(data)
            return ProbeResult(method, service, topic, item, ok, data=data)
        except Exception as exc:
            return ProbeResult(method, service, topic, item, False, error=str(exc))

    def _start_queued_subscriptions(self) -> None:
        for symbol, field in self._field_subs:
            self._start_field_sub(symbol, field)
        for symbol, topic in self._quote_subs:
            self._start_quote_sub(symbol, topic)

    def _start_field_sub(self, symbol: str, field: str) -> None:
        item = f"{symbol}.{field}"

        def on_adv(_service, _topic, _item, data):
            value = data.strip() if data else ""
            with self._lock:
                self._fields[(symbol, field)] = value

        def on_bool(accepted):
            self.log(f"[field] {symbol}.{field} accepted={accepted}")

        cb_adv = AdviseCallback(on_adv)
        cb_bool = BoolResponseCallback(on_bool)
        self._callbacks.extend([cb_adv, cb_bool])
        self.spc.StartAdvise("BC", "FIELD", item, cb_adv, cb_bool)

    def _start_quote_sub(self, symbol: str, topic: str) -> None:
        def on_adv(_service, _topic, _item, data):
            if not data:
                return
            parsed = parse_quote_row(data)
            with self._lock:
                self._raw_rows[(symbol, topic)] = data
                self._quotes[(symbol, topic)] = parsed

        def on_bool(accepted):
            self.log(f"[{topic.lower()}] {symbol} accepted={accepted}")

        cb_adv = AdviseCallback(on_adv)
        cb_bool = BoolResponseCallback(on_bool)
        self._callbacks.extend([cb_adv, cb_bool])
        self.spc.StartAdvise("BC", topic, symbol, cb_adv, cb_bool)


__all__ = [
    "AE_DIR",
    "BroadcastClient",
    "ProbeResult",
    "QUOTE_FIELDS",
    "content_proxy_command",
    "default_logger",
    "dotnet_object_to_dict",
    "format_aetp_date",
    "is_success_response",
    "parse_aetp_date",
    "parse_float",
    "parse_quote_row",
    "table_to_rows",
]
