# AE Broadcast Python Client

This project wraps AE Broadcast Simple Protocol through `AESpcNET.dll`, so Python
can read Broadcast market data without Excel.

AE Broadcast must be installed and `bcsys32.exe` must be running.

## Quick Start

```python
from broadcast_client import BroadcastClient

with BroadcastClient() as bc:
    bc.subscribe_field("USDBRL", "ULT")
    print(bc.wait_for_field("USDBRL", "ULT"))
```

One-line equivalent of Excel `BC("USDBRL", "ULT")`:

```python
with BroadcastClient() as bc:
    last = bc.bc("USDBRL", "ULT")
    print(last)
```

Full quote rows:

```python
with BroadcastClient() as bc:
    bc.subscribe_quote("PETR4")
    row = bc.wait_for_quote("PETR4")
    print(row)
```

## Known Functions

The installed Broadcast add-in exposes these function families:

| Function | Purpose | Python helper |
| --- | --- | --- |
| `BC` | Real-time market data | `bc()`, `subscribe_field()`, `subscribe_quote()` |
| `BCH` | Historical data | `bch()` experimental helper |
| `BCS` | Dataset/search/list function | `bcs()`, `discover_assets()` exploratory helpers |
| `BCSERVER` | Generic server call | `bcserver()` |
| `BCSTART` | Start contribution/link service | use `poke_text()` or `bcserver()` |
| `BCSTOP` | Stop contribution/link service | use `poke_text()` or `bcserver()` |
| `BCSTATUS` | Contribution/link status | use `bcserver()` |
| `BCMONITOR` | Contribution/link monitor | use `bcserver()` |

The Simple Protocol client itself supports:

```text
StartAdvise(service, topic, item)  # streaming subscriptions
StopAdvise(service, topic, item)
Request(service, topic, item)      # request/response
Execute(service, topic, command)   # command/response
Poke(service, topic, item, data)   # send/contribute values
```

Confirmed working service/topic pairs in this project:

```text
BC | FIELD   item = "SYMBOL.FIELD"
BC | QUOTE   item = "SYMBOL"
BC | ATIVO   item = "SYMBOL"
```

## Finding Fields

Use `discover_fields()`. It loads the local AE quote field catalog through
`AESpcNET.QuoteManager`.

```python
from broadcast_client import BroadcastClient

with BroadcastClient() as bc:
    fields = bc.discover_fields()
    for field in fields[:20]:
        print(field)
```

Search fields by text:

```python
with BroadcastClient() as bc:
    for field in bc.find_fields("volume"):
        print(field)
```

Common field names include:

```text
ULT, MAX, MIN, ABR, FEC, VAR, VOL, BID, ASK, HORA
```

The exact catalog depends on your AE Broadcast installation and permissions.

## Finding Assets

Asset search appears to be exposed through the Broadcast Excel `BCS` function,
but the exact command shape is not public in the files inspected so far. The
module therefore provides probes instead of pretending there is one universal
format.

```python
from broadcast_client import BroadcastClient

with BroadcastClient() as bc:
    results = bc.discover_assets("PETR")
    for result in results:
        print(result.method, result.service, result.topic, result.ok)
        print(result.data or result.error)
```

Shortcut:

```python
with BroadcastClient() as bc:
    for result in bc.bcs("PETR"):
        print(result)
```

When one probe returns useful data, keep that `method/service/topic/item` shape
and call the lower-level helper directly:

```python
with BroadcastClient() as bc:
    data = bc.request_text("BC", "BCS", "PETR")
    print(data)
```

## Historical Data

`BCH` is present in the installed add-in and is intended for historical data.
The helper currently sends a readable command through `BC|BCH` and returns the
raw probe result:

```python
with BroadcastClient() as bc:
    result = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31")
    print(result)
```

If your AE terminal returns a specific error or table, use that response to
refine the command format.

## Notes For Other Python Users

- Use 64-bit Python. The installed Broadcast wrapper is 64-bit.
- Install dependencies from `requirements.txt`.
- Keep callback objects alive. `BroadcastClient` does this internally with
  `_callbacks`.
- Subscribe immediately after connection. AE can drop idle Simple Protocol
  sessions after a short timeout.
- Use `.env` only for local configuration. Do not commit credentials.
