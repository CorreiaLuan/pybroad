# Pandas Integration for BroadcastClient

## Overview

The BroadcastClient now uses pandas DataFrames by default. An optional `df` parameter (defaults to `True`) controls the return type for data methods.

## Key Methods

### `historical_daily(symbol, start, end, period="D", nominal=False, timeout=20.0, df=True)`
Returns daily historical data.

```python
from broadcast_client import BroadcastClient

with BroadcastClient() as bc:
    # Default: returns DataFrame
    df = bc.historical_daily("PETR4", "2026-01-01", "2026-01-31")
    
    # Legacy format: returns list of dicts
    data = bc.historical_daily("PETR4", "2026-01-01", "2026-01-31", df=False)
```

**DataFrame columns:**
- `open`, `high`, `low`, `close`, `trades`, `quantity`, `financial_volume`, `raw`
- Index: datetime (sorted)

### `bch(symbol, fields, start, end="", df=True)`
Historical data with requested fields (Portuguese abbreviations supported).

```python
with BroadcastClient() as bc:
    # Default: returns DataFrame with specific fields
    df = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31")
    
    # Legacy format
    result = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31", df=False)
```

**Supported Field Mappings:**
- `ULT` → `close` (Último/Last)
- `MAX` → `high` (Máximo)
- `MIN` → `low` (Mínimo)
- `ABER` → `open` (Abertura)
- `FECH` → `close` (Fechamento)
- `VOL` → `quantity` (Volume)

## Examples

### Basic DataFrame Operations

```python
df = bc.historical_daily("PETR4", "2026-01-01", "2026-01-31")

# View data
print(df.head())
print(df.describe())

# Filter by date
jan_df = df['2026-01']
week1_df = df['2026-01-01':'2026-01-07']

# Access columns
closing_prices = df['close']
```

### Statistical Analysis

```python
# Calculate statistics
mean_price = df['close'].mean()
max_high = df['high'].max()
min_low = df['low'].min()

# Volatility
volatility = df['close'].std()

# Daily returns
df['returns'] = df['close'].pct_change()
mean_return = df['returns'].mean()
```

### Time Series Operations

```python
# Resample to weekly/monthly data
weekly = df['close'].resample('W').last()
monthly = df['close'].resample('M').agg(['first', 'last', 'min', 'max'])

# Rolling averages
df['MA20'] = df['close'].rolling(20).mean()
df['MA50'] = df['close'].rolling(50).mean()
```

### Export Data

```python
# To CSV
df.to_csv("stock_data.csv")

# To Excel (requires openpyxl)
df.to_excel("stock_data.xlsx")

# To JSON
df.to_json("stock_data.json")
```

### Multiple Stock Comparison

```python
stocks = ['PETR4', 'VALE3', 'ABEV3']
data = {}

for stock in stocks:
    df_stock = bc.historical_daily(stock, "2026-01-01", "2026-01-31")
    data[stock] = df_stock['close']

df_comparison = pd.DataFrame(data)
```

## Backward Compatibility

Existing code using `df=False` continues to work:

```python
# Returns ProbeResult or list of dicts (legacy format)
result = bc.historical_daily("PETR4", "2026-01-01", "2026-01-31", df=False)
result = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31", df=False)
```

## Updated Files

1. **broadcast_client.py**
   - `historical_daily()` now has optional `df` parameter (default: `True`)
   - `bch()` now has optional `df` parameter (default: `True`)
   - Removed separate `_df()` methods
   - Portuguese field mapping in `bch()`

2. **test.py**
   - Updated to use simplified API

3. **ibovespa_12m_chart.py**
   - Simplified to use default DataFrame return

4. **pandas_example.py**
   - Comprehensive examples of DataFrame operations
   - Shows both `df=True` and `df=False` usage

5. **requirements.txt**
   - Includes `pandas` dependency

## Running Examples

```bash
# Basic test with field filtering
python test.py

# Comprehensive pandas examples
python pandas_example.py

# Generate 12-month Ibovespa chart
python ibovespa_12m_chart.py
```

## Benefits

1. **Simpler API** - one method with optional parameter instead of two
2. **Pandas by Default** - modern data analysis is the default behavior
3. **Backward Compatible** - legacy code still works with `df=False`
4. **Easier Data Manipulation** - slice, filter, group data naturally
5. **Time Series Support** - resampling, date-based indexing, rolling operations

