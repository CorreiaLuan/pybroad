"""
Example: Using pandas DataFrames with BroadcastClient

This script demonstrates various pandas operations on stock data
retrieved from AE Broadcast through BroadcastClient.

All methods return DataFrames by default (df=True parameter).
Use df=False to get the legacy list-of-dicts format.
"""

from broadcast_client import BroadcastClient
import pandas as pd

def main():
    print("=" * 70)
    print("BroadcastClient with Pandas - Examples")
    print("=" * 70)
    
    with BroadcastClient() as bc:
        # Example 1: Get historical data as DataFrame (default)
        print("\n1. Getting PETR4 historical data as DataFrame:")
        print("-" * 70)
        df = bc.historical_daily("PETR4", "2026-01-01", "2026-01-31")
        print(f"Shape: {df.shape}")
        print(f"Columns: {df.columns.tolist()}")
        print("\nFirst 5 rows:")
        print(df.head())
        
        # Example 2: Get BCH historical data with specific fields
        print("\n2. Getting PETR4 with specific fields (ULT, MAX, MIN):")
        print("-" * 70)
        df_simple = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31")
        print(df_simple)
        
        # Example 3: Legacy format - list of dicts
        print("\n3. Get legacy format (df=False) - as list of dicts:")
        print("-" * 70)
        legacy_data = bc.bch("PETR4", "ULT;MAX;MIN", "2026-01-01", "2026-01-31", df=False)
        print(f"Type: {type(legacy_data)}")
        if hasattr(legacy_data, 'data'):
            print(f"First result item: {legacy_data.data[0] if legacy_data.data else 'No data'}")
        
        # Example 4: Data analysis  
        print("\n4. Statistical Analysis:")
        print("-" * 70)
        if 'close' in df.columns:
            print(f"Close price statistics:")
            print(df['close'].describe())
        
        # Example 5: Calculate daily returns
        print("\n5. Calculate daily returns:")
        print("-" * 70)
        df['returns'] = df['close'].pct_change() * 100
        print(df[['close', 'returns']].head(10))
        
        # Example 6: Filter data
        print("\n6. Days where close > high (data validation):")
        print("-" * 70)
        invalid = df[df['close'] > df['high']]
        if len(invalid) > 0:
            print(invalid)
        else:
            print("No invalid records found (good data quality)")
        
        # Example 7: Grouping and aggregation
        print("\n7. Monthly statistics:")
        print("-" * 70)
        monthly = df['close'].resample('M').agg(['first', 'last', 'min', 'max', 'mean'])
        print(monthly)
        
        # Example 8: Export to CSV
        print("\n8. Export data:")
        print("-" * 70)
        df.to_csv("petr4_data.csv")
        df_simple.to_csv("petr4_simple.csv")
        print("✓ Exported to petr4_data.csv and petr4_simple.csv")
        
        # Example 9: Multiple stocks comparison
        print("\n9. Comparing multiple stocks:")
        print("-" * 70)
        stocks = ['PETR4', 'VALE3', 'ABEV3']
        closing_prices = {}
        
        for stock in stocks:
            try:
                df_stock = bc.historical_daily(stock, "2026-01-02", "2026-01-31")
                if not df_stock.empty and 'close' in df_stock.columns:
                    closing_prices[stock] = df_stock['close']
                    print(f"{stock}: {len(df_stock)} days, avg close: {df_stock['close'].mean():.2f}")
            except Exception as e:
                print(f"{stock}: Error - {e}")
        
        if closing_prices:
            df_comparison = pd.DataFrame(closing_prices)
            print(f"\nComparison shape: {df_comparison.shape}")

if __name__ == "__main__":
    main()
