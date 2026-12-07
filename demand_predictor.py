import xlwings as xw
import numpy as np
from statsmodels.tsa.statespace.sarimax import SARIMAX
import warnings
import math
from datetime import datetime, timedelta

warnings.filterwarnings("ignore")

# --- 1. CORE LOGIC FUNCTIONS ---

def calculate_stockout_date(stock, forecast):
    """Predicts the month when inventory hits zero based on monthly demand."""
    rem = stock
    start_date = datetime.now()
    for i, demand in enumerate(forecast):
        rem -= demand
        if rem <= 0:
            target_date = start_date + timedelta(days=i * 30.44)
            return target_date.strftime("%b %Y")
    return "Post-Horizon"

def fast_tune_sarimax(series_data, moving_avg, steps=60):
    """
    Generates 5-year forecast with Outlier Clipping and Hybrid Blending.
    If SARIMAX deviates too far from the average, it pulls back to the mean.
    """
    series = np.array(series_data)
    if np.sum(series) == 0:
        return [0.0] * steps
    
    # 1. OUTLIER CLIPPING (Suppresses massive one-time spikes)
    mean_val = np.mean(series)
    std_val = np.std(series)
    if std_val > 0:
        threshold = mean_val + (2.5 * std_val)
        series = np.clip(series, a_min=0, a_max=threshold)

    try:
        # Simplified SARIMA order (1,1,0) for better stability on smaller datasets
        model = SARIMAX(
            series,
            order=(1, 1, 0),
            seasonal_order=(0, 1, 0, 12),
            enforce_stationarity=False,
            enforce_invertibility=False
        )
        res = model.fit(disp=False, maxiter=25)
        forecast = res.forecast(steps=steps)
        
        # 2. HYBRID BLENDING LOGIC
        # Prevents SARIMAX from extreme growth or decline
        final_forecast = []
        for val in forecast:
            val = max(0, val)  # No negative wine sales
            # If SARIMAX is > 50% different from the Moving Average, blend them
            if abs(val - moving_avg) > (moving_avg * 0.5):
                blended_val = (val + moving_avg) / 2
                final_forecast.append(blended_val)
            else:
                final_forecast.append(val)
        
        return final_forecast
        
    except:
        # Fallback to the stable average if the model fails
        return [max(0, moving_avg)] * steps

def safe_float(val):
    try:
        return float(val) if val is not None else 0.0
    except:
        return 0.0

# --- 2. MAIN PREDICTION ENGINE ---

def run_prediction():
    print("--- Starting Hybrid Predictor (Stability Rails Engaged) ---")
    try:
        wb = xw.books.active
        if 'Data_Audit' not in [s.name for s in wb.sheets]:
            print("!!! ERROR: Data_Audit not found. Run the Data Extractor script first.")
            return

        audit = wb.sheets['Data_Audit']
        app = wb.app
        app.calculation = 'manual'
        
        # Identify column indices dynamically from headers
        headers = audit.range("A1:BA1").value
        try:
            mv_idx = headers.index("Moving Average")
        except ValueError:
            print("!!! ERROR: 'Moving Average' column not found in Data_Audit.")
            app.calculation = 'automatic'
            return

        # Distance between the first data column (Index 4) and the Moving Average column
        hist_len = mv_idx - 4 
        
        data = audit.range("A2").expand().value
        if data and not isinstance(data[0], list):
            data = [data]

        results = {"1": [], "2": [], "3": [], "4": []}

        for row in data:
            if not row or row[0] is None:
                continue
            
            wine_name = row[0]
            u_class = str(row[1]).split('.')[0]  # Standardize class as string "1", "2", etc.
            if u_class not in results:
                continue

            # Stock is Remaining Inv (Col 2) + Planned Bottling (Col 3)
            total_stock = safe_float(row[2]) + safe_float(row[3])
            
            # Fetch the actual sales history slice
            full_history = [safe_float(x) for x in row[4: 4 + hist_len]]
            avg_m = safe_float(row[mv_idx]) 
            
            # --- GENERATE FORECASTS ---
            f_sx = fast_tune_sarimax(full_history, avg_m, steps=60)
            f_avg = [avg_m] * 60

            # MRP Constants based on Lead Time
            lt_map = {"1": 12, "2": 18, "3": 24, "4": 36}
            lt = lt_map[u_class]

            # SX Calculations
            sx_burn = sum(f_sx[:lt])
            sx_target_demand = sum(f_sx[lt:lt + 12])
            sx_inv_at_launch = max(0, total_stock - sx_burn)
            
            # AVG Calculations
            avg_burn = avg_m * lt
            avg_target_demand = avg_m * 12
            avg_inv_at_launch = max(0, total_stock - avg_burn)

            # Status now depends on AVG model
            status = "URGENT" if (avg_inv_at_launch < (avg_target_demand * 0.15)) else "STABLE"

            # Build the results row
            results[u_class].append([
                wine_name,
                u_class,
                lt,
                math.floor(total_stock),
                math.floor(sx_burn),
                math.floor(sx_inv_at_launch),
                math.floor(sx_target_demand),
                calculate_stockout_date(total_stock, f_sx),
                math.floor(avg_burn),
                math.floor(avg_inv_at_launch),
                math.floor(avg_target_demand),
                calculate_stockout_date(total_stock, f_avg),
                math.floor(max(0, sx_target_demand - sx_inv_at_launch)),
                math.floor(max(0, avg_target_demand - avg_inv_at_launch)),
                status
            ])

        # Write out to individual MRP sheets
        for c_key, c_data in results.items():
            if not c_data:
                continue

            sheet_name = f'Class{c_key}_MRP'
            
            if sheet_name in [s.name for s in wb.sheets]:
                sh = wb.sheets[sheet_name]
                sh.clear()
            else:
                sh = wb.sheets.add(sheet_name)
            
            mrp_headers = [
                "Wine Name", "Class", "Lead Time", "Total Stock",
                "SX: Burn", "SX: Launch Inv", "SX: 12mo Demand", "SX: Stockout",
                "AVG: Burn", "AVG: Launch Inv", "AVG: 12mo Demand", "AVG: Stockout",
                "SX: GOAL", "AVG: GOAL", "Status"
            ]
            
            sh.range("A1").value = mrp_headers
            sh.range("A2").value = c_data
            
            # Formatting
            sh.range("A1:O1").api.Font.Bold = True
            sh.range("A:O").autofit()

        app.calculation = 'automatic'
        print("--- SUCCESS: Stable MRP Results Generated ---")

    except Exception as e:
        import traceback
        traceback.print_exc()
        try:
            wb.app.calculation = 'automatic'
        except:
            pass
        print(f"!!! PREDICTOR ERROR: {e}")

if __name__ == "__main__":
    run_prediction()