# Fuel Price Crawler & Spreadsheet Generator

A portable, self-contained Python script to automatically scrape fuel prices across Indian states and cities, validate data, and generate structured Excel sheets.

## 🚀 Features

*   **Daily Price Scraping:** Fetches live Petrol, Diesel, and CNG rates for Indian states and cities.
*   **State Average Calculations:** Computes mathematical averages for all states, correctly factoring in commercial EV charging rates and validated fallback parameters.
*   **Enclave Remappings:** Automatically corrects geographic mappings (e.g., placing `Pandakkal` in Puducherry, `Hyderabad` in Telangana, and `Gurgaon` in Haryana).
*   **Dynamic Paths:** The script runs correctly regardless of where the project folder is placed on your system.

## 📂 Output Files

When you run the script, it automatically generates three structured Excel spreadsheets:

1.  **`Fuel_Prices_latest.xlsx`** (10 columns):
    *   *Columns:* `State`, `City`, `Petrol (₹/L)`, `Diesel (₹/L)`, `CNG (₹/Kg)`, `Electric (₹/Unit)`, `Hatchback (₹/km)`, `Sedan (₹/km)`, `SUV (₹/km)`, `Other (₹/km)`
    *   *Vehicle Rates:* Predefined flat per-kilometer vehicle rates:
        *   Hatchback: `8.8`
        *   Sedan: `8.8`
        *   SUV: `13.0`
        *   Other: `4.0`
2.  **`Fuel_Prices.xlsx`** (6 columns):
    *   *Columns:* `State`, `City`, `Petrol (₹/L)`, `Diesel (₹/L)`, `CNG (₹/Kg)`, `Electric (₹/Unit)`
3.  **`Vehicle_Rates.xlsx`** (10 columns):
    *   *Columns:* State, City, and 8 separate columns mapping running rates for Hatchback Petrol/Diesel, Sedan Petrol/Diesel, SUV Petrol/Diesel, Small EV, and Premium EV.

## 🛠️ Requirements & Installation

This project requires **Python 3** and the **`openpyxl`** library.

To install the required library:
```bash
pip install openpyxl
```

## 💻 How to Run

Simply execute the main updater script:
```bash
python3 update_fuel_prices.py
```

The script will fetch the latest rates and overwrite the three active Excel sheets automatically.
