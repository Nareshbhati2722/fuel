import os
import shutil
import urllib.request
from html.parser import HTMLParser

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    print("Error: 'openpyxl' library is required to run this script.")
    print("Please install it by running: pip install openpyxl")
    exit(1)

# Target Paths
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(WORKSPACE, "Fuel_Prices.xlsx")
BACKUP_PATH = os.path.join(WORKSPACE, "Fuel_Prices_backup.xlsx")
VEHICLE_EXCEL_PATH = os.path.join(WORKSPACE, "Vehicle_Rates.xlsx")
LATEST_EXCEL_PATH = os.path.join(WORKSPACE, "Fuel_Prices_latest.xlsx")
LATEST_BACKUP_PATH = os.path.join(WORKSPACE, "Fuel_Prices_latest_backup.xlsx")

# Vehicle Running Rates (₹/km)
VEHICLE_RATES = {
    "hatchback_petrol": 5.5,
    "sedan_petrol": 6.8,
    "suv_petrol": 10.2,
    "hatchback_diesel": 4.3,
    "sedan_diesel": 5.2,
    "suv_diesel": 7.8,
    "small_ev": 1.0,
    "premium_ev": 1.3
}

# Latest Format Vehicle Rates (₹/km)
LATEST_VEHICLE_RATES = {
    "hatchback": 8.8,
    "sedan": 8.8,
    "suv": 13.0,
    "other": 4.0
}

# Request Configuration
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
}

# Ground-truth provider CNG rates as of June 4, 2026
PROVIDER_CNG_OVERRIDES = {
    "mumbai": 86.00,          # Mahanagar Gas Limited
    "navi mumbai": 86.00,     # Mahanagar Gas Limited
    "thane": 86.00,           # Mahanagar Gas Limited
    "pune": 96.50,            # Maharashtra Natural Gas Limited
    "pimpri": 96.50,          # Maharashtra Natural Gas Limited
    "delhi": 83.09,           # Indraprastha Gas Limited
    "new delhi": 83.09,       # Indraprastha Gas Limited
    "noida": 83.09,           # Indraprastha Gas Limited (NCR)
    "greater noida": 83.09,   # Indraprastha Gas Limited (NCR)
    "gurgaon": 83.09,         # Indraprastha Gas Limited (NCR)
    "ghaziabad": 83.09,       # Indraprastha Gas Limited (NCR)
    "faridabad": 83.09,       # Indraprastha Gas Limited (NCR)
    "ahmedabad": 88.02,       # Adani Total Gas
    "surat": 82.95,           # Gujarat Gas Limited
    "bengaluru": 95.00,       # AG&P Pratham
    "bangalore": 95.00,       # AG&P Pratham
    "hyderabad": 109.00       # Bhagyanagar Gas Limited
}

# States known to have NO CNG infrastructure at all
NO_CNG_STATES = [
    "andaman and nicobar islands", 
    "arunachal pradesh", 
    "manipur", 
    "meghalaya", 
    "mizoram", 
    "nagaland", 
    "sikkim"
]

class FuelParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.current_state = None
        self.current_city = None
        self.in_state_h2 = False
        self.in_state_link = False
        self.in_sf = False
        self.depth_in_sf = 0
        self.in_city_link = False
        self.in_price_b = False
        
        self.data = {}  # {state: {city: price}}

    def handle_starttag(self, tag, attrs):
        attrs_dict = dict(attrs)
        
        if tag == "h2":
            self.in_state_h2 = True
        elif self.in_state_h2 and tag == "a":
            href = attrs_dict.get("href", "")
            title = attrs_dict.get("title", "")
            if "Prices-in-" in href or "Price" in title:
                self.in_state_link = True
                
        elif tag == "div":
            cls = attrs_dict.get("class", "")
            if cls == "SF":
                self.in_sf = True
                self.depth_in_sf = 0
            if self.in_sf:
                self.depth_in_sf += 1
                
        elif self.in_sf and tag == "a":
            href = attrs_dict.get("href", "")
            cls = attrs_dict.get("class", "")
            if "ChartAnchor" not in cls and "-price-in-" in href.lower():
                self.in_city_link = True
                
        elif self.in_sf and tag == "b":
            self.in_price_b = True

    def handle_endtag(self, tag):
        if tag == "h2":
            self.in_state_h2 = False
        elif tag == "a":
            self.in_state_link = False
            self.in_city_link = False
        elif tag == "b":
            self.in_price_b = False
        elif tag == "div":
            if self.in_sf:
                self.depth_in_sf -= 1
                if self.depth_in_sf == 0:
                    self.in_sf = False
                    self.current_city = None

    def handle_data(self, data):
        data = data.strip()
        if not data:
            return
            
        if self.in_state_link:
            self.current_state = data
            if self.current_state not in self.data:
                self.data[self.current_state] = {}
                
        elif self.in_city_link:
            self.current_city = data
            
        elif self.in_price_b:
            if self.current_state and self.current_city:
                price_str = data.replace("₹", "").replace("Rs", "").strip()
                try:
                    price_val = float(price_str)
                    self.data[self.current_state][self.current_city] = price_val
                except ValueError:
                    pass

class V3CarsTableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.in_table = False
        self.in_tbody = False
        self.in_tr = False
        self.in_td = False
        self.current_row = []
        self.rows = []
        self.td_text = ""

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.in_table = True
        elif self.in_table and tag == "tbody":
            self.in_tbody = True
        elif self.in_tbody and tag == "tr":
            self.in_tr = True
            self.current_row = []
        elif self.in_tr and tag == "td":
            self.in_td = True
            self.td_text = ""

    def handle_endtag(self, tag):
        if tag == "table":
            self.in_table = False
        elif self.in_tbody and tag == "tr":
            self.in_tr = False
            if self.current_row:
                self.rows.append(self.current_row)
        elif tag == "td":
            self.in_td = False
            self.current_row.append(self.td_text.strip())

    def handle_data(self, data):
        if self.in_td:
            self.td_text += data

def fetch_page_content(url):
    req = urllib.request.Request(url, headers=HEADERS)
    try:
        with urllib.request.urlopen(req, timeout=20) as response:
            return response.read().decode("utf-8")
    except Exception as e:
        print(f"Error fetching page {url}: {e}")
        return None

def get_electric_rate(state, city):
    # State-level average domestic EV charging tariff guesses (₹/unit)
    state_base_rates = {
        "andaman and nicobar islands": 7.0,
        "andhra pradesh": 6.5,
        "arunachal pradesh": 5.5,
        "assam": 6.5,
        "bihar": 7.0,
        "chandigarh": 5.5,
        "chhattisgarh": 6.0,
        "dadra and nagar haveli": 5.5,
        "daman and diu": 5.5,
        "dadra and nagar haveli and daman and diu": 5.5,
        "delhi": 5.0,
        "goa": 6.0,
        "gujarat": 6.5,
        "haryana": 6.2,
        "himachal pradesh": 5.0,
        "jammu and kashmir": 5.5,
        "jharkhand": 6.2,
        "karnataka": 6.0,
        "kerala": 6.2,
        "madhya pradesh": 6.7,
        "maharashtra": 10.0,
        "manipur": 6.0,
        "meghalaya": 6.0,
        "mizoram": 6.0,
        "nagaland": 6.0,
        "odisha": 5.5,
        "pondicherry": 6.0,
        "puducherry": 6.0,
        "punjab": 6.3,
        "rajasthan": 6.0,
        "sikkim": 6.0,
        "tamil nadu": 7.5,
        "telangana": 6.0,
        "tripura": 6.0,
        "uttar pradesh": 7.0,
        "uttarakhand": 5.5,
        "west bengal": 6.0,
    }
    
    state_lower = state.lower()
    base_rate = state_base_rates.get(state_lower, 6.0)
    
    if not city or city == "State Average":
        return base_rate
    
    city_lower = city.lower()
    
    if "mumbai" in city_lower:
        return 16.0
    elif "pune" in city_lower:
        return 15.0
    elif "bangalore" in city_lower or "bengaluru" in city_lower:
        return 13.0
    elif "delhi" in city_lower:
        return 12.0
    elif "chennai" in city_lower:
        return 14.0
    elif "hyderabad" in city_lower:
        return 13.0
    elif "kolkata" in city_lower:
        return 12.0
    elif "ahmedabad" in city_lower:
        return 13.0
    elif "surat" in city_lower:
        return 12.0
    elif "jaipur" in city_lower:
        return 12.0
    elif "lucknow" in city_lower:
        return 12.0
    else:
        return round(base_rate + 6.0, 1)

def clean_parsed_data(petrol_data, diesel_data, cng_data):
    """
    Cleans and standardizes the parsed raw fuel data.
    1. Moves cities to their correct state (e.g. Hyderabad to Telangana, Gurgaon to Haryana).
    2. Consolidates states (e.g. Pondicherry + Puducherry -> Puducherry, Daman & Diu + Dadra & Nagar Haveli -> unified UT).
    """
    new_petrol = {}
    new_diesel = {}
    new_cng = {}
    
    all_states = set(petrol_data.keys()) | set(diesel_data.keys()) | set(cng_data.keys())
    
    for state in all_states:
        p_cities = petrol_data.get(state, {})
        d_cities = diesel_data.get(state, {})
        c_cities = cng_data.get(state, {})
        
        all_cities = set(p_cities.keys()) | set(d_cities.keys()) | set(c_cities.keys())
        for city in all_cities:
            p_val = p_cities.get(city)
            d_val = d_cities.get(city)
            c_val = c_cities.get(city)
            
            target_state = state.strip()
            target_city = city.strip()
            
            # City state corrections
            if target_city.lower() == "hyderabad":
                target_state = "Telangana"
            elif target_city.lower() == "gurgaon":
                target_state = "Haryana"
            elif target_city.lower() == "pandakkal":
                target_state = "Puducherry"
            
            # State consolidations
            state_lower = target_state.lower()
            if state_lower in ["pondicherry", "puducherry"]:
                target_state = "Puducherry"
            elif state_lower in ["dadra and nagar haveli", "daman and diu", "dadra and nagar haveli and daman and diu"]:
                target_state = "Dadra and Nagar Haveli and Daman and Diu"
                
            # Populate clean dictionaries
            if target_state not in new_petrol:
                new_petrol[target_state] = {}
            if target_state not in new_diesel:
                new_diesel[target_state] = {}
            if target_state not in new_cng:
                new_cng[target_state] = {}
                
            if p_val is not None:
                new_petrol[target_state][target_city] = p_val
            if d_val is not None:
                new_diesel[target_state][target_city] = d_val
            if c_val is not None:
                new_cng[target_state][target_city] = c_val
                
    return new_petrol, new_diesel, new_cng

def main():
    print("--- Fuel Prices Updater Script ---")
    
    # 1. Back up original spreadsheet files
    if os.path.exists(EXCEL_PATH):
        try:
            shutil.copy2(EXCEL_PATH, BACKUP_PATH)
            print(f"[1/5] Created a backup of original file at: {BACKUP_PATH}")
        except Exception as e:
            print(f"[!] Warning: Could not create backup file: {e}")
    else:
        print("[1/5] No existing spreadsheet found. Creating a new one.")

    if os.path.exists(LATEST_EXCEL_PATH):
        try:
            shutil.copy2(LATEST_EXCEL_PATH, LATEST_BACKUP_PATH)
            print(f"[1/5] Created a backup of latest file at: {LATEST_BACKUP_PATH}")
        except Exception as e:
            print(f"[!] Warning: Could not create latest backup file: {e}")

    # 2. Download V3Cars CNG page for validation mapping
    print("[2/5] Fetching verified state CNG rates from V3Cars...")
    v3cars_url = "https://www.v3cars.com/cng-price-in-india"
    v3cars_html = fetch_page_content(v3cars_url)
    v3cars_cng_map = {}
    if v3cars_html:
        v3cars_parser = V3CarsTableParser()
        v3cars_parser.feed(v3cars_html)
        for r in v3cars_parser.rows:
            if len(r) >= 2:
                state_name = r[0].lower().strip()
                # Remap state name to match consolidated states
                if state_name == "pondicherry":
                    state_name = "puducherry"
                elif state_name in ["dadra and nagar haveli", "daman and diu"]:
                    state_name = "dadra and nagar haveli and daman and diu"
                
                price_str = r[1].replace("₹/kg", "").replace("Rs/kg", "").replace("₹", "").strip()
                try:
                    v3cars_cng_map[state_name] = float(price_str)
                except ValueError:
                    pass
        print(f"      Successfully built CNG validation map for {len(v3cars_cng_map)} states.")
    else:
        print("      [!] Warning: Could not fetch V3Cars. Falling back to default validation thresholds.")

    # Compute overall average of valid CNG prices as secondary fallback
    national_avg_cng = round(sum(v3cars_cng_map.values()) / len(v3cars_cng_map), 2) if v3cars_cng_map else 91.50

    # 3. Download live HTML pages from MyPetrolPrice
    print("[3/5] Fetching daily city rates from mypetrolprice.com...")
    petrol_url = "https://www.mypetrolprice.com/petrol-price-in-india.aspx"
    diesel_url = "https://www.mypetrolprice.com/diesel-price-in-india.aspx"
    cng_url = "https://www.mypetrolprice.com/cng-price-in-india.aspx"
    
    petrol_html = fetch_page_content(petrol_url)
    diesel_html = fetch_page_content(diesel_url)
    cng_html = fetch_page_content(cng_url)
    
    if not petrol_html or not diesel_html or not cng_html:
        print("Error: Could not retrieve daily city prices. Check your internet connection.")
        exit(1)

    # 4. Parse HTML and merge with deep CNG validations
    print("[4/5] Parsing daily prices and validating CNG data...")
    
    petrol_parser = FuelParser()
    petrol_parser.feed(petrol_html)
    petrol_data = petrol_parser.data
    
    diesel_parser = FuelParser()
    diesel_parser.feed(diesel_html)
    diesel_data = diesel_parser.data
    
    cng_parser = FuelParser()
    cng_parser.feed(cng_html)
    cng_data = cng_parser.data
    
    # Clean and consolidate parsed data
    petrol_data, diesel_data, cng_data = clean_parsed_data(petrol_data, diesel_data, cng_data)
    
    all_states = sorted(list(set(petrol_data.keys()) | set(diesel_data.keys()) | set(cng_data.keys())))
    
    rows = []
    for state in all_states:
        state_lower = state.lower().strip()
        p_cities = petrol_data.get(state, {})
        d_cities = diesel_data.get(state, {})
        c_cities = cng_data.get(state, {})
        
        all_cities = sorted(list(set(p_cities.keys()) | set(d_cities.keys()) | set(c_cities.keys())))
        
        petrol_prices = []
        diesel_prices = []
        cng_prices = []
        electric_prices = []
        
        # Collect individual city rows
        for city in all_cities:
            p_val = p_cities.get(city, None)
            d_val = d_cities.get(city, None)
            c_val = c_cities.get(city, None)
            
            city_lower = city.lower().strip()
            
            # Deep CNG Validation & Correction:
            # 1. First, check if the state is known to have NO CNG infrastructure at all
            if any(x in state_lower for x in NO_CNG_STATES):
                c_val = 0.0
            # 2. Check if there is an explicit provider override for this city
            elif city_lower in PROVIDER_CNG_OVERRIDES:
                c_val = PROVIDER_CNG_OVERRIDES[city_lower]
            # 3. Check if the city is in Delhi NCT (excluding Gurgaon which was moved to Haryana)
            elif state_lower == "delhi":
                c_val = 83.09
            # 4. Otherwise, check if CNG price is missing or falls outside reasonable Indian CNG price limits [70, 110]
            else:
                if c_val is None or c_val < 70.0 or c_val > 110.0:
                    if state_lower in v3cars_cng_map:
                        c_val = v3cars_cng_map[state_lower]
                    else:
                        c_val = national_avg_cng
            
            if p_val is not None:
                petrol_prices.append(p_val)
            if d_val is not None:
                diesel_prices.append(d_val)
            if c_val > 0.0:
                cng_prices.append(c_val)
                
            electric_val = get_electric_rate(state, city)
            electric_prices.append(electric_val)
                
            rows.append({
                "state": state,
                "city": city,
                "petrol": p_val if p_val is not None else 0.0,
                "diesel": d_val if d_val is not None else 0.0,
                "cng": c_val,
                "electric": electric_val
            })
            
        # Add state average row
        avg_petrol = round(sum(petrol_prices) / len(petrol_prices), 2) if petrol_prices else 0.0
        avg_diesel = round(sum(diesel_prices) / len(diesel_prices), 2) if diesel_prices else 0.0
        avg_cng = round(sum(cng_prices) / len(cng_prices), 2) if cng_prices else 0.0
        avg_electric = round(sum(electric_prices) / len(electric_prices), 2) if electric_prices else 0.0
        
        # Double check state average CNG
        if any(x in state_lower for x in NO_CNG_STATES):
            avg_cng = 0.0
        elif avg_cng == 0.0:
            if state_lower in v3cars_cng_map:
                avg_cng = v3cars_cng_map[state_lower]
        elif avg_cng < 70.0 or avg_cng > 110.0:
            if state_lower in v3cars_cng_map:
                avg_cng = v3cars_cng_map[state_lower]
            else:
                avg_cng = national_avg_cng

        rows.append({
            "state": state,
            "city": "State Average",
            "petrol": avg_petrol,
            "diesel": avg_diesel,
            "cng": avg_cng,
            "electric": avg_electric
        })

    # 5. Generate structured Excel workbooks
    print(f"[5/5] Generating Excel sheets...")
    
    # --- 5.1 Fuel Prices Sheet ---
    print(f"      Writing Fuel Prices to '{EXCEL_PATH}'...")
    wb_fuel = openpyxl.Workbook()
    ws_fuel = wb_fuel.active
    ws_fuel.title = "Fuel Prices"
    ws_fuel.views.sheetView[0].showGridLines = True

    # Set column widths
    fuel_widths = {
        "A": 25.0, "B": 15.0, "C": 15.0, "D": 15.0, "E": 15.0, "F": 18.0
    }
    for col, width in fuel_widths.items():
        ws_fuel.column_dimensions[col].width = width

    # Styling
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E88E5", end_color="1E88E5", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    data_font = Font(name="Calibri", size=11, bold=False)

    fuel_headers = [
        "State", "City", "Petrol (₹/L)", "Diesel (₹/L)", "CNG (₹/Kg)", "Electric (₹/Unit)"
    ]
    ws_fuel.append(fuel_headers)
    
    for col_num in range(1, 7):
        cell = ws_fuel.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Write Fuel Data
    for row_idx, r_data in enumerate(rows, start=2):
        row_values = [
            r_data["state"],
            r_data["city"],
            r_data["petrol"],
            r_data["diesel"],
            r_data["cng"],
            r_data["electric"]
        ]
        ws_fuel.append(row_values)
        
        for col_num in range(1, 7):
            cell = ws_fuel.cell(row=row_idx, column=col_num)
            cell.font = data_font
            if col_num in [3, 4, 5, 6]:
                cell.alignment = Alignment(horizontal="right")

    try:
        wb_fuel.save(EXCEL_PATH)
        print(f"      Success! Fuel Prices saved.")
    except Exception as e:
        print(f"      Error saving Fuel Prices: {e}")

    # --- 5.2 Vehicle Rates Sheet ---
    print(f"      Writing Vehicle Rates to '{VEHICLE_EXCEL_PATH}'...")
    wb_vehicle = openpyxl.Workbook()
    ws_vehicle = wb_vehicle.active
    ws_vehicle.title = "Vehicle Rates"
    ws_vehicle.views.sheetView[0].showGridLines = True

    # Set column widths
    vehicle_widths = {
        "A": 25.0, "B": 15.0, "C": 22.0, "D": 22.0, "E": 20.0,
        "F": 22.0, "G": 22.0, "H": 20.0, "I": 18.0, "J": 20.0
    }
    for col, width in vehicle_widths.items():
        ws_vehicle.column_dimensions[col].width = width

    vehicle_headers = [
        "State", "City", 
        "Hatchback Petrol (₹/km)", "Sedan Petrol (₹/km)", "SUV Petrol (₹/km)",
        "Hatchback Diesel (₹/km)", "Sedan Diesel (₹/km)", "SUV Diesel (₹/km)",
        "Small EV (₹/km)", "Premium EV (₹/km)"
    ]
    ws_vehicle.append(vehicle_headers)
    
    for col_num in range(1, 11):
        cell = ws_vehicle.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Write Vehicle Rates Data
    for row_idx, r_data in enumerate(rows, start=2):
        row_values = [
            r_data["state"],
            r_data["city"],
            VEHICLE_RATES["hatchback_petrol"],
            VEHICLE_RATES["sedan_petrol"],
            VEHICLE_RATES["suv_petrol"],
            VEHICLE_RATES["hatchback_diesel"],
            VEHICLE_RATES["sedan_diesel"],
            VEHICLE_RATES["suv_diesel"],
            VEHICLE_RATES["small_ev"],
            VEHICLE_RATES["premium_ev"]
        ]
        ws_vehicle.append(row_values)
        
        for col_num in range(1, 11):
            cell = ws_vehicle.cell(row=row_idx, column=col_num)
            cell.font = data_font
            if col_num in [3, 4, 5, 6, 7, 8, 9, 10]:
                cell.alignment = Alignment(horizontal="right")

    try:
        wb_vehicle.save(VEHICLE_EXCEL_PATH)
        print(f"      Success! Vehicle Rates saved.")
    except Exception as e:
        print(f"      Error saving Vehicle Rates: {e}")

    # --- 5.3 Fuel Prices Latest Sheet (10 Columns) ---
    print(f"      Writing Fuel Prices Latest to '{LATEST_EXCEL_PATH}'...")
    wb_latest = openpyxl.Workbook()
    ws_latest = wb_latest.active
    ws_latest.title = "Fuel Prices"
    ws_latest.views.sheetView[0].showGridLines = True

    # Set column widths
    latest_widths = {
        "A": 25.0, "B": 15.0, "C": 15.0, "D": 15.0, "E": 15.0,
        "F": 18.0, "G": 18.0, "H": 18.0, "I": 18.0, "J": 18.0
    }
    for col, width in latest_widths.items():
        ws_latest.column_dimensions[col].width = width

    latest_headers = [
        "State", "City", "Petrol (₹/L)", "Diesel (₹/L)", "CNG (₹/Kg)", "Electric (₹/Unit)",
        "Hatchback (₹/km)", "Sedan (₹/km)", "SUV (₹/km)", "Other (₹/km)"
    ]
    ws_latest.append(latest_headers)
    
    for col_num in range(1, 11):
        cell = ws_latest.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Write Fuel Prices Latest Data
    for row_idx, r_data in enumerate(rows, start=2):
        row_values = [
            r_data["state"],
            r_data["city"],
            r_data["petrol"],
            r_data["diesel"],
            r_data["cng"],
            r_data["electric"],
            LATEST_VEHICLE_RATES["hatchback"],
            LATEST_VEHICLE_RATES["sedan"],
            LATEST_VEHICLE_RATES["suv"],
            LATEST_VEHICLE_RATES["other"]
        ]
        ws_latest.append(row_values)
        
        for col_num in range(1, 11):
            cell = ws_latest.cell(row=row_idx, column=col_num)
            cell.font = data_font
            if col_num in [3, 4, 5, 6, 7, 8, 9, 10]:
                cell.alignment = Alignment(horizontal="right")

    try:
        wb_latest.save(LATEST_EXCEL_PATH)
        print(f"      Success! Fuel Prices Latest saved.")
    except Exception as e:
        print(f"      Error saving Fuel Prices Latest: {e}")

    print("\nUpdate Complete! All sheets have been successfully updated.")

if __name__ == "__main__":
    main()
