# price_tracker_api.py
import requests
from amadeus import Client, ResponseError
import pandas as pd
from datetime import datetime, timedelta
import time

# -----------------------------
# CONFIG - update these
# -----------------------------
API_KEY = "43kJQCxAB9yMm4fGv8Kb7J4PWfC190J8"
API_SECRET = "MHHaCT9bKFSCtNl5"

EXCEL_PATH = r"C:\Flight_Price_Tracker\Indigo_VTZ_DEL_Price_Tracker.xlsx"
SHEET_NAME = "Price_Tracker"

ORIGIN = "VTZ"
DEST = "DEL"
DEPARTURE_DATE = "2026-03-26"   # flight date we're tracking
TARGET_CARRIER = "AI"           # Air India
TARGET_DEPARTURE_TIME = "21:25" # hh:mm (local)
TIME_TOLERANCE_MIN = 10         # ±10 minutes tolerance

# Exchange-rate service (free)
FX_API = "https://api.exchangerate.host/latest"

# -----------------------------
# Helper: convert price to INR if needed
# -----------------------------
def convert_to_inr(amount: float, currency: str) -> float:
    currency = currency.upper()
    if currency == "INR":
        return float(amount)

    url = f"https://open.er-api.com/v6/latest/{currency}"
    r = requests.get(url, timeout=10)
    r.raise_for_status()
    data = r.json()

    if data.get("result") != "success":
        raise RuntimeError("FX API failed")

    rate = data["rates"].get("INR")
    if not rate:
        raise RuntimeError("INR rate not found")

    return float(amount) * float(rate)

# -----------------------------
# Amadeus client
# -----------------------------
amadeus = Client(client_id=API_KEY, client_secret=API_SECRET)

def find_target_offer():
    try:
        resp = amadeus.shopping.flight_offers_search.get(
            originLocationCode=ORIGIN,
            destinationLocationCode=DEST,
            departureDate=DEPARTURE_DATE,
            adults=1,
            max=50  # fetch more offers to increase chance of match
        )
    except ResponseError as e:
        raise RuntimeError(f"Amadeus API error: {e}")

    offers = resp.data
    if not offers:
        return None

    # Normalize target departure as datetime
    # We'll accept offers whose first segment departure is within tolerance
    target_dt = None
    try:
        # Use today's timezone-agnostic parse for the date+time string
        target_dt = datetime.fromisoformat(DEPARTURE_DATE + "T" + TARGET_DEPARTURE_TIME + ":00")
    except Exception:
        # fallback naive parsing
        hh, mm = map(int, TARGET_DEPARTURE_TIME.split(":"))
        target_dt = datetime.strptime(DEPARTURE_DATE, "%Y-%m-%d").replace(hour=hh, minute=mm)

    for offer in offers:
        try:
            itinerary = offer["itineraries"][0]
            segment = itinerary["segments"][0]
            carrier = segment["carrierCode"]
            dep_at = segment["departure"]["at"]  # e.g. "2026-03-26T21:25:00"
            dep_dt = datetime.fromisoformat(dep_at)
            # check carrier and time tolerance
            time_diff = abs((dep_dt - target_dt).total_seconds()) / 60.0
            if carrier == TARGET_CARRIER and time_diff <= TIME_TOLERANCE_MIN:
                # Found matching offer
                price_total = offer["price"]["total"]  # string
                currency = offer["price"]["currency"]
                return {"price": float(price_total), "currency": currency, "carrier": carrier, "dep_at": dep_at}
        except Exception:
            continue
    return None

# -----------------------------
# TIME SLOT LOGIC (maps run time -> column)
# -----------------------------
def get_time_slot_column(now: datetime):
    h = now.hour
    if 0 <= h < 6:
        return "12 AM"
    elif 6 <= h < 12:
        return "6 AM"
    elif 12 <= h < 18:
        return "12 PM"
    else:
        return "6 PM"

# -----------------------------
# Main
# -----------------------------
def main():
    print(f"Running API tracker for {ORIGIN}->{DEST} on {DEPARTURE_DATE}, target carrier {TARGET_CARRIER} dep {TARGET_DEPARTURE_TIME}")
    result = find_target_offer()
    if not result:
        print("No matching offer found from Amadeus API.")
        return

    raw_price = result["price"]
    currency = result["currency"]
    print(f"Offer found: {raw_price} {currency} (dep {result['dep_at']})")

    try:
        price_inr = convert_to_inr(raw_price, currency)
    except Exception as e:
        print("Exchange rate error:", e)
        return

    price_inr_rounded = int(round(price_inr))
    print(f"Converted price: INR {price_inr_rounded}")

    # Write to Excel (same logic as before)
    now = datetime.now()
    date_str = now.strftime("%d-%b-%y")
    time_col = get_time_slot_column(now)
    print(f"Will write to Excel row for {date_str}, column '{time_col}'")

    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.strftime("%d-%b-%y")

    if date_str not in df["Date"].values:
        print("Today's date not found in Excel. No write performed.")
        return

    df.loc[df["Date"] == date_str, time_col] = price_inr_rounded

    with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name=SHEET_NAME, index=False)

    print("Excel updated successfully.")

if __name__ == "__main__":
    main()