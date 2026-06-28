import pandas as pd
import requests
import time
import json
import os

INPUT_FILE = "coordinates.xlsx"
OUTPUT_FILE = "coordinates_with_names.xlsx"
KEY_FILE = "key.txt"

GEOCODE_API = "https://maps.googleapis.com/maps/api/geocode/json"


def load_api_key():
    if not os.path.exists(KEY_FILE):
        raise FileNotFoundError("key.txt not found! Place your Google API key inside it.")
    with open(KEY_FILE, "r") as f:
        return f.read().strip()


def reverse_geocode(lat, lon, api_key):
    url = f"{GEOCODE_API}?latlng={lat},{lon}&key={api_key}"
    r = requests.get(url)
    data = r.json()

    if data.get("status") != "OK":
        return None

    return data["results"][0]["formatted_address"]


def main():
    api_key = load_api_key()
    df = pd.read_excel(INPUT_FILE)

    # Prepare output columns
    df["Origin_Name"] = None
    df["Destination_Name"] = None
    df["RowStatus"] = None

    for i, row in df.iterrows():

        try:
            # Origin
            ox, oy = row["OX"], row["OY"]
            origin_name = reverse_geocode(oy, ox, api_key)
            df.at[i, "Origin_Name"] = origin_name

            # Destination
            dx, dy = row["DX"], row["DY"]
            dest_name = reverse_geocode(dy, dx, api_key)
            df.at[i, "Destination_Name"] = dest_name

            df.at[i, "RowStatus"] = "OK"

        except Exception as e:
            df.at[i, "RowStatus"] = f"Error: {e}"

        # small pause to avoid rate limits
        time.sleep(0.1)

    df.to_excel(OUTPUT_FILE, index=False)
    print(f"Done! Output saved to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()