#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Journey Time Tool (Google Maps Routes API) + Static Route Images + Polyline & GeoJSON

- Reads 'coordinates.xlsx' with columns:
    Name, OX, OY, DX, DY, Preferred_Date, Preferred_Time
- Cleans the Excel: trims strings, converts blanks/NA to NaN, coerces coords to numeric,
  drops rows with missing/invalid coords, optionally drops duplicates.
- Queries Google Routes API for multiple modes (driving/transit/walking/bicycling),
  includes alternate routes (optionally), and can restrict to primary route only.
- Saves a static PNG image for each route using Google Maps Static API
  (overview polyline + markers for origin/destination).
- NEW (Option 1): Saves encoded overview polyline in the Excel output (column "Polyline").
- NEW (Option 3): Optionally writes per-route GeoJSON LineString files decoded from polyline.
- Writes tidy results to 'results_<timestamp>.xlsx'.
- Reads Google API key from 'key.txt' (single line).
- Uses robust TLS (certifi bundle; honors REQUESTS_CA_BUNDLE/SSL_CERT_FILE for corp CA).

Author: Varun Mangla (with M365 Copilot)
"""

import os
import sys
import time
import json
import pathlib
import datetime as dt

from dateutil import tz
import pandas as pd
import requests
import certifi

# ---------------------- Configuration defaults ----------------------
DEFAULT_EXCEL = "coordinates.xlsx"
DEFAULT_TIMEZONE = "Europe/London"
DEFAULT_MODES = ["driving"] # ["driving", "transit", "walking", "bicycling"]
DEFAULT_INCLUDE_ALTERNATIVES = True
DEFAULT_ONLY_PRIMARY = True          # default to primary route only
DEFAULT_TRAFFIC_MODEL = "BEST_GUESS" # BEST_GUESS | PESSIMISTIC | OPTIMISTIC
DEFAULT_AVOID = []                   # e.g. ["TOLLS","HIGHWAYS","FERRIES"]
DEFAULT_UNITS = "METRIC"
PER_REQUEST_SLEEP_SEC = 0.2

# Static Maps configuration
SAVE_ROUTE_IMAGES_DEFAULT = True
STATIC_MAP_SIZE = "640x640"            # max 640x640 without premium
STATIC_MAP_MAPTYPE = "roadmap"         # roadmap | satellite | hybrid | terrain
STATIC_MAP_SCALE = 2                   # 1 or 2 (2 = high-DPI)
STATIC_MAP_LINE_COLOR = "0x1a73e8ff"   # ARGB hex (AARRGGBB)
STATIC_MAP_LINE_WEIGHT = 6             # pixels
STATIC_MAP_ORIGIN_COLOR = "green"
STATIC_MAP_DEST_COLOR = "red"

# GeoJSON export configuration
SAVE_GEOJSON_DEFAULT = True            # toggle via prompt

ROUTES_ENDPOINT = "https://routes.googleapis.com/directions/v2:computeRoutes"

REQUIRED_COLS = ["Name", "OX", "OY", "DX", "DY", "Preferred_Date", "Preferred_Time"]
DEDUPE_COLS = ["OX", "OY", "DX", "DY", "Preferred_Date", "Preferred_Time"]

# ---------------------- Utilities ----------------------
def load_api_key_from_file():
    here = pathlib.Path(__file__).resolve().parent
    key_path = here / "key.txt"
    if not key_path.exists():
        raise FileNotFoundError("key.txt not found. Create key.txt with your API key on a single line.")
    key = key_path.read_text(encoding="utf-8").strip()
    if not key:
        raise ValueError("key.txt is empty. Paste your API key on a single line.")
    return key

def prompt_yes_no(msg, default=True):
    suffix = " [Y/n]:" if default else " [y/N]:"
    try:
        ans = input(msg + suffix + " ").strip().lower()
    except EOFError:
        return default
    if ans == "":
        return default
    return ans in ("y", "yes")

def parse_csv_like_list(s):
    if not s:
        return []
    return [x.strip() for x in s.split(",") if x.strip()]

def to_rfc3339(date_str, time_str, tz_name):
    zone = tz.gettz(tz_name)
    now = dt.datetime.now(zone)
    if (pd.isna(date_str) or str(date_str).strip() == "") and (pd.isna(time_str) or str(time_str).strip() == ""):
        dt_local = now
    else:
        # Date
        if isinstance(date_str, dt.date) and not isinstance(date_str, dt.datetime):
            date_part = date_str
        else:
            date_part = pd.to_datetime(str(date_str)).date()
        # Time
        if isinstance(time_str, dt.time):
            time_part = time_str
        elif pd.isna(time_str) or str(time_str).strip() == "":
            time_part = dt.time(9, 0)
        else:
            time_part = pd.to_datetime(str(time_str)).time()
        dt_local = dt.datetime.combine(date_part, time_part).replace(tzinfo=zone)
    return dt_local.isoformat()

def build_request_body(origin_lon, origin_lat, dest_lon, dest_lat,
                       mode, departure_time_rfc3339, include_alts,
                       traffic_model, avoid_list, units):
    body = {
        "origin": {"location": {"latLng": {"latitude": float(origin_lat), "longitude": float(origin_lon)}}},
        "destination": {"location": {"latLng": {"latitude": float(dest_lat), "longitude": float(dest_lon)}}},
        "computeAlternativeRoutes": bool(include_alts),
        "units": units,
        "languageCode": "en",
        # Keep overview polyline short for Static Maps URLs and easy storage
        "polylineQuality": "OVERVIEW",             # OVERVIEW | HIGH_QUALITY
        "polylineEncoding": "ENCODED_POLYLINE"     # encoded polyline string
    }
    m = mode.upper()
    if m == "DRIVING":
        body["travelMode"] = "DRIVE"
        body["routingPreference"] = "TRAFFIC_AWARE_OPTIMAL"
        body["departureTime"] = departure_time_rfc3339
        body["trafficModel"] = traffic_model
        if avoid_list:
            body["routeModifiers"] = {
                "avoidTolls": ("TOLLS" in avoid_list),
                "avoidHighways": ("HIGHWAYS" in avoid_list),
                "avoidFerries": ("FERRIES" in avoid_list),
            }
    elif m == "WALKING":
        body["travelMode"] = "WALK"
        body["departureTime"] = departure_time_rfc3339
    elif m == "BICYCLING":
        body["travelMode"] = "BICYCLE"
        body["departureTime"] = departure_time_rfc3339
    elif m == "TRANSIT":
        body["travelMode"] = "TRANSIT"
        body["departureTime"] = departure_time_rfc3339
    else:
        raise ValueError(f"Unsupported mode: {mode}")
    return body

def query_routes(api_key, body, use_star_fieldmask=True):
    headers = {
        "X-Goog-Api-Key": api_key,
        "X-Goog-FieldMask": "*" if use_star_fieldmask else (
            "routes.distanceMeters,routes.duration,routes.staticDuration,"
            "routes.warnings,routes.description,routes.routeLabels,"
            "routes.legs.distanceMeters,routes.legs.duration,"
            "routes.polyline.encodedPolyline"
        ),
        "Content-Type": "application/json",
    }
    # TLS verification: corporate CA if provided; else certifi bundle
    custom_ca = os.environ.get("REQUESTS_CA_BUNDLE") or os.environ.get("SSL_CERT_FILE")
    verify_path = custom_ca if custom_ca else certifi.where()

    resp = requests.post(ROUTES_ENDPOINT, headers=headers, json=body, timeout=30, verify=verify_path)
    if resp.status_code != 200:
        try:
            err = resp.json()
        except Exception:
            err = resp.text
        raise RuntimeError(f"Routes API error {resp.status_code}: {err}")
    return resp.json()

def meters_to_km(m): 
    return float(m) / 1000.0 if m is not None else None

def duration_to_minutes(duration_str):
    if not duration_str:
        return None
    if duration_str.endswith("s"):
        seconds = float(duration_str[:-1])
        return seconds / 60.0
    return None

# ---------------------- Polyline decoder (pure Python) ----------------------
def decode_encoded_polyline(encoded):
    """
    Decodes a polyline that has been encoded using Google's polyline algorithm.
    Returns list of (lat, lon) tuples.
    """
    if not encoded:
        return []

    coords = []
    index = 0
    lat = 0
    lon = 0
    length = len(encoded)

    while index < length:
        # Decode latitude
        shift = 0
        result = 0
        while True:
            if index >= length:
                break
            b = ord(encoded[index]) - 63
            index += 1
            result |= (b & 0x1F) << shift
            shift += 5
            if b < 0x20:
                break
        dlat = ~(result >> 1) if (result & 1) else (result >> 1)
        lat += dlat

        # Decode longitude
        shift = 0
        result = 0
        while True:
            if index >= length:
                break
            b = ord(encoded[index]) - 63
            index += 1
            result |= (b & 0x1F) << shift
            shift += 5
            if b < 0x20:
                break
        dlon = ~(result >> 1) if (result & 1) else (result >> 1)
        lon += dlon

        coords.append((lat / 1e5, lon / 1e5))
    return coords

# ---------------------- Static Maps helpers ----------------------
def build_static_map_url(api_key, encoded_polyline, origin_lat, origin_lon, dest_lat, dest_lon):
    """
    Builds a Google Maps Static API URL with the route polyline and origin/destination markers.
    If no center/zoom are specified, Static Maps auto-fits to visible features (markers/paths).
    """
    import urllib.parse as up

    if not encoded_polyline:
        raise ValueError("Encoded polyline is empty.")

    base = "https://maps.googleapis.com/maps/api/staticmap"

    # Static parameters
    params = {
        "size": STATIC_MAP_SIZE,
        "scale": str(STATIC_MAP_SCALE),
        "maptype": STATIC_MAP_MAPTYPE,
        "key": api_key
    }

    # Path styling + encoded polyline
    # Example: path=weight:6|color:0x1a73e8ff|enc:encodedString
    path_style = f"weight:{STATIC_MAP_LINE_WEIGHT}|color:{STATIC_MAP_LINE_COLOR}|enc:{encoded_polyline}"

    # Markers
    origin_marker = f"color:{STATIC_MAP_ORIGIN_COLOR}|label:O|{origin_lat},{origin_lon}"
    dest_marker   = f"color:{STATIC_MAP_DEST_COLOR}|label:D|{dest_lat},{dest_lon}"

    # Construct query with repeated params (markers, path)
    q = []
    for k, v in params.items():
        q.append((k, v))
    q.append(("markers", origin_marker))
    q.append(("markers", dest_marker))
    q.append(("path", path_style))

    # Encode: keep ':', ',', '|' unescaped for Static Maps semantics
    query = "&".join([f"{up.quote(k)}={up.quote(v, safe=':,|')}" for k, v in q])
    return f"{base}?{query}"

def save_route_image(api_key, encoded_polyline, origin_lat, origin_lon, dest_lat, dest_lon, out_png, verify_path):
    """
    Downloads the static map image and saves it to out_png.
    """
    if not encoded_polyline:
        raise ValueError("No encoded polyline found for route.")

    url = build_static_map_url(api_key, encoded_polyline, origin_lat, origin_lon, dest_lat, dest_lon)
    resp = requests.get(url, timeout=30, verify=verify_path)
    if resp.status_code != 200 or not resp.content:
        try:
            err_text = resp.text[:500]
        except Exception:
            err_text = f"status={resp.status_code}"
        raise RuntimeError(f"Static Maps API error fetching image: {err_text}")

    with open(out_png, "wb") as f:
        f.write(resp.content)
    return out_png

# ---------------------- Excel cleaning (no applymap) ----------------------
def clean_input_dataframe(df: pd.DataFrame,
                          drop_duplicates: bool = True,
                          verbose: bool = True) -> pd.DataFrame:
    """
    Cleans the input dataframe WITHOUT using DataFrame.applymap (for max compatibility).
      - Trims whitespace in object (string) columns
      - Normalizes common blank tokens to NaN in object columns
      - Coerces OX/OY/DX/DY to numeric, dropping rows with invalid coords
      - Drops rows with blank Name
      - Optionally drops duplicate OD+datetime rows
    """
    df = df.copy()

    # 1) Trim whitespace in all object (string) columns
    obj_cols = df.select_dtypes(include=["object"]).columns.tolist()
    for col in obj_cols:
        df[col] = df[col].astype(str).str.strip()

    # 2) Normalize common "blank-like" tokens to NaN, only for object columns
    blank_tokens = {"", "na", "n/a", "null", "none", "-", "--"}
    for col in obj_cols:
        df[col] = df[col].apply(
            lambda x: pd.NA if isinstance(x, str) and x.strip().lower() in blank_tokens else x
        )

    # 3) Ensure required columns exist
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing expected columns: {missing}")

    # 4) Drop rows that are missing any coordinates
    before = len(df)
    df = df.dropna(subset=["OX", "OY", "DX", "DY"], how="any")
    after = len(df)
    if verbose and after < before:
        print(f"Removed {before - after} row(s) with missing coordinates.")

    # 5) Coerce coordinates to numeric, drop invalids
    for col in ["OX", "OY", "DX", "DY"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    before = len(df)
    df = df.dropna(subset=["OX", "OY", "DX", "DY"], how="any")
    after = len(df)
    if verbose and after < before:
        print(f"Removed {before - after} row(s) with non-numeric coordinates.")

    # 6) Ensure Name is non-blank
    df["Name"] = df["Name"].astype(str).str.strip()
    before = len(df)
    df = df[df["Name"].notna() & (df["Name"] != "")]
    after = len(df)
    if verbose and after < before:
        print(f"Removed {before - after} row(s) with blank Name.")

    # 7) Optionally drop duplicates (OD + date/time)
    if drop_duplicates:
        existing_cols = [c for c in DEDUPE_COLS if c in df.columns]
        before = len(df)
        df = df.drop_duplicates(subset=existing_cols, keep="first")
        after = len(df)
        if verbose and after < before:
            print(f"Removed {before - after} duplicate row(s) based on {existing_cols}.")

    return df

# ---------------------- Main ----------------------
def main():
    print("\n=== Journey Time Tool (Google Routes API) + Static Images + Polyline/GeoJSON ===\n")

    # API key
    try:
        api_key = load_api_key_from_file()
        print("Using API key from key.txt")
    except Exception as e:
        print(f"[API key error] {e}")
        sys.exit(1)

    # Inputs / prompts
    try:
        excel_name = input(f"Excel file name [{DEFAULT_EXCEL}]: ").strip() or DEFAULT_EXCEL
    except EOFError:
        excel_name = DEFAULT_EXCEL
    try:
        lonlat = prompt_yes_no("Are OX/OY & DX/DY given as Longitude,Latitude (X=lon,Y=lat)?", True)
    except EOFError:
        lonlat = True
    try:
        tz_name = input(f"Timezone for interpreting dates/times [{DEFAULT_TIMEZONE}]: ").strip() or DEFAULT_TIMEZONE
    except EOFError:
        tz_name = DEFAULT_TIMEZONE
    try:
        modes_in = input(f"Modes (comma-separated) [{','.join(DEFAULT_MODES)}]: ").strip()
    except EOFError:
        modes_in = ""
    modes = parse_csv_like_list(modes_in) or DEFAULT_MODES
    try:
        include_alts = prompt_yes_no("Include alternative routes (where available)?", DEFAULT_INCLUDE_ALTERNATIVES)
    except EOFError:
        include_alts = DEFAULT_INCLUDE_ALTERNATIVES
    try:
        only_primary = prompt_yes_no("Only return the primary route (ignore alternates)?", DEFAULT_ONLY_PRIMARY)
    except EOFError:
        only_primary = DEFAULT_ONLY_PRIMARY
    try:
        traffic_model_in = input(
            f"Traffic model for driving [BEST_GUESS | PESSIMISTIC | OPTIMISTIC] [{DEFAULT_TRAFFIC_MODEL}]: "
        ).strip().upper() or DEFAULT_TRAFFIC_MODEL
    except EOFError:
        traffic_model_in = DEFAULT_TRAFFIC_MODEL
    try:
        avoids_in = input("Avoid (comma-separated from TOLLS,HIGHWAYS,FERRIES) [none]: ").strip()
    except EOFError:
        avoids_in = ""
    avoid_list = [x.upper() for x in parse_csv_like_list(avoids_in)]
    try:
        units_in = input(f"Units [METRIC | IMPERIAL] [{DEFAULT_UNITS}]: ").strip().upper() or DEFAULT_UNITS
    except EOFError:
        units_in = DEFAULT_UNITS
    try:
        save_clean_copy = prompt_yes_no("Save a cleaned copy of the Excel (coordinates_cleaned.xlsx)?", True)
    except EOFError:
        save_clean_copy = True
    try:
        save_images = prompt_yes_no("Save static route images (PNG)?", SAVE_ROUTE_IMAGES_DEFAULT)
    except EOFError:
        save_images = SAVE_ROUTE_IMAGES_DEFAULT
    try:
        save_geojson = prompt_yes_no("Also export per-route GeoJSON LineString files?", SAVE_GEOJSON_DEFAULT)
    except EOFError:
        save_geojson = SAVE_GEOJSON_DEFAULT

    # Read Excel
    try:
        df_raw = pd.read_excel(excel_name, engine="openpyxl")
    except FileNotFoundError:
        print(f"Could not find '{excel_name}'. Place it in the same folder and try again.")
        sys.exit(1)
    except Exception as ex:
        print(f"Failed to read '{excel_name}': {ex}")
        sys.exit(1)

    # Clean Excel (removes blank values, invalid coords, duplicates)
    try:
        df = clean_input_dataframe(df_raw, drop_duplicates=True, verbose=True)
    except Exception as ex:
        print(f"Failed during Excel cleaning: {ex}")
        sys.exit(1)

    # Optionally write the cleaned file for review
    if save_clean_copy:
        cleaned_name = "coordinates_cleaned.xlsx"
        try:
            df.to_excel(cleaned_name, index=False, engine="openpyxl")
            print(f"Saved cleaned input to '{cleaned_name}'.")
        except Exception as ex:
            print(f"Warning: could not write cleaned Excel ({ex}).")

    # Early exit if no rows remain
    if df.empty:
        print("No valid rows left after cleaning. Please review your Excel.")
        sys.exit(0)

    expected_routes_per_input = 1 if only_primary else "1+ (depends on alternates)"
    print(f"\nInput rows after cleaning: {len(df)}")
    print(f"Selected modes: {modes}")
    print(f"Only primary route: {only_primary} | Include alternatives flag: {include_alts}")
    print(f"Expected rows per input: {expected_routes_per_input} per selected mode")
    print(f"Save route images: {save_images}")
    print(f"Export GeoJSON: {save_geojson}\n")

    # TLS verify path for GET (Static Maps)
    custom_ca = os.environ.get("REQUESTS_CA_BUNDLE") or os.environ.get("SSL_CERT_FILE")
    verify_path = custom_ca if custom_ca else certifi.where()

    # Process
    rows_out = []
    for idx, row in df.iterrows():
        name = str(row["Name"])
        OX, OY, DX, DY = row["OX"], row["OY"], row["DX"], row["DY"]

        if lonlat:
            o_lon, o_lat = OX, OY
            d_lon, d_lat = DX, DY
        else:
            o_lon, o_lat = OY, OX
            d_lon, d_lat = DY, DX

        dep_time_rfc3339 = to_rfc3339(row["Preferred_Date"], row["Preferred_Time"], tz_name)

        for mode in modes:
            try:
                body = build_request_body(
                    o_lon, o_lat, d_lon, d_lat,
                    mode, dep_time_rfc3339, include_alts,
                    traffic_model_in, avoid_list, units_in
                )
                data = query_routes(api_key, body, use_star_fieldmask=True)
                routes = data.get("routes", [])

                if not routes:
                    rows_out.append({
                        "Name": name, "Mode": mode, "RouteRank": None,
                        "Distance_km": None, "Duration_min": None, "Static_Min": None,
                        "DepartureTime": dep_time_rfc3339,
                        "Avoids": ",".join(avoid_list) if avoid_list else "",
                        "ImagePath": None,
                        "Polyline": None,
                        "GeoJSONPath": None,
                        "Notes": "No route returned"
                    })
                    continue

                # collapse to primary only if requested
                if only_primary and len(routes) > 1:
                    routes = [routes[0]]

                for r_idx, r in enumerate(routes, start=1):
                    dist_km = meters_to_km(r.get("distanceMeters"))
                    dur_min = duration_to_minutes(r.get("duration"))
                    static_min = duration_to_minutes(r.get("staticDuration"))
                    notes = ""
                    if r.get("warnings"):
                        notes = "; ".join(r.get("warnings", []))

                    # Polyline (encoded string, overview)
                    poly = r.get("polyline") or {}
                    encoded = poly.get("encodedPolyline")

                    # Try to save a route image (optional)
                    img_path = None
                    try:
                        if save_images and encoded:
                            # File name: map_<Name>_<mode>_<rank>.png (safe)
                            safe_name = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in name)[:50]
                            img_path = f"map_{safe_name}_{mode}_{r_idx}.png"
                            save_route_image(
                                api_key=api_key,
                                encoded_polyline=encoded,
                                origin_lat=o_lat, origin_lon=o_lon,
                                dest_lat=d_lat, dest_lon=d_lon,
                                out_png=img_path,
                                verify_path=verify_path
                            )
                    except Exception as img_ex:
                        img_path = None
                        if notes:
                            notes += " | "
                        notes += f"IMG_ERR: {img_ex}"

                    # GeoJSON export (optional)
                    geojson_path = None
                    try:
                        if save_geojson and encoded:
                            coords_latlon = decode_encoded_polyline(encoded)  # [(lat, lon), ...]
                            # Convert to [lon, lat] order for GeoJSON
                            line_coords = [[lon, lat] for (lat, lon) in coords_latlon]

                            # Build feature
                            feature = {
                                "type": "Feature",
                                "geometry": {"type": "LineString", "coordinates": line_coords},
                                "properties": {
                                    "Name": name,
                                    "Mode": mode,
                                    "RouteRank": r_idx,
                                    "DepartureTime": dep_time_rfc3339,
                                    "Distance_km": round(dist_km, 3) if dist_km is not None else None,
                                    "Duration_min": round(dur_min, 1) if dur_min is not None else None,
                                    "Static_Min": round(static_min, 1) if static_min is not None else None,
                                    "Avoids": ",".join(avoid_list) if avoid_list else "",
                                }
                            }

                            safe_name = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in name)[:50]
                            geojson_path = f"route_{safe_name}_{mode}_{r_idx}.geojson"
                            with open(geojson_path, "w", encoding="utf-8") as f:
                                json.dump(feature, f, ensure_ascii=False)
                    except Exception as gj_ex:
                        geojson_path = None
                        if notes:
                            notes += " | "
                        notes += f"GEOJSON_ERR: {gj_ex}"

                    rows_out.append({
                        "Name": name,
                        "Mode": mode,
                        "RouteRank": r_idx,  # 1=primary, >1 alternates
                        "Distance_km": round(dist_km, 3) if dist_km is not None else None,
                        "Duration_min": round(dur_min, 1) if dur_min is not None else None,
                        "Static_Min": round(static_min, 1) if static_min is not None else None,
                        "DepartureTime": dep_time_rfc3339,
                        "Avoids": ",".join(avoid_list) if avoid_list else "",
                        "ImagePath": img_path,
                        "Polyline": encoded,          # <-- Option 1 (encoded overview polyline)
                        "GeoJSONPath": geojson_path,  # <-- Option 3 (per-route GeoJSON file path)
                        "Notes": notes
                    })

                time.sleep(PER_REQUEST_SLEEP_SEC)

            except Exception as ex:
                rows_out.append({
                    "Name": name, "Mode": mode, "RouteRank": None,
                    "Distance_km": None, "Duration_min": None, "Static_Min": None,
                    "DepartureTime": dep_time_rfc3339,
                    "Avoids": ",".join(avoid_list) if avoid_list else "",
                    "ImagePath": None,
                    "Polyline": None,
                    "GeoJSONPath": None,
                    "Notes": f"ERROR: {ex}"
                })

    # Output
    out_df = pd.DataFrame(rows_out)
    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_name = f"results_{ts}.xlsx"
    try:
        out_df.to_excel(out_name, index=False, engine="openpyxl")
    except Exception as ex:
        print(f"Failed to write output Excel: {ex}")
        sys.exit(1)

    print(f"\nDone. Results saved to: {out_name}")
    print("Columns: Name, Mode, RouteRank (1=primary), Distance_km, Duration_min, Static_Min, DepartureTime, Avoids, ImagePath, Polyline, GeoJSONPath, Notes")

if __name__ == "__main__":
    main()