import time
import urllib.parse
import requests
import pandas as pd
from datetime import datetime, timedelta

COUNCIL_TARGETS = [
    ("Norfolk & Norwich (NR)", "Norwich"),
    ("Norfolk & Norwich (NR)", "Broadland"),
    ("Norfolk & Norwich (NR)", "South Norfolk"),
    ("Norfolk & Norwich (NR)", "North Norfolk"),
    ("Norfolk & Norwich (NR)", "Breckland"),
    ("Suffolk & Ipswich (IP / CO)", "Ipswich"),
    ("Suffolk & Ipswich (IP / CO)", "East Suffolk"),
    ("Suffolk & Ipswich (IP / CO)", "Mid Suffolk"),
    ("Suffolk & Ipswich (IP / CO)", "Babergh"),
    ("Suffolk & Ipswich (IP / CO)", "West Suffolk"),
    ("Cambridgeshire & Peterborough (CB / PE)", "Cambridge"),
    ("Cambridgeshire & Peterborough (CB / PE)", "South Cambridgeshire"),
    ("Cambridgeshire & Peterborough (CB / PE)", "Huntingdonshire"),
    ("Cambridgeshire & Peterborough (CB / PE)", "Fenland"),
    ("Cambridgeshire & Peterborough (CB / PE)", "Peterborough"),
    ("Essex — Chelmsford & Mid-Essex (CM)", "Chelmsford"),
    ("Essex — Chelmsford & Mid-Essex (CM)", "Braintree"),
    ("Essex — Chelmsford & Mid-Essex (CM)", "Brentwood"),
    ("Essex — Chelmsford & Mid-Essex (CM)", "Uttlesford"),
    ("Essex — Colchester & Tendring (CO)", "Colchester"),
    ("Essex — Colchester & Tendring (CO)", "Tendring"),
    ("Essex — Colchester & Tendring (CO)", "Basildon"),
    ("Hertfordshire — St Albans & Mid-Herts (AL / SG)", "St Albans"),
    ("Hertfordshire — St Albans & Mid-Herts (AL / SG)", "Dacorum"),
    ("Hertfordshire — St Albans & Mid-Herts (AL / SG)", "North Hertfordshire"),
    ("Bedfordshire & Milton Keynes (LU / MK)", "Bedford"),
    ("Bedfordshire & Milton Keynes (LU / MK)", "Milton Keynes"),
    ("Greater London — South West & Surrey Border (SW / TW / KT)", "Wandsworth"),
    ("Greater London — South West & Surrey Border (SW / TW / KT)", "Richmond"),
    ("Greater London — South West & Surrey Border (SW / TW / KT)", "Croydon"),
    ("Greater London — South East & Kent Border (SE / BR / CR)", "Bromley"),
    ("Greater London — South East & Kent Border (SE / BR / CR)", "Southwark"),
    ("Greater London — South East & Kent Border (SE / BR / CR)", "Lambeth"),
    ("Greater London — North & West (N / NW / HA / UB)", "Barnet"),
    ("Greater London — North & West (N / NW / HA / UB)", "Hillingdon"),
    ("Greater London — North & West (N / NW / HA / UB)", "Ealing"),
    ("Greater London — East & Essex Border (E / IG / RM)", "Redbridge"),
    ("Greater London — East & Essex Border (E / IG / RM)", "Havering"),
    ("Greater London — East & Essex Border (E / IG / RM)", "Hackney"),
    ("Surrey — Guildford & Woking (GU / KT)", "Guildford"),
    ("Surrey — Guildford & Woking (GU / KT)", "Woking"),
    ("Surrey — Guildford & Woking (GU / KT)", "Waverley"),
    ("Kent — Maidstone & Mid-Kent (ME / TN)", "Maidstone"),
    ("Kent — Maidstone & Mid-Kent (ME / TN)", "Sevenoaks"),
    ("Kent — Canterbury & East Kent (CT)", "Canterbury"),
    ("Kent — Canterbury & East Kent (CT)", "Ashford"),
    ("Sussex — Brighton & Mid-Sussex (BN / RH)", "Brighton"),
    ("Sussex — Brighton & Mid-Sussex (BN / RH)", "Horsham"),
    ("Hampshire — Southampton & Winchester (SO)", "Southampton"),
    ("Hampshire — Southampton & Winchester (SO)", "Winchester"),
    ("Dorset — Bournemouth & Poole (BH)", "Dorset"),
    ("Berkshire — Reading & Wokingham (RG)", "Reading"),
    ("Berkshire — Reading & Wokingham (RG)", "Wokingham"),
    ("Oxfordshire — Oxford & Cherwell (OX)", "Oxford"),
    ("Oxfordshire — Oxford & Cherwell (OX)", "Cherwell"),
    ("Bristol & Bath (BS / BA)", "Bristol"),
    ("Gloucestershire — Cheltenham & Gloucester (GL)", "Cheltenham"),
    ("Gloucestershire — Cheltenham & Gloucester (GL)", "Stroud"),
    ("Devon — Exeter & South Devon (EX / TQ)", "Exeter"),
    ("Devon — Exeter & South Devon (EX / TQ)", "East Devon"),
    ("West Midlands — Birmingham & Solihull (B)", "Birmingham"),
    ("West Midlands — Birmingham & Solihull (B)", "Solihull"),
    ("East Midlands — Nottingham & Derby (NG / DE)", "Nottingham"),
    ("East Midlands — Nottingham & Derby (NG / DE)", "Derby"),
    ("East Midlands — Leicester (LE)", "Leicester"),
    ("North West — Greater Manchester (M / SK / WA)", "Manchester"),
    ("North West — Greater Manchester (M / SK / WA)", "Stockport"),
    ("North West — Liverpool & Merseyside (L / CH)", "Liverpool"),
    ("North West — Liverpool & Merseyside (L / CH)", "Wirral"),
    ("Yorkshire — Leeds & Bradford (LS / BD)", "Leeds"),
    ("Yorkshire — Leeds & Bradford (LS / BD)", "Bradford"),
    ("Yorkshire — Sheffield & South Yorks (S)", "Sheffield"),
    ("Yorkshire — Sheffield & South Yorks (S)", "York"),
    ("North East — Newcastle & Tyneside (NE)", "Newcastle"),
    ("North East — Newcastle & Tyneside (NE)", "Durham"),
    ("Scotland — Edinburgh & Lothian (EH)", "Edinburgh"),
    ("Scotland — Glasgow & Clyde (G)", "Glasgow"),
    ("Wales — Cardiff & Vale (CF)", "Cardiff"),
]

TRADE_MAPPING = [
    ("New Builds & Self-Builds", ["new dwelling", "erection of dwelling", "demolition and erection", "self build", "replacement dwelling"], 220000, "Phase 1: Groundworks & Main Build"),
    ("Extensions & Structural Builders", ["rear extension", "side extension", "two storey", "two-storey", "single storey", "single-storey", "wrap around", "ground floor extension", "first floor extension", "extension"], 55000, "Phase 1: Immediate Tender"),
    ("Loft Conversions & Roofing", ["loft conversion", "dormer", "hip to gable", "mansard", "roof extension", "re-roofing", "roof alterations", "pitched roof"], 48000, "Phase 1–2: Structural & Roof"),
    ("Glazing, Orangeries & Bi-Folds", ["bi-fold", "sliding doors", "orangery", "conservatory", "glazed", "sunroom", "fenestration", "roof lantern", "windows"], 28000, "Phase 2: First-Fix Watertight"),
    ("Kitchens & Interior Remodelling", ["remodelling", "internal and external alterations", "internal alterations", "open plan", "annexe", "alterations"], 32000, "Phase 3: Second-Fix Fit-Out"),
    ("Garage Conversions & Porches", ["garage conversion", "porch", "carport", "garage"], 22000, "Phase 1: Immediate Tender"),
    ("Garden Rooms & Outbuildings", ["outbuilding", "garden room", "summerhouse", "home office", "gym", "studio", "shed"], 24000, "Phase 1: Standalone Build"),
    ("Landscaping, Driveways & Pools", ["swimming pool", "retaining wall", "driveway", "dropped kerb", "patio", "landscaping", "access"], 18000, "Phase 3: External Completion"),
    ("Solar, Heat Pumps & Eco-Retrofit", ["solar", "photovoltaic", "air source heat pump", "ground source", "battery storage", "ev charger"], 14000, "Phase 2–3: M&E Installation"),
    ("Commercial & Change of Use", ["change of use", "shopfront", "office", "warehouse", "industrial", "commercial"], 65000, "Commercial Tender"),
]

EXCLUDE_KEYWORDS = [
    "tree", "felling", "crown", "advertisement", "signage", "discharge of condition",
    "non-material amendment", "non material amendment", "certificate of lawfulness",
    "s73", "variation of condition", "telecom", "mast", "ash", "oak", "sycamore", "hedgerow"
]

start_date = (datetime.now() - timedelta(days=21)).strftime("%Y-%m-%d")
url = "https://www.planit.org.uk/api/applics/json"
headers = {"User-Agent": "SiteRadarUK/1.0"}
out_path = "uk_leads.csv.gz"

all_rows = []
seen = set()

for idx, (region, council) in enumerate(COUNCIL_TARGETS):
    if idx > 0:
        time.sleep(3.5)
    try:
        r = requests.get(url, params={"auth": council, "start_date": start_date, "pg_sz": 100}, headers=headers, timeout=20)
        if r.status_code == 429:
            wait = min(int(r.headers.get("Retry-After", 60)), 600)
            time.sleep(wait)
            r = requests.get(url, params={"auth": council, "start_date": start_date, "pg_sz": 100}, headers=headers, timeout=20)
        if r.status_code != 200:
            continue
        for rec in r.json().get("records", []):
            uid = rec.get("uid") or rec.get("name")
            if uid in seen:
                continue
            seen.add(uid)
            status = str(rec.get("app_state") or "Undecided")
            if any(b in status.lower() for b in ["withdrawn", "refused", "rejected", "invalid"]):
                continue
            desc = str(rec.get("description") or "")
            dl = desc.lower()
            if not desc or any(bad in dl for bad in EXCLUDE_KEYWORDS):
                continue
            trades, est_val, phase = [], 0, "Phase 1: Immediate Tender"
            for t_lbl, kws, b_val, ph in TRADE_MAPPING:
                if any(kw in dl for kw in kws):
                    trades.append(t_lbl)
                    if b_val >= est_val:
                        est_val, phase = b_val, ph
            if not trades:
                continue
            other = rec.get("other_fields") or {}
            agent = next((str(other[k]).strip() for k in ["agent_company", "agent_name", "applicant_name"]
                          if other.get(k) and "see source" not in str(other[k]).lower()), "Homeowner Direct")
            is_app = any(w in status.lower() for w in ["permit", "approv", "grant"])
            addr = str(rec.get("address") or "")
            all_rows.append({
                "Region": region,
                "Council": str(rec.get("area_name") or council),
                "Reference": str(rec.get("name") or ""),
                "Stage": "Approved (Ready to Build)" if is_app else "Submitted (Quote Window)",
                "Supply Timing": phase,
                "Filed Date": str(rec.get("start_date") or ""),
                "Trade Categories": ", ".join(trades),
                "Est. Value (£)": est_val,
                "Site Address": addr,
                "Postcode": str(rec.get("postcode") or ""),
                "Architect / Agent": agent,
                "Description": desc,
                "Inspect Site": f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(addr)}",
                "Portal Link": str(rec.get("url") or ""),
                "lat": rec.get("location_y"),
                "lon": rec.get("location_x")
            })
    except Exception:
        continue

if all_rows:
    pd.DataFrame(all_rows).to_csv(out_path, index=False, compression="gzip")
    print(f"Saved {len(all_rows)} leads to {out_path}")
