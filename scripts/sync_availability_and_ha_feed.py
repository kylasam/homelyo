#!/usr/bin/env python3
"""
Unified Availability, iCal (.ics) & HousingAnywhere Partner JSON Feed Generator
Source of truth: Google Sheet `lichtenrader_damm_80` (tenant_details) + optional inbound iCal URLs (config/ical_sources.json).

Generates (all GDPR-safe, ZERO tenant PII in public files):
  - config/availability.csv
  - cal/ke1.ics, cal/ke2.ics, cal/ke3.ics, cal/ke4.ics  (import into HousingAnywhere & Wunderflats)
  - cal/lichtenraderdamm80.ics                        (subscribe in lichtenraderdamm80@gmail.com Google Calendar)
  - feeds/housinganywhere_feed.json                   (validated against https://api.housinganywhere.com/v1/ha/validate-feed)
"""
import csv
import datetime
import json
import os
import re
import subprocess
import sys
import urllib.parse
import urllib.request

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SPREADSHEET_ID = "1rs5dXTyA6xQSbqVQ_ofyCAv2eFZ83CrN8sAx5qfbsTk"
BASE_URL = "https://www.homelyo.eu"
VALIDATOR_URL = "https://api.housinganywhere.com/v1/ha/validate-feed"

ROOMS_META = {
    "KE1": {
        "listingReference": "homelyo-ke1",
        "alias": "lichtenrader_damm_80_ke1",
        "title": "Room KE1 — Spacious Master Bedroom (21 m²)",
        "description": (
            "Bright, fully furnished 21 m² private master bedroom in a calm 4-room shared apartment at "
            "Lichtenrader Damm 80, Berlin-Lichtenrade (2. OG). All bills included (heating, electricity, water, "
            "high-speed Wi-Fi 6), official Anmeldung (Wohnungsgeberbestätigung) provided, modern renovated bathroom, "
            "fully equipped shared kitchen, and direct S-Bahn S2 connection to Potsdamer Platz / Friedrichstraße."
        ),
        "flatPrice": 63900,
        "cleaningFee": 7000,
        "roomSize": 21,
        "hasBalcony": False,
        "images": [
            f"{BASE_URL}/assests/home_photos/KE1/IMG_4349.jpg",
            f"{BASE_URL}/assests/home_photos/KE1/IMG_4350.jpg",
            f"{BASE_URL}/assests/home_photos/KE1/IMG_4351.jpg",
            f"{BASE_URL}/assests/home_photos/KITCHEN/IMG_5847.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6614.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6621.jpg",
            f"{BASE_URL}/assests/home_photos/HALL/1000067787.jpg",
        ],
    },
    "KE2": {
        "listingReference": "homelyo-ke2",
        "alias": "lichtenrader_damm_80_ke2",
        "title": "Room KE2 — Private Balcony Suite (24 m²)",
        "description": (
            "Largest, sunlit 24 m² private suite with its own private garden-view balcony in a peaceful 4-room "
            "shared apartment at Lichtenrader Damm 80, Berlin-Lichtenrade (2. OG). Fully furnished with bed, sofa, "
            "desk, wardrobe, and blinds. All bills included (heating, electricity, water, high-speed Wi-Fi 6), "
            "official Anmeldung (Wohnungsgeberbestätigung) provided, and direct S2 S-Bahn access to central Berlin."
        ),
        "flatPrice": 64900,
        "cleaningFee": 7000,
        "roomSize": 24,
        "hasBalcony": True,
        "images": [
            f"{BASE_URL}/assests/home_photos/KE2/bedroom1.JPG",
            f"{BASE_URL}/assests/home_photos/KE2/balcony.JPG",
            f"{BASE_URL}/assests/home_photos/KE2/bedroom1_2.JPG",
            f"{BASE_URL}/assests/home_photos/KE2/bedroom1_3.JPG",
            f"{BASE_URL}/assests/home_photos/KE2/IMG_5832.jpg",
            f"{BASE_URL}/assests/home_photos/KITCHEN/IMG_5847.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6614.jpg",
        ],
    },
    "KE3": {
        "listingReference": "homelyo-ke3",
        "alias": "lichtenrader_damm_80_ke3",
        "title": "Room KE3 — Quiet Garden View Room (12 m²)",
        "description": (
            "Quiet, fully furnished 12 m² private bedroom overlooking the green courtyard in a 4-room shared apartment "
            "at Lichtenrader Damm 80, Berlin-Lichtenrade (2. OG). All bills included (heating, electricity, water, "
            "high-speed Wi-Fi 6), official Anmeldung (Wohnungsgeberbestätigung) included, renovated shared shower room, "
            "equipped kitchen, and supermarkets/S-Bahn S2 minutes away."
        ),
        "flatPrice": 62900,
        "cleaningFee": 7000,
        "roomSize": 12,
        "hasBalcony": False,
        "images": [
            f"{BASE_URL}/assests/home_photos/KE3/IMG_5797.jpg",
            f"{BASE_URL}/assests/home_photos/KE3/IMG_5799.jpg",
            f"{BASE_URL}/assests/home_photos/KE3/IMG_5800.jpg",
            f"{BASE_URL}/assests/home_photos/KE3/IMG_5802.jpg",
            f"{BASE_URL}/assests/home_photos/KITCHEN/IMG_5847.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6614.jpg",
        ],
    },
    "KE4": {
        "listingReference": "homelyo-ke4",
        "alias": "lichtenrader_damm_80_ke4",
        "title": "Room KE4 — Cozy Calm Bedroom (11 m²)",
        "description": (
            "Cozy, well-equipped 11 m² private furnished bedroom in a friendly 4-room shared apartment at "
            "Lichtenrader Damm 80, Berlin-Lichtenrade (2. OG). All bills included (heating, electricity, water, "
            "high-speed Wi-Fi 6), official Anmeldung (Wohnungsgeberbestätigung) included, modern shared kitchen & "
            "bathroom, and fast S2 S-Bahn commute to central Berlin."
        ),
        "flatPrice": 58900,
        "cleaningFee": 7000,
        "roomSize": 11,
        "hasBalcony": False,
        "images": [
            f"{BASE_URL}/assests/home_photos/KE4/IMG_4205.JPG",
            f"{BASE_URL}/assests/home_photos/KITCHEN/IMG_5847.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6614.jpg",
            f"{BASE_URL}/assests/home_photos/BAD/IMG_6621.jpg",
            f"{BASE_URL}/assests/home_photos/HALL/1000067787.jpg",
        ],
    },
}


def parse_ymd(s: str):
    s = (s or "").strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m2 = re.match(r"^(\d{4})(\d{2})(\d{2})", s)
    if m2:
        return datetime.date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3)))
    return None


def fetch_sheet_blocks():
    """Read active/future bookings from Google Sheet tenant_details."""
    blocks = {r: [] for r in ROOMS_META}
    today = datetime.date.today()
    token = subprocess.check_output(["gcloud", "auth", "print-access-token"], text=True).strip()
    rng = urllib.parse.quote("'tenant_details'!A2:I50")
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SPREADSHEET_ID}/values/{rng}?valueRenderOption=FORMATTED_VALUE"
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {token}"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        rows = json.loads(resp.read().decode()).get("values", [])

    for row in rows:
        if len(row) < 9:
            continue
        room = row[0].strip().upper()
        if room not in blocks:
            continue
        is_active = str(row[8]).strip().upper() == "TRUE"
        d_from = parse_ymd(row[4])
        d_to = parse_ymd(row[5])
        if not d_from or not d_to:
            continue
        # Include active or future leases whose end date is today or later
        if is_active and d_to >= today:
            start_clamped = max(d_from, today)
            blocks[room].append((start_clamped, d_to, "Google Sheet Active Lease"))
    return blocks


def fetch_external_ical_blocks():
    """Fetch any configured inbound .ics export URLs from HousingAnywhere/Wunderflats."""
    blocks = {r: [] for r in ROOMS_META}
    cfg_path = os.path.join(REPO_ROOT, "config", "ical_sources.json")
    if not os.path.exists(cfg_path):
        return blocks
    with open(cfg_path, encoding="utf-8") as f:
        cfg = json.load(f)
    today = datetime.date.today()

    for room in ROOMS_META:
        for url in cfg.get(room, []):
            url = (url or "").strip()
            if not url:
                continue
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "Homelyo-iCal-Sync/1.0"})
                raw = urllib.request.urlopen(req, timeout=15).read().decode("utf-8", errors="ignore")
                events = re.findall(r"BEGIN:VEVENT(.*?)END:VEVENT", raw, re.S)
                for ev in events:
                    ms = re.search(r"DTSTART[^:]*:(\d{8})", ev)
                    me = re.search(r"DTEND[^:]*:(\d{8})", ev)
                    if ms and me:
                        ds = parse_ymd(ms.group(1))
                        de = parse_ymd(me.group(1)) - datetime.timedelta(days=1)  # DTEND is exclusive in iCal
                        if ds and de and de >= today:
                            blocks[room].append((max(ds, today), de, "External iCal Sync"))
            except Exception as e:
                print(f"WARN: Failed to fetch inbound iCal for {room} ({url}): {e}", file=sys.stderr)
    return blocks


def merge_intervals(intervals):
    """Merge overlapping/adjacent inclusive date intervals [(start, end)]."""
    if not intervals:
        return []
    sorted_iv = sorted((s, e) for s, e, *_ in intervals if s <= e)
    merged = [sorted_iv[0]]
    for s, e in sorted_iv[1:]:
        ps, pe = merged[-1]
        if s <= pe + datetime.timedelta(days=1):
            merged[-1] = (ps, max(pe, e))
        else:
            merged.append((s, e))
    return merged


def compute_next_free_date(merged_blocks):
    today = datetime.date.today()
    candidate = today
    for s, e in merged_blocks:
        if s <= candidate <= e:
            candidate = e + datetime.timedelta(days=1)
        elif s > candidate:
            break
    return candidate


def write_ics(path: str, cal_name: str, events: list):
    now_stamp = datetime.datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Lichtenrader Damm 80//Room Availability Sync//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{cal_name}",
        "X-WR-TIMEZONE:Europe/Berlin",
    ]
    for uid, start_d, end_d_inclusive, summary, desc in events:
        dtend = end_d_inclusive + datetime.timedelta(days=1)  # RFC 5545 exclusive DTEND
        lines.extend([
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{now_stamp}",
            f"DTSTART;VALUE=DATE:{start_d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{dtend.strftime('%Y%m%d')}",
            f"SUMMARY:{summary}",
            f"DESCRIPTION:{desc}",
            "LOCATION:Lichtenrader Damm 80\\, WE-11\\, 12305 Berlin",
            "TRANSP:OPAQUE",
            "STATUS:CONFIRMED",
            "END:VEVENT",
        ])
    lines.append("END:VCALENDAR")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\r\n") as f:
        f.write("\n".join(lines) + "\n")


def build_ha_feed(merged_by_room):
    listings = []
    for room, meta in ROOMS_META.items():
        blocked = [
            {"startDate": s.isoformat(), "endDate": e.isoformat()}
            for s, e in merged_by_room[room]
        ]
        facilities = {
            "bedroomSize": meta["roomSize"],
            "totalSize": 96,
            "bedroomCount": 4,
            "bedroomLock": True,
            "bedroomFurnished": True,
            "registrationPossible": True,
            "wifi": True,
            "internet": True,
            "bed": True,
            "closet": True,
            "desk": True,
            "washingMachine": True,
            "kitchen": "shared",
            "bathroom": "shared_w_both",
            "toilet": "shared",
            "balconyTerrace": "private" if meta["hasBalcony"] else "shared",
            "animalAllowed": "discussable",
        }
        listing = {
            "listingReference": meta["listingReference"],
            "type": "apartment",
            "kind": "private_room",
            "description": meta["description"],
            "address": "Lichtenrader Damm 80, 12305 Berlin, Germany",
            "alias": meta["alias"],
            "pricingType": "flat",
            "flatPrice": meta["flatPrice"],
            "currencyCode": "EUR",
            "blockedPeriods": blocked,
            "costs": {
                "security-deposit": {
                    "value": 100000,
                    "payableBy": "tenant",
                    "payableAt": "move-in",
                    "required": True,
                    "refundable": True,
                    "isEstimated": False,
                },
                "other-additional-costs": {
                    "value": meta["cleaningFee"],
                    "payableBy": "tenant",
                    "payableAt": "move-out",
                    "required": True,
                    "refundable": False,
                    "isEstimated": False,
                },
            },
            "minimumStayMonths": 3,
            "maximumStayMonths": 12,
            "facilities": facilities,
            "images": meta["images"],
        }
        listings.append(listing)
    return listings


def validate_ha_feed(listings):
    payload = json.dumps({"input_mode": "json", "feed": listings}).encode("utf-8")
    req = urllib.request.Request(
        VALIDATOR_URL,
        data=payload,
        headers={"Content-Type": "application/json", "User-Agent": "Homelyo-Feed-Validator/1.0"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))


def main():
    sheet_blocks = fetch_sheet_blocks()
    ext_blocks = fetch_external_ical_blocks()

    merged_by_room = {}
    free_from_by_room = {}
    all_cal_events = []

    cal_dir = os.path.join(REPO_ROOT, "cal")
    os.makedirs(cal_dir, exist_ok=True)

    for room in ["KE1", "KE2", "KE3", "KE4"]:
        combined = sheet_blocks[room] + ext_blocks[room]
        merged = merge_intervals(combined)
        merged_by_room[room] = merged
        free_from_by_room[room] = compute_next_free_date(merged)

        # Write anonymous per-room .ics for HousingAnywhere & Wunderflats import
        room_events = []
        for idx, (s, e) in enumerate(merged, 1):
            uid = f"{room.lower()}-block-{s.strftime('%Y%m%d')}-{e.strftime('%Y%m%d')}@lichtenraderdamm80"
            summary = f"{room} Occupied / Unavailable"
            desc = f"Room {room} booked through {e.isoformat()}. Next available: {(e + datetime.timedelta(days=1)).isoformat()}."
            room_events.append((uid, s, e, summary, desc))
            all_cal_events.append((uid, s, e, f"[{room}] Occupied (Free {(e + datetime.timedelta(days=1)).strftime('%d.%m.%Y')})", desc))

        write_ics(
            os.path.join(cal_dir, f"{room.lower()}.ics"),
            f"Lichtenrader Damm 80 — Room {room} Availability",
            room_events,
        )
        print(f"{room}: blocks={[(s.isoformat(), e.isoformat()) for s, e in merged]} -> free_from={free_from_by_room[room].isoformat()}")

    # Write combined 4-room occupancy calendar for lichtenraderdamm80@gmail.com subscription
    write_ics(
        os.path.join(cal_dir, "lichtenraderdamm80.ics"),
        "Lichtenrader Damm 80 — All Rooms Occupancy (KE1-KE4)",
        all_cal_events,
    )

    # Update config/availability.csv
    csv_path = os.path.join(REPO_ROOT, "config", "availability.csv")
    with open(csv_path, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["ROOM", "FREE_FROM"])
        for room in ["KE1", "KE2", "KE3", "KE4"]:
            w.writerow([room, free_from_by_room[room].isoformat()])

    # Build & write HousingAnywhere Partner Feed JSON
    feed = build_ha_feed(merged_by_room)
    feeds_dir = os.path.join(REPO_ROOT, "feeds")
    os.makedirs(feeds_dir, exist_ok=True)
    feed_path = os.path.join(feeds_dir, "housinganywhere_feed.json")
    with open(feed_path, "w", encoding="utf-8") as f:
        json.dump(feed, f, indent=2, ensure_ascii=False)
    print(f"Wrote {feed_path} ({len(feed)} listings)")

    # Validate live against HousingAnywhere's official Feed Validator API
    val_res = validate_ha_feed(feed)
    print("HA VALIDATOR RESPONSE:", json.dumps(val_res, indent=2))
    if not val_res.get("ok"):
        sys.exit(2)


if __name__ == "__main__":
    main()
