"""Made-up vehicles and trips, added once when the database is first created.

Turkish plates start with a province code from 01 to 81. These start with 90-99,
so they cannot belong to a real vehicle. The driver names are invented too.
"""
from datetime import datetime, timedelta

# plate, make, model, driver, last km, status, plate it replaces
VEHICLES = [
    ("90 KTR 417", "Fiat", "Egea", "Alex Morgan", 45262, "active", None),
    ("93 BLM 268", "Renault", "Megane", "Sam Carter", 81345, "broken", None),
    ("95 VDS 903", "Toyota", "Corolla", "Sam Carter", 30512, "active", "93 BLM 268"),
    ("97 HPN 154", "Ford", "Focus", "Robin Blake", 12050, "active", None),
    ("99 ZEY 736", "Volkswagen", "Caddy", "Jamie Reed", 67890, "active", None),
]

# plate, hours ago, duration in minutes (None = still out), previous / departure / return km, notes
TRIPS = [
    ("90 KTR 417", 50, 95, 45200, 45212, 45262, "Port, document delivery"),
    ("99 ZEY 736", 27, 140, 67771, 67774, 67890, "Supplier visit"),
    ("97 HPN 154", 2, None, 12038, 12050, None, "Bank"),
]


def add_demo_data(con):
    ids = {}
    for plate, make, model, driver, km, status, replaces in VEHICLES:
        ids[plate] = con.execute(
            """INSERT INTO vehicles (plate, make, model, driver, last_km, status, replaces_id)
               VALUES (?,?,?,?,?,?,?)""",
            (plate, make, model, driver, km, status, ids.get(replaces))).lastrowid
    details = {v[0]: v for v in VEHICLES}
    for plate, hours_ago, minutes, previous, departure, return_km, notes in TRIPS:
        _, make, model, driver, *_ = details[plate]
        start = datetime.now() - timedelta(hours=hours_ago)
        end = start + timedelta(minutes=minutes) if minutes else None
        con.execute(
            """INSERT INTO trips (vehicle_id, driver, plate, make, model, previous_km,
                 departed_at, departure_km, returned_at, return_km, notes, status)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            (ids[plate], driver, plate, make, model, previous,
             start.isoformat(timespec="seconds"), departure,
             end and end.isoformat(timespec="seconds"), return_km, notes,
             "returned" if end else "out"))
