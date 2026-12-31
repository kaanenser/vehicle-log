"""End-to-end checks of the server, run against a temporary database."""
import io
import os
import sys
import tempfile
import threading

os.environ["DATA_DIR"] = tempfile.mkdtemp()
os.environ["DEMO"] = "0"
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook

import app as server

client = server.app.test_client()


def post(url, expected=200, **body):
    r = client.post(url, json=body)
    assert r.status_code == expected, (url, r.status_code, r.get_json())
    return r.get_json()


def vehicle(plate):
    return next(v for v in client.get("/api/state").get_json()["vehicles"] if v["plate"] == plate)


def open_trip(plate):
    return next(t["id"] for t in client.get("/api/state").get_json()["out"] if t["plate"] == plate)


CAR, SPARE = "90 TST 123", "91 TST 45"
info = dict(make="Fiat", model="Egea", driver="Alex")

# Adding vehicles
post("/api/vehicles", plate="90tst123", km="10,000", **info)
post("/api/vehicles", 400, plate=CAR, km=1, **info)
car = vehicle(CAR)
trip = dict(vehicle_id=car["id"], driver="Alex", notes="=1+1")

# Departure checks
assert post("/api/departures", 409, km=9000, **trip)["warning"]
assert post("/api/departures", 409, km=10500, **trip)["warning"]
post("/api/departures", 400, km="abc", **trip)
post("/api/departures", km=10012, **trip)
post("/api/departures", 400, km=10012, **trip)

# Return checks
first = open_trip(CAR)
post(f"/api/trips/{first}/return", 400, km=10000, notes="x")
assert post(f"/api/trips/{first}/return", km=10062, notes="x")["trip_km"] == 50
post(f"/api/trips/{first}/return", 400, km=10062, notes="x")

# Correcting a trip also updates the on-site km of the next one
post("/api/departures", km=10070, **trip)
post(f"/api/trips/{first}", driver="Alex", notes="Port", departure_km=10012, return_km=10064)
assert [t["on_site_km"] for t in client.get("/api/trips").get_json()] == [6, 12]

# Cancelling restores the last km
post(f"/api/trips/{open_trip(CAR)}/cancel")
assert vehicle(CAR)["last_km"] == 10064

# Breakdown off site, replacement, repair
post("/api/departures", km=10070, **trip)
post("/api/vehicles", 400, plate=SPARE, km=500, replaces_id=car["id"], **info)
post(f"/api/trips/{open_trip(CAR)}/not-returning", reason="breakdown")
post("/api/vehicles", plate=SPARE, km=500, replaces_id=car["id"], **info)
spare = vehicle(SPARE)
assert spare["replaces_plate"] == CAR
post("/api/departures", vehicle_id=spare["id"], driver="Alex", notes="Bank", km=505)
post(f"/api/vehicles/{car['id']}/status", 400, status="active", km=10100)
assert vehicle(CAR)["status"] == "broken"
post(f"/api/trips/{open_trip(SPARE)}/return", km=600, notes="Bank")
post(f"/api/vehicles/{car['id']}/status", status="active", km=10100)
assert vehicle(SPARE)["status"] == "retired" and vehicle(CAR)["last_km"] == 10100

# Several phones saving at once: only one departure is accepted
codes = []
threads = [threading.Thread(target=lambda: codes.append(server.app.test_client().post(
    "/api/departures", json=dict(trip, km=10100)).status_code)) for _ in range(8)]
for t in threads:
    t.start()
for t in threads:
    t.join()
assert sorted(codes) == [200] + [400] * 7, codes

# Excel, QR page, backup
book = load_workbook(io.BytesIO(client.get("/excel").data))
assert book["Trips"].max_row == 6
assert all(c.data_type != "f" for ws in book for row in ws for c in row)
assert client.get("/excel?from=2099-01-01").status_code == 200
assert client.get("/excel?from=x").status_code == 400
assert b"<svg" in client.get("/connect").data
server.make_backup()
assert os.listdir(server.BACKUP_DIR)

print("All tests passed.")
