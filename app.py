"""Vehicle departure and return log.

Runs on an office PC; phones on the same network connect with a browser.
Data is stored in data/vehicle_log.db (SQLite). Excel files are built on demand.
"""
import io
import os
import re
import socket
import sqlite3
import threading
import time
from contextlib import contextmanager
from datetime import date, datetime

import segno
from flask import Flask, Response, jsonify, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from demo_data import add_demo_data

# ---- Settings ----
PORT = int(os.environ.get("PORT", 8080))
LOAD_DEMO_DATA = os.environ.get("DEMO", "1") == "1"  # Fill a brand-new database with made-up data
ON_SITE_KM_WARNING = 100    # Ask for confirmation above this many km driven on site
TRIP_KM_WARNING = 1500      # Ask for confirmation above this many km in one trip
BACKUPS_TO_KEEP = 30        # Number of daily backups to keep

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR", os.path.join(BASE_DIR, "data"))
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
DB_PATH = os.path.join(DATA_DIR, "vehicle_log.db")

app = Flask(__name__)

SCHEMA = """
CREATE TABLE IF NOT EXISTS vehicles (
    id INTEGER PRIMARY KEY,
    plate TEXT NOT NULL UNIQUE,
    make TEXT NOT NULL,
    model TEXT NOT NULL,
    driver TEXT NOT NULL,
    last_km INTEGER NOT NULL,
    status TEXT NOT NULL DEFAULT 'active',      -- active | broken | retired
    replaces_id INTEGER REFERENCES vehicles(id) -- the broken vehicle this one stands in for
);
-- Plate, make and model are copied into the trip so later edits do not change history.
CREATE TABLE IF NOT EXISTS trips (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES vehicles(id),
    driver TEXT NOT NULL, plate TEXT NOT NULL, make TEXT NOT NULL, model TEXT NOT NULL,
    replaces_plate TEXT NOT NULL DEFAULT '',
    previous_km INTEGER NOT NULL,               -- last known km before this trip
    departed_at TEXT NOT NULL, departure_km INTEGER NOT NULL,
    returned_at TEXT, return_km INTEGER,
    notes TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'out'          -- out | returned | not_returned | cancelled
);
-- A vehicle cannot be out twice at the same time.
CREATE UNIQUE INDEX IF NOT EXISTS one_open_trip ON trips(vehicle_id) WHERE status = 'out';
CREATE TABLE IF NOT EXISTS corrections (
    id INTEGER PRIMARY KEY, trip_id INTEGER NOT NULL, corrected_at TEXT NOT NULL,
    device TEXT NOT NULL, old_values TEXT NOT NULL, new_values TEXT NOT NULL
);
"""


class AppError(Exception):
    """An error shown to the user. With warning=True they may confirm and continue."""

    def __init__(self, message, warning=False):
        super().__init__(message)
        self.message, self.warning = message, warning


@app.errorhandler(AppError)
def handle_app_error(error):
    return jsonify(message=error.message, warning=error.warning), 409 if error.warning else 400


@contextmanager
def connect(write=False):
    con = sqlite3.connect(DB_PATH, timeout=10, isolation_level=None)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    try:
        # IMMEDIATE: if two phones save at the same moment, they are handled one by one.
        con.execute("BEGIN IMMEDIATE" if write else "BEGIN")
        yield con
        con.execute("COMMIT")
    except BaseException:
        if con.in_transaction:
            con.execute("ROLLBACK")
        raise
    finally:
        con.close()


# ---- Helpers ----
def now():
    return datetime.now().isoformat(timespec="seconds")


def read_body():
    data = request.get_json()
    if not isinstance(data, dict):
        raise AppError("Invalid request.")
    return data


def read_text(data, field, label, max_length=80):
    value = " ".join(str(data.get(field) or "").split())
    if not value:
        raise AppError(f"{label} cannot be empty.")
    if len(value) > max_length:
        raise AppError(f"{label} can be at most {max_length} characters.")
    return value


def read_km(data, field="km", label="Odometer km"):
    raw = data.get(field)
    raw = re.sub(r"[.,\s]", "", str(raw if raw is not None else ""))
    if not re.fullmatch(r"[0-9]{1,7}", raw):
        raise AppError(f"{label} must contain digits only.")
    return int(raw)


def normalize_plate(raw):
    # Turkish keyboards produce dotted/dotless i variants; plates only use a plain I.
    plate = str(raw or "").replace("\u0131", "I").upper().replace("\u0130", "I")
    plate = re.sub(r"[^A-Z0-9]", "", plate)
    if not 4 <= len(plate) <= 12:
        raise AppError("Check the plate number.")
    match = re.fullmatch(r"(\d{2})([A-Z]{1,3})(\d{2,5})", plate)
    return " ".join(match.groups()) if match else plate


def get_vehicle(con, vehicle_id):
    vehicle = con.execute("SELECT * FROM vehicles WHERE id = ?", (vehicle_id,)).fetchone()
    if not vehicle:
        raise AppError("Vehicle not found.")
    return vehicle


def is_out(con, vehicle_id):
    return con.execute(
        "SELECT 1 FROM trips WHERE vehicle_id = ? AND status = 'out'", (vehicle_id,)
    ).fetchone() is not None


def get_open_trip(con, trip_id):
    trip = con.execute("SELECT * FROM trips WHERE id = ?", (trip_id,)).fetchone()
    if not trip:
        raise AppError("Trip not found.")
    if trip["status"] != "out":
        raise AppError("This trip is already closed. The list has been refreshed.")
    return trip


def trip_to_dict(trip):
    result = dict(trip)
    result["trip_km"] = (trip["return_km"] - trip["departure_km"]
                         if trip["return_km"] is not None else None)
    on_site = trip["departure_km"] - trip["previous_km"]
    result["on_site_km"] = on_site if on_site >= 0 and trip["status"] != "cancelled" else None
    return result


def log_correction(con, trip_id, old, new):
    con.execute(
        """INSERT INTO corrections (trip_id, corrected_at, device, old_values, new_values)
           VALUES (?,?,?,?,?)""",
        (trip_id, now(), request.remote_addr or "", old, new),
    )


# ---- Pages ----
@app.get("/")
def home():
    return render_template("index.html")


def local_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("10.255.255.255", 1))  # sends nothing, only picks the network interface
        return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        s.close()


@app.get("/connect")
def connect_page():
    address = f"http://{local_ip()}:{PORT}"
    qr = segno.make(address).svg_inline(scale=8, border=3, light="#fff")
    return Response(
        f"""<!doctype html><html lang="en"><meta charset="utf-8"><title>Connect a phone</title>
<body style="font:20px system-ui;text-align:center;padding:40px;background:#fff;color:#14202b">
<h1>Connect a phone</h1><p>Join the same Wi-Fi network, then scan with the phone camera.</p>
{qr}<p style="font-size:28px"><b>{address}</b></p>
<p><a href="/">Open on this computer</a></p></body></html>""",
        mimetype="text/html",
    )


# ---- Departures and returns ----
@app.get("/api/state")
def state():
    with connect() as con:
        vehicles = con.execute(
            """SELECT v.*, r.plate AS replaces_plate,
                 EXISTS(SELECT 1 FROM trips t
                        WHERE t.vehicle_id = v.id AND t.status = 'out') AS is_out
               FROM vehicles v LEFT JOIN vehicles r ON r.id = v.replaces_id
               ORDER BY v.driver, v.plate"""
        ).fetchall()
        open_trips = con.execute(
            "SELECT * FROM trips WHERE status = 'out' ORDER BY departed_at, id"
        ).fetchall()
    return jsonify(now=now(), vehicles=[dict(v) for v in vehicles],
                   out=[trip_to_dict(t) for t in open_trips])


@app.post("/api/departures")
def record_departure():
    data = read_body()
    driver = read_text(data, "driver", "Driver")
    notes = read_text(data, "notes", "Notes", max_length=300)
    km = read_km(data)
    with connect(write=True) as con:
        vehicle = get_vehicle(con, data.get("vehicle_id"))
        if vehicle["status"] != "active":
            raise AppError("This vehicle is not in use. Check the Vehicles tab.")
        if is_out(con, vehicle["id"]):
            raise AppError("This vehicle is already out. Record its return first.")
        on_site = km - vehicle["last_km"]
        if not data.get("confirmed"):
            if on_site < 0:
                raise AppError(f"The km entered ({km}) is lower than the last known km "
                               f"({vehicle['last_km']}). Check the odometer again.", warning=True)
            if on_site > ON_SITE_KM_WARNING:
                raise AppError(f"This means {on_site} km were driven on site since the last "
                               "record. Is that correct?", warning=True)
        replaces = ""
        if vehicle["replaces_id"]:
            replaces = get_vehicle(con, vehicle["replaces_id"])["plate"]
        con.execute(
            """INSERT INTO trips (vehicle_id, driver, plate, make, model, replaces_plate,
                 previous_km, departed_at, departure_km, notes) VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (vehicle["id"], driver, vehicle["plate"], vehicle["make"], vehicle["model"],
             replaces, vehicle["last_km"], now(), km, notes),
        )
        con.execute("UPDATE vehicles SET last_km = ? WHERE id = ?", (km, vehicle["id"]))
    return jsonify(ok=True)


@app.post("/api/trips/<int:trip_id>/return")
def record_return(trip_id):
    data = read_body()
    km = read_km(data)
    notes = read_text(data, "notes", "Notes", max_length=300)
    with connect(write=True) as con:
        trip = get_open_trip(con, trip_id)
        trip_km = km - trip["departure_km"]
        if trip_km < 0:
            raise AppError("Return km cannot be lower than departure km "
                           f"({trip['departure_km']}).")
        if trip_km > TRIP_KM_WARNING and not data.get("confirmed"):
            raise AppError(f"This trip comes to {trip_km} km. Is that correct?", warning=True)
        con.execute(
            """UPDATE trips SET returned_at = ?, return_km = ?, notes = ?,
               status = 'returned' WHERE id = ?""", (now(), km, notes, trip_id))
        con.execute("UPDATE vehicles SET last_km = ? WHERE id = ?", (km, trip["vehicle_id"]))
    return jsonify(ok=True, trip_km=trip_km)


@app.post("/api/trips/<int:trip_id>/not-returning")
def record_not_returning(trip_id):
    """The vehicle broke down off site, or a replacement was handed back."""
    reason = read_body().get("reason")
    if reason not in ("breakdown", "handed_back"):
        raise AppError("Choose a reason.")
    suffix, new_status = (("Broke down off site", "broken") if reason == "breakdown"
                          else ("Vehicle handed back", "retired"))
    with connect(write=True) as con:
        trip = get_open_trip(con, trip_id)
        con.execute("UPDATE trips SET status = 'not_returned', notes = ? WHERE id = ?",
                    (f"{trip['notes']} ({suffix})", trip_id))
        con.execute("UPDATE vehicles SET status = ? WHERE id = ?",
                    (new_status, trip["vehicle_id"]))
    return jsonify(ok=True)


@app.post("/api/trips/<int:trip_id>/cancel")
def cancel_trip(trip_id):
    """A departure recorded by mistake. It is kept and marked as cancelled."""
    with connect(write=True) as con:
        trip = get_open_trip(con, trip_id)
        con.execute("UPDATE trips SET status = 'cancelled' WHERE id = ?", (trip_id,))
        con.execute("UPDATE vehicles SET last_km = ? WHERE id = ?",
                    (trip["previous_km"], trip["vehicle_id"]))
        log_correction(con, trip_id, "out", "cancelled")
    return jsonify(ok=True)


# ---- Vehicles ----
@app.post("/api/vehicles")
def add_vehicle():
    data = read_body()
    plate = normalize_plate(data.get("plate"))
    make, model = read_text(data, "make", "Make"), read_text(data, "model", "Model")
    driver, km = read_text(data, "driver", "Driver"), read_km(data)
    replaces_id = data.get("replaces_id") or None
    with connect(write=True) as con:
        existing = con.execute("SELECT * FROM vehicles WHERE plate = ?", (plate,)).fetchone()
        if existing and existing["status"] != "retired":
            raise AppError(f"{plate} is already registered.")
        if replaces_id:
            original = get_vehicle(con, replaces_id)
            if existing and existing["id"] == original["id"]:
                raise AppError("A vehicle cannot replace itself.")
            if is_out(con, original["id"]):
                raise AppError("The broken vehicle is still marked as out. Use "
                               "'Not returning' in the Out tab first.")
            con.execute("UPDATE vehicles SET status = 'broken' WHERE id = ?", (original["id"],))
        if existing:  # a vehicle that was used before and retired has come back
            con.execute("""UPDATE vehicles SET make=?, model=?, driver=?, last_km=?,
                           status='active', replaces_id=? WHERE id=?""",
                        (make, model, driver, km, replaces_id, existing["id"]))
        else:
            con.execute("""INSERT INTO vehicles (plate, make, model, driver, last_km, replaces_id)
                           VALUES (?,?,?,?,?,?)""",
                        (plate, make, model, driver, km, replaces_id))
    return jsonify(ok=True)


@app.post("/api/vehicles/<int:vehicle_id>")
def edit_vehicle(vehicle_id):
    data = read_body()
    plate = normalize_plate(data.get("plate"))
    values = (plate, read_text(data, "make", "Make"), read_text(data, "model", "Model"),
              read_text(data, "driver", "Driver"), vehicle_id)
    with connect(write=True) as con:
        get_vehicle(con, vehicle_id)
        if con.execute("SELECT 1 FROM vehicles WHERE plate = ? AND id != ?",
                       (plate, vehicle_id)).fetchone():
            raise AppError(f"{plate} belongs to another vehicle.")
        con.execute("UPDATE vehicles SET plate=?, make=?, model=?, driver=? WHERE id=?", values)
    return jsonify(ok=True)


def retire_replacements(con, vehicle_id):
    """When the original is back, retire its replacements (and their replacements)."""
    for r in con.execute("SELECT * FROM vehicles WHERE replaces_id = ? AND status != 'retired'",
                         (vehicle_id,)).fetchall():
        if is_out(con, r["id"]):
            raise AppError(f"Replacement {r['plate']} is still out. Close its trip first.")
        con.execute("UPDATE vehicles SET status = 'retired' WHERE id = ?", (r["id"],))
        retire_replacements(con, r["id"])


@app.post("/api/vehicles/<int:vehicle_id>/status")
def set_vehicle_status(vehicle_id):
    data = read_body()
    status = data.get("status")
    if status not in ("active", "broken", "retired"):
        raise AppError("Invalid status.")
    with connect(write=True) as con:
        vehicle = get_vehicle(con, vehicle_id)
        if is_out(con, vehicle_id):
            raise AppError("The vehicle is out. Close its trip before changing its status.")
        if status == "active" and vehicle["status"] != "active":
            km = read_km(data)
            if km < vehicle["last_km"] and not data.get("confirmed"):
                raise AppError(f"The km entered is lower than the last known km "
                               f"({vehicle['last_km']}). Is that correct?", warning=True)
            retire_replacements(con, vehicle_id)
            con.execute("UPDATE vehicles SET last_km = ? WHERE id = ?", (km, vehicle_id))
        con.execute("UPDATE vehicles SET status = ? WHERE id = ?", (status, vehicle_id))
    return jsonify(ok=True)


# ---- History and corrections ----
def load_trips(con, limit=None):
    conditions, values = ["1=1"], []
    for field, operator in (("from", ">="), ("to", "<=")):
        raw = request.args.get(field)
        if raw:
            try:
                day = date.fromisoformat(raw).isoformat()
            except ValueError:
                raise AppError("Invalid date.")
            conditions.append(f"substr(departed_at, 1, 10) {operator} ?")
            values.append(day)
    sql = (f"SELECT * FROM trips WHERE {' AND '.join(conditions)} "
           "ORDER BY departed_at DESC, id DESC")
    if limit:
        sql += f" LIMIT {int(limit)}"
    return [trip_to_dict(t) for t in con.execute(sql, values)]


@app.get("/api/trips")
def list_trips():
    with connect() as con:
        return jsonify(load_trips(con, limit=300))


@app.post("/api/trips/<int:trip_id>")
def correct_trip(trip_id):
    data = read_body()
    driver = read_text(data, "driver", "Driver")
    notes = read_text(data, "notes", "Notes", max_length=300)
    departure_km = read_km(data, "departure_km", "Departure km")
    with connect(write=True) as con:
        trip = con.execute("SELECT * FROM trips WHERE id = ?", (trip_id,)).fetchone()
        if not trip or trip["status"] == "cancelled":
            raise AppError("This trip cannot be corrected.")
        return_km = (read_km(data, "return_km", "Return km")
                     if trip["status"] == "returned" else None)
        if return_km is not None and return_km < departure_km:
            raise AppError("Return km cannot be lower than departure km.")
        con.execute("UPDATE trips SET driver=?, notes=?, departure_km=?, return_km=? WHERE id=?",
                    (driver, notes, departure_km, return_km, trip_id))
        # Keep the km chain consistent: update the next trip, or the vehicle's last km.
        old_last = trip["return_km"] if trip["return_km"] is not None else trip["departure_km"]
        new_last = return_km if return_km is not None else departure_km
        following = con.execute(
            """SELECT id FROM trips WHERE vehicle_id = ? AND id > ? AND status != 'cancelled'
               ORDER BY id LIMIT 1""", (trip["vehicle_id"], trip_id)).fetchone()
        if following:
            con.execute("UPDATE trips SET previous_km = ? WHERE id = ? AND previous_km = ?",
                        (new_last, following["id"], old_last))
        else:
            con.execute("UPDATE vehicles SET last_km = ? WHERE id = ? AND last_km = ?",
                        (new_last, trip["vehicle_id"], old_last))
        summary = "driver={}, departure={}, return={}, notes={}".format
        log_correction(con, trip_id,
                       summary(trip["driver"], trip["departure_km"], trip["return_km"],
                               trip["notes"]),
                       summary(driver, departure_km, return_km, notes))
    return jsonify(ok=True)


# ---- Excel ----
def write_sheet(ws, headers, rows, widths):
    ws.append(headers)
    for row in rows:
        ws.append(row)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # text starting with "=" must not become a formula
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3A4D")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


STATUS_LABELS = {"out": "Out", "returned": "Returned",
                 "not_returned": "Not returned", "cancelled": "Cancelled"}


@app.get("/excel")
def excel():
    with connect() as con:
        trips = load_trips(con)[::-1]
    rows, totals = [], {}
    for t in trips:
        departed = datetime.fromisoformat(t["departed_at"])
        returned = datetime.fromisoformat(t["returned_at"]) if t["returned_at"] else None
        rows.append([
            t["driver"], t["plate"], t["make"], t["model"], departed.date(), departed.time(),
            t["departure_km"], returned and returned.date(), returned and returned.time(),
            t["return_km"], t["trip_km"], t["notes"], t["on_site_km"],
            STATUS_LABELS[t["status"]], t["replaces_plate"]])
        if t["status"] != "cancelled":
            total = totals.setdefault(t["plate"], [t["make"], t["model"], 0, 0, 0])
            total[2] += 1
            total[3] += t["trip_km"] or 0
            total[4] += t["on_site_km"] or 0
    wb = Workbook()
    ws = wb.active
    ws.title = "Trips"
    write_sheet(ws, ["Driver", "Plate", "Make", "Model", "Departure Date", "Departure Time",
                     "Departure Km", "Return Date", "Return Time", "Return Km", "Trip Km",
                     "Notes", "On-Site Km", "Status", "Replaces"],
                rows, [22, 13, 14, 14, 13, 11, 11, 13, 11, 11, 10, 42, 12, 13, 13])
    for row in ws.iter_rows(min_row=2):
        for i in (4, 7):
            row[i].number_format = "yyyy-mm-dd"
        for i in (5, 8):
            row[i].number_format = "hh:mm"
        for i in (6, 9, 10, 12):
            row[i].number_format = "#,##0"
    write_sheet(wb.create_sheet("Vehicle Summary"),
                ["Plate", "Make", "Model", "Trips", "Off-Site Km", "On-Site Km"],
                [[plate, *t] for plate, t in sorted(totals.items())], [13, 14, 14, 10, 13, 13])
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
                     download_name=f"vehicle-log-{date.today().isoformat()}.xlsx")


@app.after_request
def disable_cache(response):
    response.headers["Cache-Control"] = "no-store"
    return response


# ---- Backups and startup ----
def make_backup():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    target_path = os.path.join(BACKUP_DIR, f"vehicle_log-{date.today().isoformat()}.db")
    source, target = sqlite3.connect(DB_PATH), sqlite3.connect(target_path)
    try:
        source.backup(target)
    finally:
        target.close()
        source.close()
    backups = sorted(f for f in os.listdir(BACKUP_DIR) if f.endswith(".db"))
    for old in backups[:-BACKUPS_TO_KEEP]:
        os.remove(os.path.join(BACKUP_DIR, old))


def backup_loop():
    while True:
        try:
            make_backup()
        except Exception as e:  # a failed backup must not stop the app, but must be visible
            print("BACKUP FAILED:", e, flush=True)
        time.sleep(3600)


def prepare_database():
    os.makedirs(DATA_DIR, exist_ok=True)
    is_new = not os.path.exists(DB_PATH)
    con = sqlite3.connect(DB_PATH)
    con.executescript(SCHEMA)
    if is_new and LOAD_DEMO_DATA:
        add_demo_data(con)
        con.commit()
    con.close()


prepare_database()

if __name__ == "__main__":
    from waitress import serve

    threading.Thread(target=backup_loop, daemon=True).start()
    print("\n  Vehicle log is running. Keep this window open.\n")
    print(f"  Open on phones : http://{local_ip()}:{PORT}")
    print(f"  QR code page   : http://localhost:{PORT}/connect\n", flush=True)
    serve(app, host="0.0.0.0", port=PORT, threads=8)
