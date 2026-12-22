import re
import subprocess
import threading
import time
import uuid
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

import numpy as np
import openpyxl
from PIL import Image

ADB = r"C:\Program Files\BlueStacks_nxt\HD-Adb.exe"
TARGET = "127.0.0.1:5555"  # Match BlueStacks Settings -> Advanced
EXCEL_PATH = Path("gentari_charging_log.xlsx")
INTERVAL_SECONDS = 60  # 1 minutes
MAX_CAPTURES = 10  # Keep only the newest PNG screenshots in the captures folder

# Pull-to-refresh settings (normalized to BlueStacks screen size)
ENABLE_AUTO_REFRESH = True
REFRESH_WAIT_SECONDS = 3.5

# Back arrow -> View Chargers reopen settings (normalized to BlueStacks screen size)
ENABLE_REOPEN_VIEW_CHARGERS = True
REOPEN_WAIT_SECONDS = 2.0
_REOPEN_LOCK = threading.Lock()

# Background error-watcher settings
ERROR_CHECK_INTERVAL_SECONDS = 1.0
_ADB_LOCK = threading.Lock()
_STOP_WATCHER = threading.Event()

# Tariff rules (from screenshot: RM 1.60/kWh, RM 0.40/min after 15m up to 8h15m)
CHARGING_FEE_PER_KWH = 1.60
IDLE_FEE_PER_MIN = 0.40
IDLE_GRACE_MINS = 15.0
IDLE_MAX_BILLABLE_MINS = 8 * 60 + 15  # 495 mins (8 hours 15 minutes)

# Estimation assumptions (screenshot does not expose live kWh meter or idle timer)
EST_AVG_KW_PER_CHARGING_BAY = 120.0
EST_IDLE_MINS_AFTER_END = 0.0

# Static metadata matching this screen (used if OCR is not installed)
DEFAULT_APP = "Gentari"
DEFAULT_LOCATION = "PETRONAS KLIA 2"
DEFAULT_STATION = "PS KLIA 2"
DEFAULT_MAX_KW = "1500 kW max"
DEFAULT_FOOTER = (
    "Seems like you're far away from the charger. "
    "If you're actually near the charger, you may scan the QR code at the charger to proceed."
)


def _run_adb(args: list[str], *, text: bool = False, check: bool = True) -> subprocess.CompletedProcess:
    with _ADB_LOCK:
        return subprocess.run(
            [ADB, "-s", TARGET, *args],
            capture_output=True,
            text=text,
            check=check,
        )


def get_device_size() -> tuple[int, int]:
    res = _run_adb(["shell", "wm", "size"], text=True, check=True)
    matches = re.findall(r"(\d+)x(\d+)", res.stdout)
    if not matches:
        return 1080, 1920
    w, h = map(int, matches[-1])
    return w, h


def _parse_bounds_center(bounds_str: str) -> tuple[int, int] | None:
    m = re.match(r"\[(\d+),(\d+)\]\[(\d+),(\d+)\]", bounds_str.strip())
    if not m:
        return None
    x1, y1, x2, y2 = map(int, m.groups())
    return (x1 + x2) // 2, (y1 + y2) // 2


def click_back_and_view_chargers(*, check_errors: bool = False) -> None:
    """Clicks the back arrow on 'Select a charger', then clicks 'View Chargers'."""
    if not _REOPEN_LOCK.acquire(blocking=False):
        return
    try:
        w, h = get_device_size()

        # 1. Tap top-left back arrow on "Select a charger" screen
        back_center = None
        try:
            _run_adb(["shell", "uiautomator", "dump", "/sdcard/window_dump.xml"], text=True, check=True)
            res = _run_adb(["shell", "cat", "/sdcard/window_dump.xml"], text=True, check=True)
            root = ET.fromstring(res.stdout)
            for node in root.iter("node"):
                desc = (node.attrib.get("content-desc") or "").strip().lower()
                if "navigate up" in desc or "back" in desc:
                    back_center = _parse_bounds_center(node.attrib.get("bounds", ""))
                    if back_center:
                        break
        except Exception:
            back_center = None

        if back_center is None:
            back_center = (int(w * 0.06), int(h * 0.045))

        bx, by = back_center
        _run_adb(["shell", "input", "tap", str(bx), str(by)], check=True)
        print(f"Tapped back arrow at ({bx}, {by})")
        time.sleep(REOPEN_WAIT_SECONDS)
        if check_errors:
            while dismiss_volley_error_if_present(reopen_after_ok=False):
                pass

        # 2. Tap "View Chargers" button on the station detail screen
        view_center = None
        try:
            _run_adb(["shell", "uiautomator", "dump", "/sdcard/window_dump.xml"], text=True, check=True)
            res = _run_adb(["shell", "cat", "/sdcard/window_dump.xml"], text=True, check=True)
            root = ET.fromstring(res.stdout)
            for node in root.iter("node"):
                text = (node.attrib.get("text") or "").strip().lower()
                desc = (node.attrib.get("content-desc") or "").strip().lower()
                if "view chargers" in text or "view chargers" in desc:
                    view_center = _parse_bounds_center(node.attrib.get("bounds", ""))
                    if view_center:
                        break
        except Exception:
            view_center = None

        if view_center is None:
            view_center = (int(w * 0.50), int(h * 0.455))

        vx, vy = view_center
        _run_adb(["shell", "input", "tap", str(vx), str(vy)], check=True)
        print(f"Tapped View Chargers at ({vx}, {vy})")
        time.sleep(REOPEN_WAIT_SECONDS)
        if check_errors:
            while dismiss_volley_error_if_present(reopen_after_ok=False):
                pass
    finally:
        _REOPEN_LOCK.release()


def dismiss_volley_error_if_present(*, reopen_after_ok: bool = True) -> bool:
    """Checks for the Volley ServerError dialog and taps OK if present."""
    try:
        _run_adb(["shell", "uiautomator", "dump", "/sdcard/window_dump.xml"], text=True, check=True)
        res = _run_adb(["shell", "cat", "/sdcard/window_dump.xml"], text=True, check=True)
        xml_text = res.stdout
        if "com.android.volley.ServerError" not in xml_text:
            return False

        root = ET.fromstring(xml_text)
        ok_center = None
        for node in root.iter("node"):
            text = (node.attrib.get("text") or "").strip()
            if text.upper() == "OK":
                ok_center = _parse_bounds_center(node.attrib.get("bounds", ""))
                if ok_center:
                    break

        if ok_center is None:
            w, h = get_device_size()
            ok_center = (int(w * 0.80), int(h * 0.77))

        x, y = ok_center
        _run_adb(["shell", "input", "tap", str(x), str(y)], check=True)
        print(f"Dismissed Volley ServerError dialog by tapping OK at ({x}, {y})")
        time.sleep(1.0)
        if reopen_after_ok and ENABLE_REOPEN_VIEW_CHARGERS:
            click_back_and_view_chargers(check_errors=False)
        return True
    except Exception as exc:
        print(f"[WARN] Could not check/dismiss Volley error dialog: {exc}")
        return False


def _error_watcher_loop() -> None:
    """Continuously checks every second for Volley ServerError and taps OK."""
    while not _STOP_WATCHER.is_set():
        dismiss_volley_error_if_present(reopen_after_ok=True)
        _STOP_WATCHER.wait(ERROR_CHECK_INTERVAL_SECONDS)


def start_error_watcher() -> threading.Thread:
    thread = threading.Thread(target=_error_watcher_loop, name="volley-error-watcher", daemon=True)
    thread.start()
    return thread


def refresh_screen() -> None:
    """Drags down on the Gentari charger list to trigger pull-to-refresh."""
    w, h = get_device_size()
    x = int(w * 0.50)
    y_start = int(h * 0.24)
    y_end = int(h * 0.78)
    duration_ms = 700

    _run_adb(
        [
            "shell",
            "input",
            "swipe",
            str(x),
            str(y_start),
            str(x),
            str(y_end),
            str(duration_ms),
        ],
        check=True,
    )
    time.sleep(REFRESH_WAIT_SECONDS)
    while dismiss_volley_error_if_present(reopen_after_ok=True):
        pass


def try_ocr_header(img: Image.Image) -> tuple[str, str]:
    """Optional OCR for top-left clock and 'Last updated' line."""
    try:
        import pytesseract  # type: ignore
    except ImportError:
        return "", ""

    w, h = img.size
    clock_crop = img.crop((0, 0, int(w * 0.16), int(h * 0.045)))
    upd_crop = img.crop((int(w * 0.22), int(h * 0.065), int(w * 0.78), int(h * 0.105)))

    clock_txt = re.sub(r"\s+", " ", pytesseract.image_to_string(clock_crop)).strip()
    upd_txt = re.sub(r"\s+", " ", pytesseract.image_to_string(upd_crop)).strip()
    upd_txt = re.sub(r"^Last updated at\s*", "", upd_txt, flags=re.I).strip()
    return clock_txt, upd_txt


def delete_old_captures(out_dir: Path) -> None:
    """Deletes old gentari_*.png files, keeping only the newest MAX_CAPTURES."""
    # Filenames contain YYYYmmdd_HHMMSS, so sorting by name = sorting by time
    pictures = sorted(out_dir.glob("gentari_*.png"), key=lambda p: p.name, reverse=True)
    for old_picture in pictures[MAX_CAPTURES:]:
        try:
            old_picture.unlink()
            print(f"Deleted old picture: {old_picture}")
        except OSError as exc:
            print(f"[WARN] Could not delete {old_picture}: {exc}")


def capture_screen(filename: str) -> Path:
    out_dir = Path("captures")
    out_dir.mkdir(exist_ok=True)
    out_path = out_dir / filename

    res = _run_adb(["exec-out", "screencap", "-p"], check=True)
    out_path.write_bytes(res.stdout)
    print(f"Saved: {out_path}")
    delete_old_captures(out_dir)
    return out_path


def parse_screenshot(img_path: Path) -> dict:
    img = Image.open(img_path).convert("RGB")
    w, h = img.size
    arr = np.asarray(img, dtype=np.int16)

    screen_clock, last_updated = try_ocr_header(img)

    # Calibrated for the Gentari BAY 01..BAY 12 list layout
    top_y = int(h * 0.202)
    bottom_y = int(h * 0.828)
    num_bays = 12
    row_h = (bottom_y - top_y) / num_bays

    # Right-side status column (where 'CHARGING >', 'BLOCKED >', or circle sits)
    x0 = int(w * 0.76)
    x1 = int(w * 0.99)

    bays = []
    charging_count = 0
    blocked_count = 0
    available_count = 0

    for i in range(num_bays):
        bay_name = f"BAY {i + 1:02d}"
        y0 = int(top_y + i * row_h + row_h * 0.16)
        y1 = int(top_y + (i + 1) * row_h - row_h * 0.16)

        band = arr[y0:y1, x0:x1]
        r, g, b = band[:, :, 0], band[:, :, 1], band[:, :, 2]

        # Blue 'CHARGING >' pixels
        blue_mask = (b > 165) & ((b - r) > 45)
        blue_pixels = int(blue_mask.sum())

        # Red/orange/amber 'BLOCKED >' pixels (fallback check)
        red_mask = (r > 175) & ((r - b) > 55) & (g < 140)
        red_pixels = int(red_mask.sum())

        if blue_pixels >= 25:
            status = "CHARGING"
            charging_count += 1
        elif red_pixels >= 25:
            status = "BLOCKED"
            blocked_count += 1
        else:
            status = "AVAILABLE"
            available_count += 1

        bays.append({
            "bay": bay_name,
            "connector": "CCS 2",
            "status": status,
            "blue_pixels": blue_pixels,
            "red_pixels": red_pixels,
        })

    return {
        "screen_clock": screen_clock,
        "last_updated": last_updated,
        "app": DEFAULT_APP,
        "location": DEFAULT_LOCATION,
        "station": DEFAULT_STATION,
        "max_kw": DEFAULT_MAX_KW,
        "footer": DEFAULT_FOOTER,
        "total_bays": num_bays,
        "charging_count": charging_count,
        "available_count": available_count,
        "blocked_count": blocked_count,
        "bays": bays,
    }


def _parse_ts(ts_str: str) -> datetime | None:
    try:
        return datetime.strptime(ts_str, "%Y-%m-%d %H:%M:%S")
    except Exception:
        return None


def _calc_idle_fee_rm(idle_mins: float) -> float:
    if idle_mins <= IDLE_GRACE_MINS:
        return 0.0
    billable_mins = min(idle_mins - IDLE_GRACE_MINS, IDLE_MAX_BILLABLE_MINS)
    return round(billable_mins * IDLE_FEE_PER_MIN, 2)


def _calc_charging_cost_rm(duration_mins: float, idle_mins: float = 0.0) -> tuple[float, float, float, float]:
    est_kwh = round((max(duration_mins, 0.0) / 60.0) * EST_AVG_KW_PER_CHARGING_BAY, 2)
    charging_fee = round(est_kwh * CHARGING_FEE_PER_KWH, 2)
    idle_fee = _calc_idle_fee_rm(idle_mins)
    total_charge = round(charging_fee + idle_fee, 2)
    return est_kwh, charging_fee, idle_fee, total_charge


def _compute_bay_usage_estimates(ws_det, capture_ts: str, station: str, bays: list[dict]) -> dict[str, dict]:
    """
    Estimates how long each bay has been in its current CHARGING/BLOCKED session
    based on consecutive prior rows in Bay_Details for the same station & bay.
    """
    now_dt = _parse_ts(capture_ts)
    last_state: dict[str, tuple[str, datetime | None, datetime | None]] = {}
    # bay -> (status, session_start_dt, last_seen_dt)

    rows = list(ws_det.iter_rows(min_row=2, values_only=True))
    for r in rows:
        if not r or len(r) < 7:
            continue
        r_ts, _upd, r_loc, r_stn, r_bay, _conn, r_status = r[:7]
        if r_stn != station:
            continue
        dt = _parse_ts(str(r_ts))
        if dt is None:
            continue
        prev_status, sess_start, last_seen = last_state.get(r_bay, (None, None, None))
        if r_status in ("CHARGING", "BLOCKED"):
            if prev_status == r_status and sess_start is not None:
                # Continue session if gap isn't absurdly large (e.g. > 6 hours)
                if last_seen is not None and (dt - last_seen).total_seconds() <= 6 * 3600:
                    last_state[r_bay] = (r_status, sess_start, dt)
                else:
                    last_state[r_bay] = (r_status, dt, dt)
            else:
                last_state[r_bay] = (r_status, dt, dt)
        else:
            last_state[r_bay] = (r_status, None, None)

    estimates = {}
    for row in bays:
        bay = row["bay"]
        status = row["status"]
        if status in ("CHARGING", "BLOCKED") and now_dt is not None:
            prev_status, sess_start, last_seen = last_state.get(bay, (None, None, None))
            if prev_status == status and sess_start is not None and last_seen is not None:
                if (now_dt - last_seen).total_seconds() <= 6 * 3600:
                    mins = round((now_dt - sess_start).total_seconds() / 60.0, 1)
                    estimates[bay] = {
                        "est_mins": mins,
                        "session_start": sess_start.strftime("%Y-%m-%d %H:%M:%S"),
                        "basis": "observed_streak",
                    }
                    continue
            # First capture seeing this bay charging/blocked: lower-bound estimate = 1 interval
            est_mins = round(INTERVAL_SECONDS / 60.0, 1)
            estimates[bay] = {
                "est_mins": est_mins,
                "session_start": capture_ts,
                "basis": "min_1_interval",
            }
        else:
            estimates[bay] = {
                "est_mins": 0.0,
                "session_start": "",
                "basis": "idle",
            }
    return estimates


def _update_sessions_sheet(ws_sess, capture_ts: str, station: str, bays: list[dict], estimates: dict[str, dict]) -> dict[str, dict]:
    """
    Maintains active/completed charging sessions with a generated User_ID per bay
    from Start_Charge to End_Charge, returning per-bay cost estimates for Summary.
    """
    now_dt = _parse_ts(capture_ts)
    # Map bay -> (row_idx, user_id, start_charge_str, status) for currently OPEN sessions
    open_sessions: dict[str, tuple[int, str, str, str]] = {}

    for idx in range(2, ws_sess.max_row + 1):
        vals = [ws_sess.cell(row=idx, column=c).value for c in range(1, 13)]
        if not vals or all(v is None for v in vals):
            continue
        user_id, r_stn, r_bay, _conn, r_status, start_str, end_str = vals[:7]
        if r_stn == station and (end_str is None or str(end_str).strip() == ""):
            open_sessions[str(r_bay)] = (idx, str(user_id), str(start_str), str(r_status))

    bay_costs: dict[str, dict] = {}

    for row in bays:
        bay = row["bay"]
        conn = row["connector"]
        status = row["status"]
        est = estimates[bay]

        if status == "CHARGING":
            if bay in open_sessions:
                row_idx, user_id, start_str, _prev_status = open_sessions[bay]
                start_dt = _parse_ts(start_str) or now_dt
                dur_mins = round((now_dt - start_dt).total_seconds() / 60.0, 1) if (now_dt and start_dt) else est["est_mins"]
                est_kwh, chg_fee, idle_fee, total_fee = _calc_charging_cost_rm(dur_mins, 0.0)

                ws_sess.cell(row=row_idx, column=5, value="CHARGING")
                ws_sess.cell(row=row_idx, column=8, value=dur_mins)
                ws_sess.cell(row=row_idx, column=9, value=est_kwh)
                ws_sess.cell(row=row_idx, column=10, value=chg_fee)
                ws_sess.cell(row=row_idx, column=11, value=idle_fee)
                ws_sess.cell(row=row_idx, column=12, value=total_fee)
            else:
                start_str = est["session_start"] or capture_ts
                start_dt = _parse_ts(start_str) or now_dt
                dur_mins = round((now_dt - start_dt).total_seconds() / 60.0, 1) if (now_dt and start_dt) else round(INTERVAL_SECONDS / 60.0, 1)
                est_kwh, chg_fee, idle_fee, total_fee = _calc_charging_cost_rm(dur_mins, 0.0)
                user_id = f"USR-{bay.replace(' ', '')}-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4].upper()}"

                ws_sess.append([
                    user_id,
                    station,
                    bay,
                    conn,
                    "CHARGING",
                    start_str,
                    "",
                    dur_mins,
                    est_kwh,
                    chg_fee,
                    idle_fee,
                    total_fee,
                ])

            bay_costs[bay] = {
                "user_id": user_id,
                "duration_mins": dur_mins,
                "est_kwh": est_kwh,
                "charging_fee_rm": chg_fee,
                "idle_fee_rm": idle_fee,
                "total_charge_rm": total_fee,
            }
        else:
            if bay in open_sessions:
                row_idx, user_id, start_str, _prev_status = open_sessions[bay]
                start_dt = _parse_ts(start_str) or now_dt
                dur_mins = round((now_dt - start_dt).total_seconds() / 60.0, 1) if (now_dt and start_dt) else est["est_mins"]
                est_kwh, chg_fee, idle_fee, total_fee = _calc_charging_cost_rm(dur_mins, EST_IDLE_MINS_AFTER_END)

                ws_sess.cell(row=row_idx, column=5, value=f"ENDED ({status})")
                ws_sess.cell(row=row_idx, column=7, value=capture_ts)
                ws_sess.cell(row=row_idx, column=8, value=dur_mins)
                ws_sess.cell(row=row_idx, column=9, value=est_kwh)
                ws_sess.cell(row=row_idx, column=10, value=chg_fee)
                ws_sess.cell(row=row_idx, column=11, value=idle_fee)
                ws_sess.cell(row=row_idx, column=12, value=total_fee)

            bay_costs[bay] = {
                "user_id": "",
                "duration_mins": 0.0,
                "est_kwh": 0.0,
                "charging_fee_rm": 0.0,
                "idle_fee_rm": 0.0,
                "total_charge_rm": 0.0,
            }

    return bay_costs


def append_to_excel(capture_ts: str, image_name: str, data: dict) -> None:
    if EXCEL_PATH.exists():
        wb = openpyxl.load_workbook(EXCEL_PATH)
    else:
        wb = openpyxl.Workbook()
        ws_sum = wb.active
        ws_sum.title = "Summary"
        ws_sum.append([
            "Capture_Timestamp",
            "Screen_Clock",
            "Last_Updated_In_App",
            "App",
            "Location",
            "Station",
            "Max_kW",
            "Charging_Bays",
            "Available_Bays",
            "Blocked_Bays",
            "Total_Bays",
            "Est_Total_Charging_Mins",
            "Est_Avg_Charging_Mins_Per_Active_Bay",
            "Est_Charging_Fee_RM",
            "Est_Idle_Fee_RM",
            "Est_Total_Charge_RM",
            "Footer_Note",
            "Image_File",
        ])

        ws_det = wb.create_sheet("Bay_Details")
        ws_det.append([
            "Capture_Timestamp",
            "Last_Updated_In_App",
            "Location",
            "Station",
            "Bay",
            "Connector",
            "Status",
            "Est_Usage_Mins",
            "Est_Session_Start",
            "Est_Basis",
            "Blue_Pixels",
            "Red_Pixels",
            "Image_File",
        ])

    ws_sum = wb["Summary"]
    ws_det = wb["Bay_Details"]

    if "Sessions" not in wb.sheetnames:
        ws_sess = wb.create_sheet("Sessions")
        ws_sess.append([
            "User_ID",
            "Station",
            "Bay",
            "Connector",
            "Status",
            "Start_Charge",
            "End_Charge",
            "Duration_Mins",
            "Est_kWh",
            "Est_Charging_Fee_RM",
            "Est_Idle_Fee_RM",
            "Est_Total_Charge_RM",
        ])
    else:
        ws_sess = wb["Sessions"]

    # Upgrade headers if an older workbook exists without estimation columns
    if ws_sum.max_row >= 1 and "Est_Total_Charging_Mins" not in [c.value for c in ws_sum[1]]:
        ws_sum.cell(row=1, column=12, value="Est_Total_Charging_Mins")
        ws_sum.cell(row=1, column=13, value="Est_Avg_Charging_Mins_Per_Active_Bay")
        ws_sum.cell(row=1, column=14, value="Footer_Note")
        ws_sum.cell(row=1, column=15, value="Image_File")

    if ws_sum.max_row >= 1 and "Est_Total_Charge_RM" not in [c.value for c in ws_sum[1]]:
        ws_sum.cell(row=1, column=14, value="Est_Charging_Fee_RM")
        ws_sum.cell(row=1, column=15, value="Est_Idle_Fee_RM")
        ws_sum.cell(row=1, column=16, value="Est_Total_Charge_RM")
        ws_sum.cell(row=1, column=17, value="Footer_Note")
        ws_sum.cell(row=1, column=18, value="Image_File")

    if ws_det.max_row >= 1 and "Est_Usage_Mins" not in [c.value for c in ws_det[1]]:
        ws_det.cell(row=1, column=8, value="Est_Usage_Mins")
        ws_det.cell(row=1, column=9, value="Est_Session_Start")
        ws_det.cell(row=1, column=10, value="Est_Basis")
        ws_det.cell(row=1, column=11, value="Blue_Pixels")
        ws_det.cell(row=1, column=12, value="Red_Pixels")
        ws_det.cell(row=1, column=13, value="Image_File")

    estimates = _compute_bay_usage_estimates(ws_det, capture_ts, data["station"], data["bays"])
    bay_costs = _update_sessions_sheet(ws_sess, capture_ts, data["station"], data["bays"], estimates)

    charging_mins = [
        estimates[r["bay"]]["est_mins"]
        for r in data["bays"]
        if r["status"] == "CHARGING"
    ]
    est_total_charging_mins = round(sum(charging_mins), 1)
    est_avg_charging_mins = round(sum(charging_mins) / len(charging_mins), 1) if charging_mins else 0.0

    est_charging_fee_rm = round(sum(bay_costs[r["bay"]]["charging_fee_rm"] for r in data["bays"]), 2)
    est_idle_fee_rm = round(sum(bay_costs[r["bay"]]["idle_fee_rm"] for r in data["bays"]), 2)
    est_total_charge_rm = round(sum(bay_costs[r["bay"]]["total_charge_rm"] for r in data["bays"]), 2)

    ws_sum.append([
        capture_ts,
        data["screen_clock"],
        data["last_updated"],
        data["app"],
        data["location"],
        data["station"],
        data["max_kw"],
        data["charging_count"],
        data["available_count"],
        data["blocked_count"],
        data["total_bays"],
        est_total_charging_mins,
        est_avg_charging_mins,
        est_charging_fee_rm,
        est_idle_fee_rm,
        est_total_charge_rm,
        data["footer"],
        image_name,
    ])

    for row in data["bays"]:
        est = estimates[row["bay"]]
        ws_det.append([
            capture_ts,
            data["last_updated"],
            data["location"],
            data["station"],
            row["bay"],
            row["connector"],
            row["status"],
            est["est_mins"],
            est["session_start"],
            est["basis"],
            row["blue_pixels"],
            row["red_pixels"],
            image_name,
        ])

    wb.save(EXCEL_PATH)
    print(
        f"Logged -> Charging: {data['charging_count']} | "
        f"Available: {data['available_count']} | Blocked: {data['blocked_count']} | "
        f"Est Charging Mins: {est_total_charging_mins} (avg {est_avg_charging_mins}) | "
        f"Est Charge: RM {est_total_charge_rm:.2f} "
        f"-> {EXCEL_PATH}"
    )


def run_once() -> None:
    subprocess.run([ADB, "connect", TARGET], check=True)
    if ENABLE_AUTO_REFRESH:
        refresh_screen()
    now = datetime.now()
    ts_file = now.strftime("%Y%m%d_%H%M%S")
    ts_read = now.strftime("%Y-%m-%d %H:%M:%S")
    filename = f"gentari_{ts_file}.png"

    img_path = capture_screen(filename)
    data = parse_screenshot(img_path)
    append_to_excel(ts_read, filename, data)


if __name__ == "__main__":
    start_error_watcher()
    try:
        while True:
            try:
                run_once()
            except Exception as exc:
                print(f"[WARN] Cycle failed: {exc}")
            time.sleep(INTERVAL_SECONDS)
    finally:
        _STOP_WATCHER.set()
