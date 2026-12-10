"""
radio_client.py -- the warehouse laptop's link to SnappySjaak (Radio & Alarm).

The laptop is behind the router, so it opens an OUTBOUND WebSocket to
wss://<app>.onrender.com/ws/radio and keeps it open. A button pressed in
SnappySjaak comes in here at once; this script writes it into alarms.db -- the
same rows the Streamlit page (radioalarm.py) writes -- and AlarmEngine.py /
RadioEngine.py, which are NOT changed, do the rest as they always did.

alarms.db stays the one source of truth: nothing is moved or migrated. Before
its first write of a day this script makes a copy in backup\\ (last 30 kept).

Put it next to alarms.db (C:\\radio) and run it with the same venv:
    py radio_client.py
Settings (environment or a .env file next to this script):
    RADIO_URL    wss://<app>.onrender.com/ws/radio
    RADIO_TOKEN  the same secret as RADIO_TOKEN on Render
    RADIO_DB     optional, default alarms.db next to this script
"""

import asyncio
import base64
import datetime
import json
import logging
import os
import re
import sqlite3
import sys
import threading
from logging.handlers import RotatingFileHandler
from pathlib import Path

import websockets

BASE_DIR = Path(__file__).resolve().parent
DAY_KEYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"]
PLAY_ORDERS = ["music_then_voice", "voice_then_music"]
DEFAULT_RADIO_STREAM = "https://stream.live.vc.bbcmedia.co.uk/bbc_radio_one"
HEARTBEAT_SECONDS = 20
MAX_BACKOFF_SECONDS = 30
MAX_AUDIO_BYTES = 8 * 1024 * 1024
BACKUPS_KEPT = 30
TIME_RE = re.compile(r"^([01]\d|2[0-3]):[0-5]\d$")
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


# -----------------------------
# SETTINGS + LOG
# -----------------------------
def load_env_file(path: Path):
    """KEY=value lines of a .env file; the real environment wins."""
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


load_env_file(BASE_DIR / ".env")
RADIO_URL = os.environ.get("RADIO_URL", "").strip()
RADIO_TOKEN = os.environ.get("RADIO_TOKEN", "").strip()
DB_FILE = Path(os.environ.get("RADIO_DB", "").strip() or (BASE_DIR / "alarms.db"))
AUDIO_DIR = DB_FILE.parent / "audio"
BACKUP_DIR = DB_FILE.parent / "backup"

log = logging.getLogger("radio_client")
log.setLevel(logging.INFO)
_formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
_console = logging.StreamHandler(sys.stdout)
_console.setFormatter(_formatter)
log.addHandler(_console)
_file = RotatingFileHandler(BASE_DIR / "radio_client.log", maxBytes=1024 * 1024, backupCount=5, encoding="utf-8")
_file.setFormatter(_formatter)
log.addHandler(_file)

# One write at a time from this script (Streamlit / the engines use their own
# connections; sqlite's busy_timeout makes them wait for each other).
_db_lock = threading.Lock()
_last_backup_day = None


# -----------------------------
# DATABASE
# -----------------------------
def db():
    if not DB_FILE.exists():
        raise RuntimeError(f"{DB_FILE} not found -- put radio_client.py next to alarms.db (or set RADIO_DB)")
    conn = sqlite3.connect(str(DB_FILE), timeout=5, check_same_thread=False)
    conn.execute("PRAGMA busy_timeout=5000;")
    return conn


def backup_if_due():
    """A copy of alarms.db before the first write of the day (last 30 kept)."""
    global _last_backup_day
    today = datetime.date.today()
    if _last_backup_day == today:
        return
    BACKUP_DIR.mkdir(exist_ok=True)
    target = BACKUP_DIR / f"alarms-{datetime.datetime.now():%Y%m%d-%H%M}.db"
    source = db()
    try:
        dest = sqlite3.connect(str(target))
        try:
            source.backup(dest)
        finally:
            dest.close()
    finally:
        source.close()
    _last_backup_day = today
    log.info("Backup made: %s", target)
    copies = sorted(BACKUP_DIR.glob("alarms-*.db"))
    for old in copies[:-BACKUPS_KEPT]:
        try:
            old.unlink()
        except OSError:
            pass


def write(sql_steps):
    """Run [(sql, params), ...] in one transaction (after the day's backup)."""
    with _db_lock:
        backup_if_due()
        conn = db()
        try:
            cursor = conn.cursor()
            for sql, params in sql_steps:
                cursor.execute(sql, params)
            conn.commit()
            return cursor.lastrowid
        finally:
            conn.close()


def read_all():
    conn = db()
    try:
        c = conn.cursor()
        c.execute("SELECT playing, desired_url, override_url, volume, source FROM radio_state WHERE id=1")
        row = c.fetchone() or (0, "", "", 70, "manual")
        radio = {
            "playing": bool(int(row[0] or 0)),
            "desired_url": row[1] or "",
            "override_url": row[2] or "",
            "volume": int(row[3] or 70),
            "source": row[4] or "manual",
        }
        c.execute("SELECT slot, name, url FROM radio_presets ORDER BY slot")
        found = {slot: (name or "", url or "") for slot, name, url in c.fetchall()}
        presets = [
            {"slot": slot, "name": found.get(slot, (f"Preset {slot}", ""))[0] or f"Preset {slot}", "url": found.get(slot, ("", ""))[1]}
            for slot in range(1, 11)
        ]
        c.execute("""
            SELECT id, name, zone, start_time, duration, music, voice, play_order,
                   volume, priority, enabled, triggered, days
            FROM alarms ORDER BY start_time
        """)
        alarms = [
            {
                "id": r[0], "name": r[1] or "", "zone": r[2] or "", "start_time": r[3] or "", "duration": int(r[4] or 15),
                "music": r[5] or None, "voice": r[6] or None, "play_order": r[7] or "music_then_voice",
                "volume": float(r[8] if r[8] is not None else 1.0), "priority": bool(r[9]), "enabled": bool(r[10]),
                "triggered": bool(r[11]), "days": [d for d in (r[12] or "").split(",") if d],
            }
            for r in c.fetchall()
        ]
        c.execute("""
            SELECT id, name, zone, event_date, start_time, duration, music, voice,
                   play_order, volume, priority, enabled, triggered
            FROM events ORDER BY event_date, start_time
        """)
        events = [
            {
                "id": r[0], "name": r[1] or "", "zone": r[2] or "", "event_date": r[3] or "", "start_time": r[4] or "",
                "duration": int(r[5] or 15), "music": r[6] or None, "voice": r[7] or None,
                "play_order": r[8] or "music_then_voice", "volume": float(r[9] if r[9] is not None else 1.0),
                "priority": bool(r[10]), "enabled": bool(r[11]), "triggered": bool(r[12]),
            }
            for r in c.fetchall()
        ]
        c.execute("SELECT day_key, enabled, start_time, stop_time, stream_url, volume FROM radio_schedule")
        by_day = {r[0]: r for r in c.fetchall()}
        schedule = []
        for day in DAY_KEYS:
            r = by_day.get(day, (day, 0, "08:00", "17:00", "", 70))
            schedule.append({"day": day, "enabled": bool(r[1]), "start": r[2] or "08:00", "stop": r[3] or "17:00", "url": r[4] or "", "volume": int(r[5] or 70)})
        c.execute("SELECT trigger FROM emergency WHERE id=1")
        row = c.fetchone()
        emergency = bool(row and row[0] == 1)
    finally:
        conn.close()
    audio = []
    if AUDIO_DIR.exists():
        for path in sorted(AUDIO_DIR.iterdir()):
            if path.is_file() and path.suffix.lower() in (".mp3", ".wav"):
                audio.append({"name": path.name, "size": path.stat().st_size})
    return radio, presets, alarms, events, schedule, emergency, audio


def next_alarm(alarms, events):
    """The next enabled alarm / event from now: (HH:MM, YYYY-MM-DD, name)."""
    now = datetime.datetime.now()
    now_hm = now.strftime("%H:%M")
    for ahead in range(0, 8):
        day = now.date() + datetime.timedelta(days=ahead)
        key = DAY_KEYS[day.weekday()]
        found = []
        for alarm in alarms:
            if alarm["enabled"] and key in alarm["days"] and (ahead > 0 or (alarm["start_time"] >= now_hm and not alarm["triggered"])):
                found.append((alarm["start_time"], alarm["name"]))
        for event in events:
            if event["enabled"] and event["event_date"] == day.isoformat() and (ahead > 0 or (event["start_time"] >= now_hm and not event["triggered"])):
                found.append((event["start_time"], event["name"]))
        if found:
            start, name = min(found)
            return start, day.isoformat(), name
    return None, None, None


def build_snapshot():
    radio, presets, alarms, events, schedule, emergency, audio = read_all()
    station = next((p["name"] for p in presets if p["url"] and p["url"] == radio["desired_url"]), "")
    alarm_time, alarm_day, alarm_name = next_alarm(alarms, events)
    state = {
        "playing": radio["playing"],
        "station": station or (radio["desired_url"] and "Custom URL") or "",
        "station_url": radio["desired_url"],
        "volume": radio["volume"],
        "source": radio["source"],
        "override": radio["override_url"],
        "emergency": emergency,
        "alarm": alarm_time,
        "alarm_day": alarm_day,
        "alarm_name": alarm_name,
        "laptop_time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    return {
        "state": state,
        "presets": presets,
        "alarms": alarms,
        "events": events,
        "schedule": schedule,
        "audio": audio,
        "radio": radio,
    }


# -----------------------------
# CHECKS
# -----------------------------
def want_time(value, field="time"):
    value = str(value or "").strip()
    if not TIME_RE.match(value):
        raise ValueError(f"{field} must be HH:MM")
    return value


def want_audio_name(value):
    """A file name in audio\\ (no folders); None for none."""
    value = str(value or "").strip()
    if not value:
        return None
    if value != Path(value).name or value.startswith("."):
        raise ValueError(f"bad audio file name: {value}")
    return value


def clamp(value, low, high, cast=int):
    return max(low, min(high, cast(value)))


def station_url(value, presets):
    """A preset slot (1-10) or a stream URL."""
    if isinstance(value, dict):
        value = value.get("slot") or value.get("url")
    if isinstance(value, (int, float)) or (isinstance(value, str) and value.strip().isdigit()):
        slot = int(value)
        preset = next((p for p in presets if p["slot"] == slot), None)
        if not preset or not preset["url"]:
            raise ValueError(f"preset {slot} has no URL")
        return preset["url"]
    url = str(value or "").strip()
    if not re.match(r"^https?://", url, re.I):
        raise ValueError("a station is a preset slot or an http(s) URL")
    return url


def alarm_fields(value, event=False):
    """The alarm / event fields in the Streamlit page's column order."""
    if not isinstance(value, dict):
        raise ValueError("the alarm's fields are missing")
    name = str(value.get("name") or ("Event" if event else "Alarm")).strip()[:120]
    zone = str(value.get("zone") or "Receiving").strip()[:60]
    start = want_time(value.get("start_time"), "start time")
    duration = clamp(value.get("duration") or 15, 1, 300)
    music = want_audio_name(value.get("music"))
    voice = want_audio_name(value.get("voice"))
    order = value.get("play_order") or "music_then_voice"
    if order not in PLAY_ORDERS:
        raise ValueError("play order must be music_then_voice or voice_then_music")
    volume = clamp(value.get("volume") if value.get("volume") is not None else 1.0, 0.0, 1.0, float)
    priority = 1 if value.get("priority", True) else 0
    enabled = 1 if value.get("enabled", True) else 0
    if event:
        event_date = str(value.get("event_date") or "").strip()
        if not DATE_RE.match(event_date):
            raise ValueError("event date must be YYYY-MM-DD")
        return (name, zone, event_date, start, duration, music, voice, order, volume, priority, enabled)
    days = value.get("days")
    if isinstance(days, str):
        days = [d for d in days.split(",") if d]
    days = [d for d in DAY_KEYS if d in (days or [])]
    return (name, zone, start, duration, music, voice, order, volume, priority, enabled, ",".join(days))


def want_id(value):
    raw = value.get("id") if isinstance(value, dict) else value
    try:
        return int(raw)
    except (TypeError, ValueError):
        raise ValueError("id is missing")


# -----------------------------
# COMMANDS (each = what the Streamlit page does)
# -----------------------------
_last_url = ""


def cmd_snapshot(value, snap):
    return None


def cmd_play(value, snap):
    global _last_url
    value = value if isinstance(value, dict) else ({"url": value} if value else {})
    url = (value.get("url") or "").strip() if isinstance(value.get("url"), str) else ""
    if value.get("slot"):
        url = station_url(value.get("slot"), snap["presets"])
    url = url or snap["radio"]["desired_url"] or _last_url or next((p["url"] for p in snap["presets"] if p["url"]), "") or DEFAULT_RADIO_STREAM
    volume = clamp(value.get("volume") if value.get("volume") is not None else snap["radio"]["volume"], 0, 100)
    # set_radio_play(): manual play
    write([("UPDATE radio_state SET playing=1, desired_url=?, volume=?, source='manual' WHERE id=1", (url, volume))])
    _last_url = url


def cmd_stop(value, snap):
    global _last_url
    _last_url = snap["radio"]["desired_url"] or _last_url
    # stop_radio_all()
    write([("UPDATE radio_state SET playing=0, desired_url='', override_url='', source='manual' WHERE id=1", ())])


def cmd_volume(value, snap):
    current = snap["radio"]["volume"]
    if isinstance(value, dict):
        target = value["set"] if "set" in value else current + int(value.get("delta") or 0)
    elif isinstance(value, str) and value.strip()[:1] in "+-":
        target = current + int(value.strip())
    elif value is None:
        raise ValueError("volume: give +n, -n or {set: n}")
    else:
        target = int(value)
    write([("UPDATE radio_state SET volume=? WHERE id=1", (clamp(target, 0, 100),))])


def cmd_station(value, snap):
    """Pick a station = play it (the volume stays)."""
    global _last_url
    url = station_url(value, snap["presets"])
    write([("UPDATE radio_state SET playing=1, desired_url=?, source='manual' WHERE id=1", (url,))])
    _last_url = url


def cmd_save_preset(value, snap):
    slot = clamp(value.get("slot"), 1, 10)
    name = str(value.get("name") or f"Preset {slot}").strip()[:80]
    url = str(value.get("url") or "").strip()
    if url and not re.match(r"^https?://", url, re.I):
        raise ValueError("the stream URL must start with http:// or https://")
    write([("REPLACE INTO radio_presets (slot, name, url) VALUES (?, ?, ?)", (slot, name, url))])


def cmd_save_schedule(value, snap):
    days = value.get("days") if isinstance(value, dict) else value
    if not isinstance(days, list) or not days:
        raise ValueError("the weekly timer's days are missing")
    old = {d["day"]: d for d in snap["schedule"]}
    steps = []
    for entry in days:
        day = entry.get("day")
        if day not in DAY_KEYS:
            raise ValueError(f"unknown day {day}")
        enabled = 1 if entry.get("enabled") else 0
        start = want_time(entry.get("start"), f"{day} start")
        stop = want_time(entry.get("stop"), f"{day} stop")
        url = str(entry.get("url") or "").strip()
        volume = clamp(entry.get("volume") if entry.get("volume") is not None else 70, 0, 100)
        before = old.get(day) or {}
        changed = (bool(before.get("enabled")) != bool(enabled) or before.get("start") != start
                   or before.get("stop") != stop or (before.get("url") or "") != url)
        if changed:
            # As the Streamlit page's REPLACE: the day starts fresh (its
            # last start / stop keys cleared) -- only for a changed day.
            steps.append(("""
                UPDATE radio_schedule SET enabled=?, start_time=?, stop_time=?, stream_url=?, volume=?,
                       last_start_key='', last_stop_key='' WHERE day_key=?
            """, (enabled, start, stop, url, volume, day)))
        else:
            steps.append(("UPDATE radio_schedule SET volume=? WHERE day_key=?", (volume, day)))
    write(steps)


def cmd_set_alarm(value, snap):
    if isinstance(value, str):
        # Just a time: an alarm every day with the school bell (when there).
        bell = "school-bell-199584.mp3" if (AUDIO_DIR / "school-bell-199584.mp3").exists() else None
        value = {"name": f"Alarm {value}", "start_time": value, "music": bell, "days": DAY_KEYS}
    data = alarm_fields(value)
    # save_alarm()
    return {"id": write([("""
        INSERT INTO alarms (name, zone, start_time, duration, music, voice, play_order, volume,
                            priority, enabled, days, triggered)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)
    """, data)])}


def cmd_update_alarm(value, snap):
    alarm_id = want_id(value)
    data = alarm_fields(value)
    # update_alarm(): triggered back to 0
    write([("""
        UPDATE alarms SET name=?, zone=?, start_time=?, duration=?, music=?, voice=?,
                          play_order=?, volume=?, priority=?, enabled=?, days=?, triggered=0
        WHERE id=?
    """, data + (alarm_id,))])


def cmd_delete_alarm(value, snap):
    write([("DELETE FROM alarms WHERE id=?", (want_id(value),))])


def cmd_toggle_alarm(value, snap):
    write([("UPDATE alarms SET enabled=? WHERE id=?", (1 if value.get("enabled") else 0, want_id(value)))])


def cmd_cancel_alarm(value, snap):
    """Off, not deleted (turn it on again any time)."""
    write([("UPDATE alarms SET enabled=0 WHERE id=?", (want_id(value),))])


def cmd_save_event(value, snap):
    data = alarm_fields(value, event=True)
    return {"id": write([("""
        INSERT INTO events (name, zone, event_date, start_time, duration, music, voice, play_order,
                            volume, priority, enabled, triggered)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)
    """, data)])}


def cmd_update_event(value, snap):
    event_id = want_id(value)
    data = alarm_fields(value, event=True)
    write([("""
        UPDATE events SET name=?, zone=?, event_date=?, start_time=?, duration=?, music=?,
                          voice=?, play_order=?, volume=?, priority=?, enabled=?, triggered=0
        WHERE id=?
    """, data + (event_id,))])


def cmd_delete_event(value, snap):
    write([("DELETE FROM events WHERE id=?", (want_id(value),))])


def cmd_toggle_event(value, snap):
    write([("UPDATE events SET enabled=? WHERE id=?", (1 if value.get("enabled") else 0, want_id(value)))])


def cmd_emergency(value, snap):
    on = value in (True, 1, "1", "on", "true", "ON")
    write([("UPDATE emergency SET trigger=? WHERE id=1", (1 if on else 0,))])
    log.warning("EMERGENCY %s (from SnappySjaak)", "ON" if on else "reset")


def cmd_upload_audio(value, snap):
    name = want_audio_name(value.get("name"))
    if not name or Path(name).suffix.lower() not in (".mp3", ".wav"):
        raise ValueError("only .mp3 or .wav files")
    if not re.match(r"^[\w\-. ()]+$", name):
        raise ValueError("use letters, digits, space, - _ . ( ) in the file name")
    data = base64.b64decode(str(value.get("base64") or ""), validate=True)
    if not data:
        raise ValueError("the file is empty")
    if len(data) > MAX_AUDIO_BYTES:
        raise ValueError("the file is larger than 8 MB")
    AUDIO_DIR.mkdir(exist_ok=True)
    target = AUDIO_DIR / name
    if target.exists() and not value.get("replace"):
        raise ValueError(f"{name} is already there (tick Replace to overwrite it)")
    tmp = target.with_suffix(target.suffix + ".part")
    tmp.write_bytes(data)
    os.replace(tmp, target)
    return {"name": name, "size": len(data)}


COMMANDS = {
    "snapshot": cmd_snapshot,
    "play": cmd_play,
    "stop": cmd_stop,
    "volume": cmd_volume,
    "station": cmd_station,
    "save_preset": cmd_save_preset,
    "save_schedule": cmd_save_schedule,
    "set_alarm": cmd_set_alarm,
    "update_alarm": cmd_update_alarm,
    "delete_alarm": cmd_delete_alarm,
    "toggle_alarm": cmd_toggle_alarm,
    "cancel_alarm": cmd_cancel_alarm,
    "save_event": cmd_save_event,
    "update_event": cmd_update_event,
    "delete_event": cmd_delete_event,
    "toggle_event": cmd_toggle_event,
    "emergency": cmd_emergency,
    "upload_audio": cmd_upload_audio,
}


def run_command(message):
    """Blocking: runs in a thread. Always returns the reply."""
    command_id = message.get("id")
    action = message.get("action")
    value = message.get("value")
    reply = {"id": command_id, "ok": False, "state": None, "error": None}
    try:
        handler = COMMANDS.get(action)
        if not handler:
            raise ValueError(f"unknown action {action}")
        if action != "snapshot":
            log.info("Command %s %s", action, "" if action == "upload_audio" else json.dumps(value)[:200])
        result = handler(value if value is not None else {}, build_snapshot())
        reply["ok"] = True
        if result is not None:
            reply["result"] = result
    except Exception as error:  # noqa: BLE001 -- every error goes back to the page
        reply["error"] = str(error)
        log.warning("Command %s failed: %s", action, error)
    try:
        snap = build_snapshot()
        reply["state"] = snap["state"]
        reply["snapshot"] = snap
    except Exception as error:  # noqa: BLE001
        reply["ok"] = False
        reply["error"] = reply["error"] or f"could not read alarms.db: {error}"
    return reply


# -----------------------------
# WEBSOCKET
# -----------------------------
async def connect(url, headers):
    try:
        return await websockets.connect(url, additional_headers=headers, ping_interval=20, ping_timeout=20, max_size=16 * 1024 * 1024)
    except TypeError:
        # websockets < 13
        return await websockets.connect(url, extra_headers=headers, ping_interval=20, ping_timeout=20, max_size=16 * 1024 * 1024)


async def heartbeat(ws):
    while True:
        await asyncio.sleep(HEARTBEAT_SECONDS)
        try:
            snap = await asyncio.to_thread(build_snapshot)
            await ws.send(json.dumps({"type": "heartbeat", "state": snap["state"], "snapshot": snap}))
        except Exception as error:  # noqa: BLE001
            log.warning("Heartbeat failed: %s", error)
            return


async def handle(ws, message):
    reply = await asyncio.to_thread(run_command, message)
    await ws.send(json.dumps(reply))


async def session(url, headers):
    ws = await connect(url, headers)
    log.info("Connected to %s", url)
    beat = asyncio.create_task(heartbeat(ws))
    tasks = set()
    try:
        async for raw in ws:
            try:
                message = json.loads(raw)
            except ValueError:
                continue
            if not isinstance(message, dict) or message.get("type") == "heartbeat_ack":
                continue
            if message.get("id") and message.get("action"):
                task = asyncio.create_task(handle(ws, message))
                tasks.add(task)
                task.add_done_callback(tasks.discard)
    finally:
        beat.cancel()
        await ws.close()


async def main():
    if not RADIO_URL or not RADIO_TOKEN:
        log.error("Set RADIO_URL and RADIO_TOKEN (environment or .env next to this script).")
        sys.exit(1)
    log.info("Radio client: %s, database %s", RADIO_URL, DB_FILE)
    try:
        build_snapshot()
    except Exception as error:  # noqa: BLE001
        log.error("Cannot read %s: %s", DB_FILE, error)
        sys.exit(1)
    headers = {"Authorization": f"Bearer {RADIO_TOKEN}"}
    backoff = 1
    while True:
        started = asyncio.get_running_loop().time()
        try:
            await session(RADIO_URL, headers)
            log.warning("Connection closed")
        except Exception as error:  # noqa: BLE001
            text = str(error)
            if "401" in text:
                log.error("Refused: the RADIO_TOKEN does not match the one on Render")
            else:
                log.warning("Connection failed: %s", text)
        # A connection that held a while starts the backoff over.
        if asyncio.get_running_loop().time() - started > 60:
            backoff = 1
        log.info("Reconnecting in %s s", backoff)
        await asyncio.sleep(backoff)
        backoff = min(MAX_BACKOFF_SECONDS, backoff * 2)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log.info("Stopped")
