# Radio & Alarm: the laptop client

The warehouse laptop is behind the router, so it opens an **outbound** WebSocket to SnappySjaak and keeps it open. A button in **SnappySjaak → Radio & Alarm** goes to the laptop at once.

`radio_client.py` writes the command into `alarms.db`, the same rows the Streamlit page writes. AlarmEngine.py and RadioEngine.py play it as before. They are not changed.

- `alarms.db` on the laptop stays the one source of truth. Nothing is moved.
- Before its first write of a day, the client copies it to `backup\alarms-YYYYMMDD-HHMM.db`. The last 30 copies are kept.
- The Streamlit page can keep running next to it.

## 1. Render: the shared secret

1. Make a long random value, for example in PowerShell:
   `[Convert]::ToBase64String((1..32 | % { Get-Random -Max 256 }))`
2. In the Render dashboard, open the snappysjaak-shadow service, then Environment. Add `RADIO_TOKEN` = that value, then Save. The service restarts.
3. Give users access in SnappySjaak under **Users** with the permission `radio:view`. Admins have it already.

## 2. The laptop

1. Copy `radio_client.py` and `requirements-client.txt` into the radio folder (`C:\radio`), next to `alarms.db`.
2. Install the one library into the radio's venv:
   ```
   cd C:\radio
   warehouse_env\Scripts\activate
   pip install -r requirements-client.txt
   ```
3. Make `C:\radio\.env`:
   ```
   RADIO_URL=wss://<your-app>.onrender.com/ws/radio
   RADIO_TOKEN=<the same value as on Render>
   ```
4. Test it with `py radio_client.py`. It should say `Connected to wss://...`. The page then shows **Laptop online**, with your 14 alarms and 10 stations.
5. Log file: `C:\radio\radio_client.log` (5 × 1 MB kept).

### With run.bat

Add one line to the radio's `run.bat`, after the RadioEngine line:
```
start "RadioClient" cmd /k py radio_client.py
```

### Or start it at boot: Windows Task Scheduler

Open Task Scheduler and choose Create Task:
- **General:** name `Radio client`, and tick "Run whether user is logged on or not".
- **Triggers:** At startup, delayed 30 seconds.
- **Actions:** Start a program.
  - Program: `C:\radio\warehouse_env\Scripts\python.exe`
  - Arguments: `radio_client.py`
  - Start in: `C:\radio`
- **Settings:** "If the task fails, restart every 1 minute", up to 999 times. Untick "Stop the task if it runs longer than".

The client reconnects by itself (1 → 30 s), so it survives Render restarts and internet drops.

### Linux (systemd)

`/etc/systemd/system/radio-client.service`:
```
[Unit]
Description=Radio & Alarm client (SnappySjaak)
After=network-online.target
Wants=network-online.target

[Service]
WorkingDirectory=/opt/radio
ExecStart=/opt/radio/venv/bin/python radio_client.py
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
```
Then run `sudo systemctl daemon-reload && sudo systemctl enable --now radio-client`, and follow the log with `journalctl -u radio-client -f`.

## Messages (for reference)

- **Command** (Render → laptop): `{"id": "<uuid>", "action": "...", "value": ...}`
- **Reply** (laptop → Render): `{"id": "<same>", "ok": true/false, "state": {"playing", "station", "volume", "alarm": "HH:MM" or null, ...}, "error": null or "...", "snapshot": {...}}`
- **Heartbeat** (laptop → Render, every 20 s): `{"type": "heartbeat", "state": ..., "snapshot": ...}`

Actions:
- `play`, `stop`, `volume` (`"+5"` / `"-5"` / `{"set": n}`), `station` (preset slot or URL);
- `save_preset`, `save_schedule`;
- `set_alarm`, `update_alarm`, `toggle_alarm`, `cancel_alarm` (off, not deleted), `delete_alarm`;
- `save_event`, `update_event`, `toggle_event`, `delete_event`;
- `emergency` (`on` / `off`), `upload_audio` (mp3 / wav, at most 8 MB), `snapshot`.

The server answers 409 when the laptop is offline, and 424 when it gives no answer within 5 s.
