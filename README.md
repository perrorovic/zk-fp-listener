# ZK Fingerprint Listener

Listens for attendance events from a ZKTeco fingerprint device and exposes a small Flask web service for health checks, time sync, and attendance export. Tested with X105 and X609 devices.

## Getting Started

This project requires Python, pip, and venv.

1. Go to this project directory
2. Create a Python venv: `python -m venv venv`
3. Activate the venv: `source venv/bin/activate` (pick the activate script for your shell)
4. Install dependencies: `pip install -r requirements.txt`
5. Copy `.env.example` to `.env` and fill in the values (optional — see notes below)
6. In `listener.py`, replace the `example-sn-*` placeholders in `start_flask_server()` with your device serial numbers (see [Flask web service](#flask-web-service) below)

How to run the program (make sure the venv is active):

```
python listener.py --ip <device-ip>
```

- `--ip` is required: the IP address of the fingerprint device
- `--port` is optional: the device port (default: `4370`)

Alternatively, run it as a systemd service so it starts automatically (required for a server).

### Setup as a systemd service

This could be improved with a shell script, but this will do for now:

1. Edit `listener.service` so `WorkingDirectory` and `ExecStart` point to the right places. Replace each `/...` and `<working-directory>` with the absolute path (use `readlink -f <file/dir>` to find it) and set the device IP:
```
WorkingDirectory=/.../zk-fp-listener
ExecStart=/.../venv/bin/python -u /.../listener.py --ip <device-ip>
```
2. Copy the service file to the system:
```
sudo cp listener.service /etc/systemd/system/zk-fp-listener.service
```
3. Enable and start the service:
```
sudo systemctl enable --now zk-fp-listener.service
```

## Flask web service

This runs as a separate thread inside the application, listening on `0.0.0.0`. The port is chosen by the connected device's serial number — the mapping lives in `start_flask_server()` in `listener.py`, so replace the placeholder serials with your own:

| Serial number | Port |
|---|---|
| `example-sn-1` | `4370` |
| `example-sn-2` | `4371` |
| Unknown device | `4339` (debugging port) |

If your device's serial is not in the mapping yet, the server falls back to the debugging port — hit `/device-status` there to read the serial number, then add it to the mapping.

Some routes require `.env` to be set up properly. The application will not crash on an incorrect/missing setup, but those features will be unavailable.

### Routes

`/health` - Health check for the Flask web service

`/device-status` - Returns full device information, including what the device/application is currently doing

`/sync-time` - Syncs the fingerprint hardware time with the host machine time (Asia/Jakarta, UTC+7)

`/export-attendance` - Exports attendance from the hardware, post-processes it into a proper .xlsx format, then pushes it to WhatsApp via a third party (Woo-wa)

## Development Notes

- The fingerprint machine only listens on 1 port and is restricted to 1 connection, so make sure every connection is closed gracefully
- Move this into Docker compose to manage it easily. Known issue: the container host network issues
