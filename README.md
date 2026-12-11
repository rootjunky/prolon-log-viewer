# ProLon Log Viewer

**View and trend ProLon controller logs in a browser, no Microsoft Excel needed.**

ProLon controllers export their trend log as a text file, and the usual way to view it is ProLon's
Excel template, which needs Excel and macros. This is a single offline web page that opens those logs directly,
either the raw log export (`.csv` / `.txt`) or an `.xls` template that already has data in it. You can
double-click it, or run it in Docker for the whole team.

> Not affiliated with or endorsed by ProLon. "ProLon" is used only to describe the file format this tool reads.

![Two weeks of a rooftop unit log](docs/screenshots/overview.png)

## Features

- **Opens the raw log or the filled-in `.xls` template.** It has its own parser, so no Excel or plug-ins are needed.
- **Every point at once.** There's one panel per unit (in. H₂O, °F, %, …), all on a shared, synced time axis.
- **Crosshair tooltip** with every point's value at that moment.
- **Zoom and pan:** drag across a chart, use the mouse wheel, drag the overview strip, use the arrow keys, or click 24 h / 3 d / 7 d / All.
- **Min / avg / max** for each point over the visible range, plus a count of missing or faulty readings.
- **°F / °C** toggle, and you can **rename points** (the browser remembers the names).
- **Table view**, **CSV export** of the decoded values, and **PNG export** of the charts.
- **Handles the controller's quirks:** it unwraps the circular log buffer, keeps the repeated hour at the DST fall-back in order, shades logging gaps, and drops sensor-fault values (32767).
- **No limits:** a full 1 MB log (about 19,000 records) loads in under a second, and so does a 65,000-row test log.
- **Private by design:** files are read in your browser and never uploaded.
- Light and dark themes.

| Zoomed in with the tooltip | Dark theme |
|---|---|
| ![Tooltip](docs/screenshots/tooltip.png) | ![Dark theme](docs/screenshots/dark.png) |

| Logs on the server | Table view |
|---|---|
| ![Start screen with server log list](docs/screenshots/start.png) | ![Table view](docs/screenshots/table.png) |

## Quick start

### Option 1: just open it
Download [`prolon-log-viewer.html`](prolon-log-viewer.html), double-click it, and drop a log file on the page.
Try it with [`examples/demo-rtu.csv`](examples/demo-rtu.csv), a made-up two-week rooftop unit log.

### Option 2: Docker (shared logs folder)
```bash
git clone https://github.com/rootjunky/prolon-log-viewer.git
cd prolon-log-viewer
docker compose up -d --build
```
Open `http://<host>:8088`.

- Copy ProLon exports (`.csv`, `.txt`, `.log`, `.xls`) into `./logs` on the host. They appear on the start
  screen and in the **Logs on server…** menu, newest first, with no restart needed. The folder is mounted read-only.
- Link straight to a log: `http://<host>:8088/?log=my-log.csv`
- Change the port: `PROLON_PORT=9000 docker compose up -d`
- After editing the HTML, rebuild: `docker compose up -d --build`

The container is `nginx-unprivileged` with a read-only filesystem, all capabilities dropped, and a health check
at `/healthz`. There is no backend: nginx serves the page and a JSON listing of `./logs`.

> **Security note:** anyone who can reach the port can open every log in `./logs`. That's fine on a LAN. Put a login
> in front (Cloudflare Access, NPM access list, VPN) before exposing it to the internet.

## Getting a log out of the controller

Export the trend log from ProLon's software as usual and open the resulting text file. Logs are stored on the
controller as a circular buffer: at a 10-minute interval, a 1 MB log holds about 19,000 records, or roughly
4½ months. When it's full, the oldest readings are overwritten, so export at least that often to keep a
continuous history (or use a longer interval).

## The log format

Worked out from real exports and the formulas in ProLon's template:

```
800/10-22/10-0/10-2/10-1/21-1/21-5                 <- code, then address-point for each channel
Date,Time,Duct Static - RTU-1 (RTU #10) ,Supply…    <- channel names (space-padded)
DATE,SEC,in.H20,F,F,F,F,%                          <- unit per channel
11/03/26,07:25:27,156  ,1308 ,-33   ,…             <- dd/mm/yy, HH:MM:SS, raw values
```

| Unit in log | Raw value | Shown as |
|---|---|---|
| `F` | °C × 100 | raw / 100 × 1.8 + 32 °F (or °C with the toggle) |
| `C`, `in.H20` | × 100 | raw / 100 |
| `%`, Pa, V, PSI, mA, A, Hz, kW, kWh, GPM, L/s, FPM, m/s, in, ft, mm, m, NO_UNIT, BTU/LB | × 10 | raw / 10 |
| anything else | as-is | raw |

- `32767` (any value with magnitude over 32700) means a sensor fault or no reading, and blank fields mean no sample.
  Both show as gaps.
- The records are a ring buffer. The newest data is near the top and wraps into the oldest, and the viewer starts at the
  oldest record. Date order defaults to `dd/mm/yy` and can be overridden in the toolbar.
- `.xls` templates are read from their *Imported Data* sheet. That works whether the text was imported comma- or space-delimited.

## Repository layout

| Path | What |
|---|---|
| `prolon-log-viewer.html` | The whole app: HTML, CSS and JS in one file, no dependencies |
| `Dockerfile`, `docker-compose.yml`, `nginx.conf` | Docker packaging |
| `logs/` | Mounted into the container; put your exports here (git-ignored) |
| `examples/demo-rtu.csv` | Synthetic demo log (fake data) |
| `tools/` | Dependency-free Python helpers used to reverse-engineer `.xls` logs: OLE/VBA/BIFF dump, formula decompiler |
| `docs/screenshots/` | Images for this README |

## License

[MIT](LICENSE)
