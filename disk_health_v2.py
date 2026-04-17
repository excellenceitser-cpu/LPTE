"""
Excellence IT Services — Disk Health Report Tool  (v2 — Temperature Edition)
=============================================================================
Windows-only.  Double-click to run — it will request Admin rights
automatically.  Scans all physical disks via PowerShell, generates
a premium HTML report, saves it to the Desktop, and opens it instantly.

NEW in v2
─────────
  ⚡ Single PowerShell call  →  disk info + temperature fetched together (faster)
  🌡 Temperature column      →  colour-coded badge per drive
  🔢 Disk count summary bar  →  Total / HDD / SSD / NVMe + max temp
  🚨 Temperature-aware advice →  auto warning when drive runs hot
"""

import os
import sys
import html as html_module
import ctypes
import subprocess
import json
import datetime
import re
from pathlib import Path
from string import Template


# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
HEALTH_OK       = 0
HEALTH_WARNING  = 1
HEALTH_CRITICAL = 2

TEMP_COOL     = 0   # < 40 °C
TEMP_WARM     = 1   # 40–49 °C
TEMP_HOT      = 2   # 50–59 °C
TEMP_CRITICAL = 3   # ≥ 60 °C

PS_TIMEOUT = 20   # seconds — slightly longer because more code runs inside PS

# Fastest PS startup flags (identical to FINAL)
PS_BASE = [
    "powershell",
    "-NoProfile", "-NonInteractive",
    "-ExecutionPolicy", "Bypass",
    "-WindowStyle", "Hidden",
    "-Command",
]

# ── ONE combined call: disk info + temperature ─────────────────────────────
# Get-StorageReliabilityCounter returns Temperature for drives whose drivers
# expose it (most NVMe/SSD do; some older HDDs do not → $t stays $null).
PS_PRIMARY = (
    "$disks=@(Get-PhysicalDisk -EA Stop);"
    "$r=@();"
    "foreach($d in $disks){"
    "$t=$null;"
    "try{$t=($d|Get-StorageReliabilityCounter -EA Stop).Temperature}catch{};"
    "$r+=@{"
    "FriendlyName=$d.FriendlyName;"
    "MediaType=$d.MediaType.ToString();"
    "HealthStatus=$d.HealthStatus.ToString();"
    "OperationalStatus=$d.OperationalStatus.ToString();"
    "Size=$d.Size;"
    "Temperature=$t"
    "}"
    "};"
    "$r|ConvertTo-Json -Compress"
)

PS_FALLBACK = (
    "Get-WmiObject Win32_DiskDrive "
    "| Select-Object Model,Status,Size "
    "| ConvertTo-Json -Compress"
)


# ─────────────────────────────────────────────────────────────────────────────
# ADMIN HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except OSError:
        return False


def elevate_privileges() -> None:
    print("Requesting Administrator privileges to read disk hardware...")
    ctypes.windll.shell32.ShellExecuteW(
        None, "runas", sys.executable, " ".join(sys.argv), None, 1
    )
    sys.exit()


# ─────────────────────────────────────────────────────────────────────────────
# HEALTH CLASSIFICATION
# BUG-SAFE: "unhealthy" checked BEFORE "healthy" so a dead drive never
# gets a green badge (substring trap).
# ─────────────────────────────────────────────────────────────────────────────
def classify_health(status: str) -> tuple[int, str]:
    """Return (health_level, css_badge_class) for a health status string."""
    s = status.lower()
    if any(x in s for x in ("unhealthy", "error", "bad")):
        return HEALTH_CRITICAL, "bg-red"
    if any(x in s for x in ("warning", "pred fail")):
        return HEALTH_WARNING, "bg-orange"
    if any(x in s for x in ("healthy", "ok")):
        return HEALTH_OK, "bg-green"
    return HEALTH_OK, "bg-grey"


# ─────────────────────────────────────────────────────────────────────────────
# TEMPERATURE CLASSIFICATION  (new in v2)
# ─────────────────────────────────────────────────────────────────────────────
def classify_temp(temp) -> tuple[str, str, int]:
    """Return (display_text, css_badge_class, temp_level) for a temperature."""
    if temp is None:
        return "N/A", "bg-grey", -1
    try:
        t = int(temp)
    except (TypeError, ValueError):
        return "N/A", "bg-grey", -1
    if t < 40:
        return f"{t}\u00b0C", "bg-temp-cool", TEMP_COOL      # Cool
    if t < 50:
        return f"{t}\u00b0C", "bg-temp-warm", TEMP_WARM      # Warm
    if t < 60:
        return f"{t}\u00b0C", "bg-temp-hot",  TEMP_HOT       # Hot
    return     f"{t}\u00b0C", "bg-temp-crit", TEMP_CRITICAL  # Critical


# ─────────────────────────────────────────────────────────────────────────────
# HTML SAFETY HELPER
# ─────────────────────────────────────────────────────────────────────────────
def esc(value: str) -> str:
    """Escape a user-supplied string for safe HTML embedding."""
    return html_module.escape(str(value), quote=True)


# ─────────────────────────────────────────────────────────────────────────────
# SIZE HELPER
# ─────────────────────────────────────────────────────────────────────────────
def to_gb(raw) -> float:
    try:
        return round(int(raw) / (1024 ** 3), 2)
    except (TypeError, ValueError):
        return 0.0


# ─────────────────────────────────────────────────────────────────────────────
# ROW BUILDER  — now has 6th column: Temperature
# ─────────────────────────────────────────────────────────────────────────────
def build_row(name: str, media: str, health: str, op: str,
              gb: float, temp=None) -> str:
    _, h_css = classify_health(health)
    temp_text, t_css, _ = classify_temp(temp)
    return (
        f"<tr>"
        f"<td><strong>{esc(name)}</strong></td>"
        f"<td>{esc(media)}</td>"
        f"<td><span class='badge {h_css}'>{esc(health)}</span></td>"
        f"<td>{esc(op)}</td>"
        f"<td>{gb} GB</td>"
        f"<td><span class='badge {t_css}'>{temp_text}</span></td>"
        f"</tr>\n"
    )


# ─────────────────────────────────────────────────────────────────────────────
# POWERSHELL RUNNER
# ─────────────────────────────────────────────────────────────────────────────
def run_ps(cmd: str) -> list[dict]:
    result = subprocess.run(
        PS_BASE + [cmd],
        capture_output=True,
        text=True,
        timeout=PS_TIMEOUT,
    )
    raw = result.stdout.strip()
    if not raw:
        raise RuntimeError(
            f"No output from PowerShell (exit {result.returncode}). "
            f"Stderr: {result.stderr.strip()[:300]}"
        )
    data = json.loads(raw)
    # Single-disk machines return an object instead of an array
    return [data] if isinstance(data, dict) else data


# ─────────────────────────────────────────────────────────────────────────────
# SUMMARY BAR BUILDER  (new in v2)
# ─────────────────────────────────────────────────────────────────────────────
def build_summary_bar(counts: dict, max_temp) -> str:
    if max_temp is not None:
        temp_display, _, level = classify_temp(max_temp)
        labels = {
            TEMP_COOL:     "\u2705 Cool",
            TEMP_WARM:     "\U0001f7e1 Warm",
            TEMP_HOT:      "\U0001f7e0 Hot",
            TEMP_CRITICAL: "\U0001f534 Critical!",
        }
        lbl = labels.get(level, "")
        temp_html = (
            f"<strong>{temp_display}</strong> "
            f"<span class='temp-lbl'>{lbl}</span>"
        )
    else:
        temp_html = "<strong>N/A</strong>"

    return (
        f"<div class='summary-bar'>"
        f"<span>\U0001f4be Total: <strong>{counts['total']}</strong></span>"
        f"<span>\U0001f5b4 HDD: <strong>{counts['hdd']}</strong></span>"
        f"<span>\u26a1 SSD: <strong>{counts['ssd']}</strong></span>"
        f"<span>\U0001f680 NVMe: <strong>{counts['nvme']}</strong></span>"
        f"<span>\U0001f321 Max Temp: {temp_html}</span>"
        f"</div>"
    )


# ─────────────────────────────────────────────────────────────────────────────
# DISK SCANNER
# Returns: (html_rows, worst_health, has_hdd, counts_dict, max_temp_int_or_None)
# ─────────────────────────────────────────────────────────────────────────────
def scan_disks() -> tuple:
    worst    = HEALTH_OK
    has_hdd  = False
    max_temp = None
    rows: list[str] = []
    counts = {"total": 0, "hdd": 0, "ssd": 0, "nvme": 0}

    # ── helpers ──────────────────────────────────────────────────────────────
    def _track_temp(raw_temp) -> None:
        nonlocal max_temp
        if raw_temp is None:
            return
        try:
            t = int(raw_temp)
            if max_temp is None or t > max_temp:
                max_temp = t
        except (TypeError, ValueError):
            pass

    def _track_type(media: str, name: str) -> None:
        nonlocal has_hdd
        counts["total"] += 1
        m, n = media.lower(), name.lower()
        if "nvme" in m or "nvme" in n:
            counts["nvme"] += 1
        elif "ssd" in m:
            counts["ssd"] += 1
        else:
            counts["hdd"] += 1
            has_hdd = True

    def absorb(disks: list[dict], legacy: bool = False) -> None:
        nonlocal worst
        for d in disks:
            if legacy:
                name   = d.get("Model", "Unknown")
                media  = "Standard Drive"
                health = d.get("Status", "Unknown")
                op     = health
                gb     = to_gb(d.get("Size"))
                temp   = None
            else:
                name   = d.get("FriendlyName",      "Unknown")
                media  = d.get("MediaType",          "Unspecified")
                health = d.get("HealthStatus",       "Unknown")
                op     = d.get("OperationalStatus",  "Unknown")
                gb     = to_gb(d.get("Size"))
                temp   = d.get("Temperature")   # ← new field (None if not reported)

            level, _ = classify_health(health)
            worst     = max(worst, level)
            _track_type(media, name)
            _track_temp(temp)
            rows.append(build_row(name, media, health, op, gb, temp))

    # ── try modern API first, then legacy WMI ────────────────────────────────
    try:
        absorb(run_ps(PS_PRIMARY))
    except Exception as e1:
        print(f"  [Info] Primary scan failed ({e1}), trying WMI fallback...")
        try:
            absorb(run_ps(PS_FALLBACK), legacy=True)
        except Exception as e2:
            print(f"  [Warning] WMI also failed: {e2}")
            rows.append(
                "<tr><td colspan='6' style='text-align:center;"
                "color:#e74c3c;font-weight:bold;padding:20px'>"
                "&#9888; Could not read disk data — please run as Administrator."
                "</td></tr>"
            )

    return "".join(rows), worst, has_hdd, counts, max_temp


# ─────────────────────────────────────────────────────────────────────────────
# ADVICE BUILDER  — now temperature-aware (temperature warnings take priority)
# ─────────────────────────────────────────────────────────────────────────────
def build_advice(worst: int, has_hdd: bool, max_temp=None) -> dict[str, str]:

    # ── Temperature emergencies override drive-health advice ─────────────────
    if max_temp is not None:
        try:
            t = int(max_temp)
            if t >= 60:
                return dict(
                    icon="&#128293;",
                    title="CRITICAL Temperature \u2014 Shut Down Now!",
                    obs=(
                        f"Drive temperature has reached {t}\u00b0C \u2014 dangerously hot. "
                        "Continued operation risks permanent data loss and hardware damage. "
                        "Shut down immediately, clean the cooling vents, and inspect the thermal system."
                    ),
                    color="color:#721c24;background:#f8d7da;border-color:#f5c6cb;",
                    text=(
                        f'"Drive at {t}\u00b0C \u2014 Shut down NOW. '
                        'Clean vents, check fan, replace thermal paste immediately."'
                    ),
                    border="#e74c3c",
                )
            if t >= 50:
                return dict(
                    icon="&#9928;&#65039;",
                    title="High Temperature Warning",
                    obs=(
                        f"Drive temperature is {t}\u00b0C \u2014 above the safe range (\u003c 50\u00b0C). "
                        "This shortens drive lifespan and may trigger read/write errors under load. "
                        "Clean the cooling vents and ensure the fan is working correctly."
                    ),
                    color="color:#d35400;background:#fdf2e9;border-color:#e67e22;",
                    text=(
                        f'"Drive running hot at {t}\u00b0C. '
                        'Clean vents, improve airflow, or use a cooling pad."'
                    ),
                    border="#e67e22",
                )
        except (TypeError, ValueError):
            pass

    # ── Existing health-based advice (unchanged from FINAL) ──────────────────
    if worst == HEALTH_CRITICAL:
        return dict(
            icon="&#128680;", title="Critical Hardware Failure",
            obs=(
                "The storage drive has failed the health diagnostic check. "
                "A failing drive causes BSODs, frequent freezing, corrupted files, "
                "and may prevent Windows from loading at all."
            ),
            color="color:#721c24;background:#f8d7da;border-color:#f5c6cb;",
            text='"Drive has critically failed. Immediate SSD replacement is required to restore this laptop."',
            border="#e74c3c",
        )
    if worst == HEALTH_WARNING:
        return dict(
            icon="&#9888;&#65039;", title="Urgent Technician Advice",
            obs=(
                "Warning signs detected \u2014 the drive is developing bad sectors. "
                "It may still boot, but it is actively degrading and will eventually crash."
            ),
            color="color:#d35400;background:#fdf2e9;border-color:#e67e22;",
            text='"Back up all data immediately and replace this failing drive with a new SSD before total data loss."',
            border="#e67e22",
        )
    if has_hdd:
        return dict(
            icon="&#128161;", title="Expert Technician Advice",
            obs=(
                "Even if the HDD reports as Healthy, its mechanical spinning platters "
                "wear down over time \u2014 causing 100% disk usage, severe lag, and slow boot."
            ),
            color="color:#c0392b;background:#ffeaea;border-color:#e74c3c;",
            text='"Disk is healthy but the old HDD is your speed bottleneck. An SSD upgrade will make this laptop up to 10\u00d7 faster."',
            border="#e74c3c",
        )
    return dict(
        icon="&#128161;", title="Expert Technician Advice",
        obs=(
            "Your SSD is currently healthy. If it is over 80% full or is an older "
            "SATA-generation drive, you may still notice slowdowns under heavy load."
        ),
        color="color:#0c5460;background:#d1ecf1;border-color:#bee5eb;",
        text='"SSD is healthy \u2014 upgrading to a Gen-4 NVMe SSD will unlock maximum speed and future-proof this system."',
        border="#17a2b8",
    )


# ─────────────────────────────────────────────────────────────────────────────
# HTML TEMPLATE
# ─────────────────────────────────────────────────────────────────────────────
_HTML = Template("""\
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Disk Diagnostic Report &#8212; Excellence IT Services</title>
<style>
*{box-sizing:border-box}
body{font-family:'Segoe UI',Tahoma,Geneva,Verdana,sans-serif;background:linear-gradient(135deg,#e0eafc,#cfdef3);color:#1a1a2e;margin:0;padding:30px;line-height:1.6}
.card{max-width:1020px;margin:auto;background:#fff;box-shadow:0 10px 40px rgba(0,0,0,.18);border-radius:14px;overflow:hidden}

/* ── Header ── */
.hdr{background:linear-gradient(135deg,#0f2027,#203a43,#2c5364);color:#fff;padding:32px 30px;text-align:center;border-bottom:5px solid #00c6ff}
.hdr h1{margin:0 0 10px;font-size:30px;letter-spacing:2px;font-weight:800;text-transform:uppercase}
.hdr p{margin:4px 0;color:#dde;font-size:14px}
.hi{color:#00c6ff;font-weight:700}

/* ── Body ── */
.body{padding:30px}

/* ── Customer Info ── */
.cinfo{display:grid;grid-template-columns:1fr 1fr;gap:20px;background:#f8fafd;padding:20px;border-radius:10px;border:1px solid #e1e8ed;margin-bottom:20px}
.cinfo p{margin:5px 0;font-size:15px;color:#1a1a2e;font-weight:500}
.cinfo strong{color:#0f2027;font-weight:700}
.irow{display:flex;align-items:center;gap:8px}

/* ── Summary Bar ── */
.summary-bar{display:flex;flex-wrap:wrap;gap:12px 28px;align-items:center;background:linear-gradient(135deg,#0f2027,#203a43);color:#fff;padding:16px 24px;border-radius:10px;margin-bottom:26px;font-size:14px;font-weight:500}
.summary-bar span{display:flex;align-items:center;gap:7px}
.summary-bar strong{font-size:17px;font-weight:800}
.temp-lbl{font-size:12px;font-weight:700;background:rgba(255,255,255,.18);padding:3px 10px;border-radius:20px;letter-spacing:.5px}

/* ── Section heading ── */
h2{color:#0f2027;font-size:21px;margin:0 0 18px;display:flex;align-items:center;gap:8px;font-weight:800}

/* ── Table ── */
table{width:100%;border-collapse:separate;border-spacing:0;margin-bottom:28px;border-radius:10px;overflow:hidden;box-shadow:0 4px 10px rgba(0,0,0,.08)}
th,td{padding:13px 15px;text-align:left}
th{background:#0f2027;color:#fff;font-weight:700;text-transform:uppercase;font-size:11px;letter-spacing:1.2px}
td{background:#fff;border-bottom:1px solid #f0f0f0;color:#1a1a2e;font-weight:600;font-size:13px}
tr:last-child td{border-bottom:none}
tr:hover td{background:#f0f5ff;transition:background .15s}

/* ── Health Badges ── */
.badge{font-weight:800;padding:5px 12px;border-radius:30px;color:#fff;display:inline-block;font-size:11px;text-transform:uppercase;letter-spacing:.8px;box-shadow:0 2px 6px rgba(0,0,0,.22);-webkit-print-color-adjust:exact;print-color-adjust:exact}
.bg-green {background:linear-gradient(135deg,#11998e,#38ef7d)}
.bg-orange{background:linear-gradient(135deg,#f2994a,#f2c94c);color:#333}
.bg-red   {background:linear-gradient(135deg,#cb2d3e,#ef473a)}
.bg-grey  {background:linear-gradient(135deg,#8e9eab,#cfd9df);color:#333}

/* ── Temperature Badges ── */
.bg-temp-cool{background:linear-gradient(135deg,#11998e,#38ef7d)}
.bg-temp-warm{background:linear-gradient(135deg,#f6d365,#fda085);color:#333}
.bg-temp-hot {background:linear-gradient(135deg,#f7971e,#ffd200);color:#222}
.bg-temp-crit{background:linear-gradient(135deg,#cb2d3e,#ef473a)}

/* ── Advice Box ── */
.adv{border-left:6px solid #bdc3c7;padding:22px 25px;border-radius:8px;box-shadow:0 4px 12px rgba(0,0,0,.07);margin-top:8px;background:#fafbfc}
.adv h3{margin:0 0 12px;color:#0f2027;font-size:19px;font-weight:800;display:flex;align-items:center;gap:8px}
.adv p{margin:0 0 10px;font-size:15px;color:#2c3e50;font-weight:500}
.banner{padding:14px 18px;border-radius:6px;font-weight:800;font-size:15px;text-align:center;border:1px dashed;margin-top:14px}

/* ── Footer ── */
.ftr{margin-top:36px;padding-top:18px;border-top:2px solid #f0f0f0;display:flex;justify-content:space-between;align-items:flex-end;font-size:13px;color:#555;font-weight:500}
.stamp div{width:210px;border-bottom:2px dashed #bdc3c7;height:48px;margin-bottom:8px}
.stamp{text-align:center}

/* ── Print ── */
@media print{
  body{background:#fff;padding:0}
  .card{box-shadow:none;border-radius:0;max-width:100%}
  .hdr{background:#203a43!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}
  .summary-bar{background:#203a43!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}
  .adv,table{box-shadow:none;border:1px solid #dee2e6}
}
</style>
</head>
<body>
<div class="card">

  <!-- ── Header ── -->
  <div class="hdr">
    <h1>&#128737; EXCELLENCE IT SERVICES</h1>
    <p>Premium Laptop Repair &amp; Service Center</p>
    <p>&#128205; Office No 15, Chandrabhaga C.H.S, Plot 14, Sector 35, Kamothe, Panvel 410209</p>
    <p>&#128222; <span class="hi">09867141988</span> &nbsp;|&nbsp; &#127760; www.excellenceitservices.com</p>
  </div>

  <div class="body">

    <!-- ── Customer Info ── -->
    <div class="cinfo">
      <div>
        <p class="irow">&#128100;&nbsp;<strong>Customer&nbsp;Name:</strong>&nbsp;$custName</p>
        <p class="irow">&#128241;&nbsp;<strong>Mobile&nbsp;Number:</strong>&nbsp;$custMobile</p>
      </div>
      <div style="text-align:right">
        <p class="irow" style="justify-content:flex-end">&#129534;&nbsp;<strong>Invoice&nbsp;/&nbsp;Token:</strong>&nbsp;$invoiceNo</p>
        <p class="irow" style="justify-content:flex-end">&#128197;&nbsp;<strong>Date:</strong>&nbsp;$dateStr</p>
      </div>
    </div>

    <!-- ── Disk Count + Temperature Summary Bar ── -->
    $summaryBar

    <!-- ── Disk Table ── -->
    <h2>&#128429; Storage Hardware Diagnostics</h2>
    <table>
      <tr>
        <th>Disk Name / Model</th>
        <th>Drive Type</th>
        <th>Health Status</th>
        <th>Operational Status</th>
        <th>Capacity</th>
        <th>Temperature</th>
      </tr>
      $tableRows
    </table>

    <!-- ── Advice Section ── -->
    <div class="adv" style="border-left-color:$borderColor">
      <h3>$advIcon&nbsp;$advTitle</h3>
      <p><strong>Observation:</strong> $advObs</p>
      <div class="banner" style="$advColor">$advText</div>
    </div>

    <!-- ── Footer ── -->
    <div class="ftr">
      <div>
        <p>&#10004; System Generated Diagnostic Report</p>
        <p>&copy; Excellence IT Services, Navi Mumbai</p>
      </div>
      <div class="stamp">
        <div></div>
        <p><strong>Authorized Signature &amp; Stamp</strong></p>
      </div>
    </div>

  </div>
</div>
<script>
  window.onload = () => setTimeout(() => window.print(), 400);
</script>
</body>
</html>
""")


# ─────────────────────────────────────────────────────────────────────────────
# DESKTOP PATH  — handles OneDrive folder redirection (Windows 11)
# ─────────────────────────────────────────────────────────────────────────────
def get_desktop() -> Path:
    desk = Path.home() / "Desktop"
    if desk.exists():
        return desk
    onedrive = os.environ.get("OneDrive", "")
    if onedrive:
        od_desk = Path(onedrive) / "Desktop"
        if od_desk.exists():
            return od_desk
    desk.mkdir(parents=True, exist_ok=True)
    return desk


# ─────────────────────────────────────────────────────────────────────────────
# FILE OPENER
# ─────────────────────────────────────────────────────────────────────────────
def open_file(path: Path) -> None:
    try:
        if os.name == "nt":
            os.startfile(str(path))
        else:
            import webbrowser
            webbrowser.open(path.as_uri())
    except Exception as e:
        print(f"  [Info] Could not auto-open browser: {e}")
        print(f"  Please open this file manually:\n  {path}")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main() -> None:

    # 1. Ensure Admin rights
    if not is_admin():
        elevate_privileges()

    # 2. User input
    os.system("cls" if os.name == "nt" else "clear")
    print("=" * 67)
    print("  EXCELLENCE IT SERVICES  \u2014  DISK HEALTH TOOL  (v2 \U0001f321 Temperature)")
    print("=" * 67)
    print()
    cust_name   = input("Enter Customer Name       : ").strip()
    cust_mobile = input("Enter Mobile Number       : ").strip()
    invoice_no  = input("Enter Invoice / Token No  : ").strip()
    print("\nScanning disk hardware\u2026 Please wait.\n")

    # 3. Scan disks
    table_rows, worst, has_hdd, counts, max_temp = scan_disks()

    # 4. Console summary
    temp_str = f"{max_temp} \u00b0C" if max_temp is not None else "N/A"
    print(f"  Drives found  \u2192  Total: {counts['total']}  |  "
          f"HDD: {counts['hdd']}  |  SSD: {counts['ssd']}  |  NVMe: {counts['nvme']}")
    print(f"  Max temperature detected  \u2192  {temp_str}\n")

    # 5. Build summary bar and advice
    summary_bar = build_summary_bar(counts, max_temp)
    adv         = build_advice(worst, has_hdd, max_temp)

    # 6. Resolve output path
    desktop   = get_desktop()
    clean_inv = re.sub(r"[^a-zA-Z0-9]", "_", invoice_no) if invoice_no else ""
    fname     = f"Disk_Report_{clean_inv}.html" if clean_inv else "Disk_Report.html"
    out_path  = desktop / fname
    date_str  = datetime.datetime.now().strftime("%d-%b-%Y  %I:%M %p")

    # 7. Render HTML  (all user input is HTML-escaped before embedding)
    final_html = _HTML.safe_substitute(
        custName    = esc(cust_name),
        custMobile  = esc(cust_mobile),
        invoiceNo   = esc(invoice_no),
        dateStr     = date_str,
        summaryBar  = summary_bar,
        tableRows   = table_rows,
        borderColor = adv["border"],
        advIcon     = adv["icon"],
        advTitle    = adv["title"],
        advObs      = adv["obs"],
        advColor    = adv["color"],
        advText     = adv["text"],
    )

    # 8. Save to Desktop
    out_path.write_text(final_html, encoding="utf-8")
    print(f"\u2714  Report saved  \u2192  {out_path}\n")

    # 9. Open in browser
    open_file(out_path)


if __name__ == "__main__":
    main()
