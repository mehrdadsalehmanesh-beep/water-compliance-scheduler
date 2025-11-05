
# app/optimizer.py
from typing import Dict, List, Tuple
from datetime import datetime, timedelta
from io import BytesIO
import pandas as pd
import math, httpx

AVG_SPEED_KMH = 40.0   # conservative urban average
POSTCODES_API = "https://api.postcodes.io/postcodes/"

# ---------- Helpers ----------
def _clean(s): 
    return ("" if s is None else str(s)).strip()

def _level(s: str) -> int:
    s = (_clean(s)).lower()
    if "l2" in s: return 2
    if "l1" in s: return 1
    return 0

def _skills_ok(job, tech) -> bool:
    # L2 can do L1 jobs, accept "L2" vs "L2 Tech"
    req = _level(job.get("skills_required"))
    have = _level(tech.get("skills"))
    return req == 0 or have >= req

def _to_mins(hhmm: str) -> int:
    h, m = map(int, hhmm.split(":"))
    return h*60 + m

def _fmt_mins(m: int) -> str:
    h, mm = divmod(int(m), 60)
    return f"{h:02d}:{mm:02d}"

def _win_ok(label: str, arrival_dt: datetime) -> bool:
    lab = _clean(label).lower()
    if lab in ("", "flexible"): return True
    if "am only" in lab: return 8 <= arrival_dt.hour < 12
    if "pm only" in lab: return 12 <= arrival_dt.hour < 17
    if "-" in lab and ":" in lab:
        try:
            s, e = lab.split("-")
            sdt = datetime.combine(arrival_dt.date(), datetime.strptime(s.strip(), "%H:%M").time())
            edt = datetime.combine(arrival_dt.date(), datetime.strptime(e.strip(), "%H:%M").time())
            return sdt <= arrival_dt <= edt
        except Exception:
            return True
    return True

def _haversine_km(a, b):
    (lat1, lon1), (lat2, lon2) = a, b
    R = 6371.0
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    x = (math.sin(dlat/2)**2 + math.cos(math.radians(lat1))*math.cos(math.radians(lat2))*math.sin(dlon/2)**2)
    return R * 2 * math.atan2(math.sqrt(x), math.sqrt(1-x))

def _drive_min(km): 
    return (km / AVG_SPEED_KMH) * 60.0

def _geocode(pc: str):
    pc_clean = _clean(pc).replace(" ", "").upper()
    if not pc_clean: return None
    try:
        r = httpx.get(POSTCODES_API + pc_clean, timeout=10)
        if r.status_code == 200 and r.json().get("result"):
            res = r.json()["result"]
            return (res["latitude"], res["longitude"])
    except Exception:
        pass
    return None

# ---------- Excel parsing ----------
def parse_jobs_and_techs_from_xlsx(xls_bytes: bytes):
    # Try flexible sheet names
    xl = pd.ExcelFile(BytesIO(xls_bytes))
    sheets = {s.lower(): s for s in xl.sheet_names}

    # Jobs sheet
    job_sheet = None
    for key in ["job input template", "jobs", "job", "sheet1"]:
        if key in sheets: job_sheet = sheets[key]; break
    if not job_sheet:
        # fallback to first sheet
        job_sheet = xl.sheet_names[0]

    dfj = xl.parse(job_sheet)
    dfj.columns = [str(c).strip().lower() for c in dfj.columns]

    jobs = []
    for _, r in dfj.iterrows():
        jobs.append({
            "job_id": _clean(r.get("job id") or r.get("job_id")),
            "postcode": _clean(r.get("postcode")),
            "job_type": _clean(r.get("job type") or r.get("job_type")),
            "duration_hours": float(r.get("duration (hrs)") or r.get("duration_hours") or 1.0),
            "priority": _clean(r.get("priority") or "Low").title(),
            "client_time_window": _clean(r.get("client time window") or r.get("client_time_window")),
            "skills_required": _clean(r.get("skills required") or r.get("skills_required")),
        })

    # Technicians sheet (optional)
    tech_sheet = None
    for key in ["technician template", "technicians", "techs"]:
        if key in sheets: tech_sheet = sheets[key]; break

    techs = []
    if tech_sheet:
        dft = xl.parse(tech_sheet)
        dft.columns = [str(c).strip().lower() for c in dft.columns]
        for _, r in dft.iterrows():
            techs.append({
                "name": _clean(r.get("technician") or r.get("name")),
                "home_postcode": _clean(r.get("home postcode") or r.get("home_postcode") or r.get("base_postcode")),
                "skills": _clean(r.get("skills")),
                "max_hours_per_day": float(r.get("max hours/day") or r.get("max_hours_per_day") or 8)
            })
    else:
        # fallback default techs if none provided
        techs = [
            {"name":"John Smith","home_postcode":"SE15 6RJ","skills":"L2","max_hours_per_day":8},
            {"name":"Sarah Jones","home_postcode":"IG10 2AG","skills":"L1","max_hours_per_day":8},
            {"name":"Alex Brown","home_postcode":"SW11 1AA","skills":"L2","max_hours_per_day":8},
        ]

    return jobs, techs

# ---------- Core optimiser ----------
def optimise_core(jobs, techs, start="08:00", end="16:00"):
    # Normalise
    prio_order = {"High":0, "Medium":1, "Low":2}
    jobs = [j for j in jobs if _clean(j.get("postcode"))]
    jobs.sort(key=lambda j: prio_order.get(_clean(j.get("priority")).title(), 2))

    # Geocode all postcodes (jobs + tech bases)
    pcs = set([_clean(j["postcode"]) for j in jobs] + [_clean(t.get("home_postcode")) for t in techs])
    coords: Dict[str, Tuple[float,float]] = {}
    for pc in pcs:
        c = _geocode(pc)
        if c: coords[pc] = c

    start_m = _to_mins(start)
    end_m = _to_mins(end)

    # Per-tech state
    state = {}
    for t in techs:
        name = _clean(t.get("name") or "Technician")
        state[name] = {
            "tech": t,
            "cur_pc": _clean(t.get("home_postcode")),
            "cur_min": start_m,
            "remain": min(end_m - start_m, int(float(t.get("max_hours_per_day",8))*60)),
            "stops": [],
            "drive_km": 0.0,
            "drive_min": 0.0
        }

    unassigned = []

    for job in jobs:
        jpc = _clean(job.get("postcode"))
        if jpc not in coords:
            unassigned.append({"job_id": job.get("job_id"), "reason":"geocode_failed"})
            continue

        choose = None
        best_cost = 1e18

        for name, st in state.items():
            tech = st["tech"]
            if not _skills_ok(job, tech): 
                continue
            if st["remain"] <= 0:
                continue

            have_origin = st["cur_pc"] in coords
            d_km = _haversine_km(coords[st["cur_pc"]], coords[jpc]) if have_origin else 0.0
            d_min = _drive_min(d_km)
            needed = d_min + float(job.get("duration_hours",1)) * 60
            if needed > st["remain"]:
                continue

            arrival_min = st["cur_min"] + d_min
            day0 = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
            arrival_dt = day0 + timedelta(minutes=int(arrival_min))
            if not _win_ok(job.get("client_time_window"), arrival_dt):
                continue

            cost = d_km + 0.001*len(st["stops"])  # prefer short hops & balanced load
            if cost < best_cost:
                best_cost = cost
                choose = name

        if not choose:
            unassigned.append({"job_id": job.get("job_id"), "reason":"no_feasible_assignment"})
            continue

        st = state[choose]
        have_origin = st["cur_pc"] in coords
        d_km = _haversine_km(coords[st["cur_pc"]], coords[jpc]) if have_origin else 0.0
        d_min = _drive_min(d_km)
        start_at = st["cur_min"] + d_min
        end_at   = start_at + float(job.get("duration_hours",1))*60

        st["stops"].append({
            "job_id": job.get("job_id"),
            "postcode": jpc,
            "start_time": _fmt_mins(int(start_at)),
            "end_time": _fmt_mins(int(end_at)),
            "travel_from_prev_min": round(d_min,1),
            "est_distance_from_prev_km": round(d_km,2),
            "priority": job.get("priority"),
            "job_type": job.get("job_type"),
        })
        st["drive_km"] += d_km
        st["drive_min"] += d_min
        st["remain"] -= (d_min + float(job.get("duration_hours",1))*60)
        st["cur_min"] = end_at
        st["cur_pc"] = jpc

    schedules = []
    for name, st in state.items():
        tot_h = 0.0
        for s in st["stops"]:
            sh = _to_mins(s["start_time"])
            eh = _to_mins(s["end_time"])
            tot_h += max((eh - sh)/60.0, 0)
        schedules.append({
            "technician": name,
            "ordered_jobs": st["stops"],
            "total_drive_km": round(st["drive_km"],2),
            "total_drive_min": round(st["drive_min"],1),
            "total_job_hours": round(tot_h,2),
        })

    return {
        "schedules": schedules,
        "unassigned_jobs": unassigned,
        "notes": ["Greedy nearest-feasible routing with UK postcode geocoding, avg speed 40 km/h."]
    }

# ---------- Public entry points ----------
def optimise_schedule(body: dict):
    jobs = body.get("jobs", [])
    techs = body.get("technicians", [])
    start = body.get("start_time", "08:00")
    end   = body.get("end_time", "16:00")
    return optimise_core(jobs, techs, start, end)

def optimise_xlsx_bytes(xls_bytes: bytes, start="08:00", end="16:00"):
    jobs, techs = parse_jobs_and_techs_from_xlsx(xls_bytes)
    return optimise_core(jobs, techs, start, end)

# ---------- Excel export ----------
def schedules_to_excel(data: dict) -> bytes:
    schedules = data.get("schedules", [])
    unassigned = data.get("unassigned_jobs", [])

    # Build dataframes
    rows = []
    for s in schedules:
        tech = s["technician"]
        for o in s["ordered_jobs"]:
            rows.append({
                "Technician": tech,
                "Job ID": o["job_id"],
                "Postcode": o["postcode"],
                "Start": o["start_time"],
                "End": o["end_time"],
                "Travel (min)": o["travel_from_prev_min"],
                "Distance (km)": o["est_distance_from_prev_km"],
                "Priority": o.get("priority"),
                "Job Type": o.get("job_type"),
            })
    df_sched = pd.DataFrame(rows)

    totals = []
    for s in schedules:
        totals.append({
            "Technician": s["technician"],
            "Total Drive (km)": s["total_drive_km"],
            "Total Drive (min)": s["total_drive_min"],
            "Total Job Hours": s["total_job_hours"],
            "Stops": len(s["ordered_jobs"])
        })
    df_tot = pd.DataFrame(totals)

    df_un = pd.DataFrame(unassigned)

    # Write to Excel in memory
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        if not df_sched.empty: df_sched.to_excel(w, sheet_name="Daily Schedule", index=False)
        if not df_tot.empty:   df_tot.to_excel(w, sheet_name="Totals", index=False)
        if not df_un.empty:    df_un.to_excel(w, sheet_name="Unassigned", index=False)
    bio.seek(0)
    return bio.read()