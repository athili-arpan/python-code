import glob
import json
import pandas as pd
import os
from datetime import datetime, timedelta

# -----------------------------
# PATH TO YOUR EXTRACTED FOLDER
# -----------------------------
data_path = r"C:/Users/Arpan/Downloads/AppDataJson/AppDataJson/data/*.json"

# Load all JSON files
json_files = glob.glob(data_path)

rows = []

# -----------------------------
# PARSE EACH JSON FILE
# -----------------------------
for file in json_files:
    try:
        with open(file, "r", encoding="utf-8") as f:
            raw = f.read().replace("\x00", "")  # remove null bytes
            data = json.loads(raw)

        userid = data.get("userid")
        sessionid = data.get("sessionid") or data.get("chunk_id")
        timestamp = data.get("timestamp")
        FrontendDT = data.get("FrontendDT")
        duration = data.get("duration_sec") or data.get("duration") or 0

        rows.append({
            "userid": userid,
            "sessionid": sessionid,
            "timestamp": timestamp,
            "FrontendDT": FrontendDT,
            "duration_sec": duration
        })

    except Exception as e:
        print("Error:", file, e)
        continue


df = pd.DataFrame(rows)

# -----------------------------
# PARSE DATETIME
# -----------------------------
def parse_dt(row):
    ts = row["timestamp"]
    fd = row["FrontendDT"]

    if ts:
        try:
            return datetime.strptime(ts, "%Y%m%d_%H%M%S%f")
        except:
            pass

    if fd:
        try:
            return datetime.fromisoformat(fd.replace("Z",""))
        except:
            pass

    return None

df["dt"] = df.apply(parse_dt, axis=1)
df = df.dropna(subset=["dt"])

df["duration_sec"] = pd.to_numeric(df["duration_sec"], errors="coerce").fillna(0)

# -----------------------------
# BUILD SESSIONS
# -----------------------------
sessions = (
    df.groupby(["userid", "sessionid"])
    .agg(
        session_start=("dt", "min"),
        playtime_seconds=("duration_sec", "sum")
    )
    .reset_index()
)

sessions["session_date"] = sessions["session_start"].dt.date

# -----------------------------
# METRICS
# -----------------------------
latest_date = max(sessions["session_date"])
window_start = latest_date - timedelta(days=6)

recent = sessions[
    (sessions["session_date"] >= window_start) &
    (sessions["session_date"] <= latest_date)
]

played_ever = sessions["userid"].nunique()

session_count = sessions.groupby("userid").size()

returned_2plus = (session_count >= 2).sum()
returned_3plus = (session_count >= 3).sum()

recent_count = recent.groupby("userid").size()
active_7days_3plus = (recent_count >= 3).sum()
active_7days_1plus = recent["userid"].nunique()

summary_df = pd.DataFrame({
    "Metric": [
        "Played (ever)",
        "Returned second time (2+ sessions)",
        "Returned third time (3+ sessions)",
        "Active last 7 days (3+ sessions)",
        "Active last 7 days (1+ sessions)"
    ],
    "Value": [
        played_ever,
        returned_2plus,
        returned_3plus,
        active_7days_3plus,
        active_7days_1plus
    ]
})

# -----------------------------
# EXPORT TO EXCEL
# -----------------------------
output_file = "AppData_Summary.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    sessions.to_excel(writer, sheet_name="Sessions", index=False)

print("DONE - Excel created:", output_file)
os.startfile(output_file)
