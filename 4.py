import os
import glob
import json
from datetime import datetime, timedelta
import pandas as pd


# ------------ CONFIG ------------
JSON_FOLDER = r"C:/Users/Arpan/Downloads/AppDataJson/AppDataJson/data/*.json"
OUTPUT_EXCEL = "session_metrics_output.xlsx"
TIME_FORMAT = "%Y%m%d_%H%M%S%f"
# --------------------------------


def safe_parse_time(ts, frontend_dt):
    """Parse timestamp → datetime, fallback to FrontendDT."""
    if ts:
        try:
            return datetime.strptime(ts, TIME_FORMAT)
        except Exception:
            pass

    if frontend_dt:
        try:
            return pd.to_datetime(frontend_dt)
        except Exception:
            pass

    return None


def load_sessions():
    """Load all chunks and compute per-session aggregate metrics."""
    json_files = glob.glob(JSON_FOLDER)

    rows = []
    for file in json_files:
        try:
            with open(file, "rb") as f:
                raw = f.read().replace(b"\x00", b"")
                data = json.loads(raw.decode("utf-8", errors="ignore"))

            userid = data.get("userid")
            sessionid = data.get("sessionid") or data.get("chunk_id")
            timestamp = data.get("timestamp")
            frontend = data.get("FrontendDT")
            duration = data.get("duration_sec", 0) or 0

            dt = safe_parse_time(timestamp, frontend)
            if not dt:
                continue

            rows.append([userid, sessionid, dt, duration])

        except Exception:
            continue

    df = pd.DataFrame(rows, columns=["userid", "sessionid", "datetime", "duration"])
    df["date"] = df["datetime"].dt.date

    # ---- Build Sessions ----
    grouped = df.groupby(["userid", "sessionid"])
    sessions = grouped.agg(
        session_start=("datetime", "min"),
        session_date=("date", "min"),
        playtime_seconds=("duration", "sum")
    ).reset_index()

    return df, sessions
def compute_metrics(sessions):
    """Compute all final session metrics."""
    played_users = sessions["userid"].nunique()

    session_counts = sessions.groupby("userid").size()
    returned_2 = (session_counts >= 2).sum()
    returned_3 = (session_counts >= 3).sum()

    # ---- 7-day window ----
    latest_date = sessions["session_date"].max()
    window_start = latest_date - timedelta(days=6)

    recent = sessions[
        (sessions["session_date"] >= window_start) &
        (sessions["session_date"] <= latest_date)
    ]

    recent_counts = recent.groupby("userid").size()
    active_3plus = (recent_counts >= 3).sum()
    active_1plus = (recent_counts >= 1).sum()

    # ---- Durations (3+ users) ----
    users_3plus = recent_counts[recent_counts >= 3].index
    sub_3plus = recent[recent["userid"].isin(users_3plus)]
    weekly_totals_3plus = sub_3plus.groupby("userid")["playtime_seconds"].sum()

    avg_week_3plus = weekly_totals_3plus.mean() if len(weekly_totals_3plus) else 0
    avg_day_3plus = avg_week_3plus / 7
    count_1000_sec_3plus = (weekly_totals_3plus >= 1000).sum()

    # ---- Durations (1+ users) ----
    weekly_totals_all = recent.groupby("userid")["playtime_seconds"].sum()
    avg_week_all = weekly_totals_all.mean() if len(weekly_totals_all) else 0
    avg_day_all = avg_week_all / 7
    total_seconds_last7 = recent["playtime_seconds"].sum()

    metrics = {
        "played_users": played_users,
        "returned_2plus": returned_2,
        "returned_3plus": returned_3,
        "active_last7_3plus": active_3plus,
        "active_last7_1plus": active_1plus,
        "avg_week_sec_3plus": avg_week_3plus,
        "avg_day_sec_3plus": avg_day_3plus,
        "count_1000_sec_3plus": count_1000_sec_3plus,
        "avg_week_sec_all": avg_week_all,
        "avg_day_sec_all": avg_day_all,
        "total_seconds_last7": total_seconds_last7,
    }

    return metrics, recent, weekly_totals_all, weekly_totals_3plus


# ------------ RUN PIPELINE ------------
raw_chunks_df, sessions_df = load_sessions()
metrics, recent_sessions, weekly_totals_all, weekly_totals_3plus = compute_metrics(sessions_df)


# ------------ EXPORT TO EXCEL ------------
with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
    
    # Sheet 1: Final metrics
    pd.DataFrame(metrics.items(), columns=["Metric", "Value"]).to_excel(
        writer, sheet_name="Final Metrics", index=False
    )
    
    # Sheet 2: All sessions
    sessions_df.to_excel(writer, sheet_name="Sessions", index=False)
    
    # Sheet 3: Recent 7-day durations
    recent_sessions.to_excel(writer, sheet_name="Recent Sessions", index=False)
    
    # Sheet 4: Weekly duration totals
    weekly_totals_all.to_frame("weekly_seconds").to_excel(
        writer, sheet_name="Weekly Totals (All)", index=True
    )
    weekly_totals_3plus.to_frame("weekly_seconds").to_excel(
        writer, sheet_name="Weekly Totals (3+ users)", index=True
    )


print(f"\nExcel file created successfully: {OUTPUT_EXCEL}\n")

print("\n===== FINAL METRICS =====\n")
for k, v in metrics.items():
    print(f"{k}: {v}")
