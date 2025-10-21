# ============================================================
# NHL 1st-Period Unders Dashboard (Streamlit)
# - OVERALL / HOME / AWAY show average goals per criterion
# - DAY tab: composites + per-team average goals + outcomes/goals + best bets
# - Best Bets sort: composite% DESC, then composite avg goals ASC
# - Composite highlight color: #217331
# - Load tuned thresholds from backtest TUNING sheet
# ------------------------------------------------------------
# pip install streamlit nhl-api-py pandas numpy openpyxl python-dateutil
# run: streamlit run app_nhl_first_period_dashboard.py
# ============================================================

import os, time
from datetime import datetime, timedelta, date
from dateutil.tz import gettz
import numpy as np
import pandas as pd
import streamlit as st
from nhlpy import NHLClient
import io  # <-- add this with your imports at the top


st.set_page_config(page_title="NHL 1P Unders Dashboard", layout="wide")

# ----------------------
# Config
# ----------------------
USER_TZ = "America/Toronto"
REQUEST_PAUSE_SEC = 0.15
BACKTEST_FILE = "nhl_first_period_backtest.xlsx"

DEFAULT_THRESH = {
    "overall_u25": 0.58,
    "split_u25":   0.60,
    "overall_u15": 0.58,
    "split_u15":   0.60,
}
DEFAULT_MIN_GAMES = {"overall":0,"home":0,"away":0}

# ----------------------
# Helpers
# ----------------------

# ---- Helper to build backtest from inside the app ----
def build_backtest_to_excel(backtest_path: str):
    client = NHLClient()
    today = current_local_date()
    season_start = infer_regular_season_start(today)

    cumulative_teams = []
    index_rows = []
    all_preds = []

    with pd.ExcelWriter(backtest_path, engine="xlsxwriter") as xw:
        wb = xw.book
        pct_fmt = wb.add_format({"num_format": "0.0%"})
        avg_fmt = wb.add_format({"num_format": "0.00"})
        header_fmt = wb.add_format({"bold": True, "bg_color": "#e8f1ff", "border": 1})
        bold = wb.add_format({"bold": True})

        d = season_start
        while d < today:
            ds = d.isoformat()

            # aggregates up to d-1
            cum_team_df = pd.concat(cumulative_teams, ignore_index=True) if cumulative_teams else pd.DataFrame()
            overall, home, away = aggregate_views(cum_team_df)

            # fetch the day
            day_games_df, day_team_df, _ = fetch_day_stats(ds)

            # build the day sheet (use app thresholds to color later; here we only record values)
            # NOTE: use app build_day_prediction_sheet (already includes avg goals + outcomes)
            day_pred_df = build_day_prediction_sheet(day_games_df, overall, home, away, ds, thresholds={
                "overall_u25": 0.58, "split_u25": 0.60, "overall_u15": 0.58, "split_u15": 0.60
            })
            sheet_name = ds
            day_pred_df.to_excel(xw, sheet_name=sheet_name, index=False)
            sh = xw.sheets[sheet_name]

            # % & avg formats
            pct_cols = [
                "home_U2.5_overall","home_U2.5_home","home_U1.5_10_overall","home_U1.5_10_home",
                "away_U2.5_overall","away_U2.5_away","away_U1.5_10_overall","away_U1.5_10_away",
                "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg"
            ]
            avg_cols = [
                "home_AVG_1P_overall","home_AVG_1P_home","home_AVG_1st10_overall","home_AVG_1st10_home",
                "away_AVG_1P_overall","away_AVG_1P_away","away_AVG_1st10_overall","away_AVG_1st10_away",
                "U2.5_overall_avg_goals","U2.5_split_avg_goals","U1.5_10_overall_avg_goals","U1.5_10_split_avg_goals"
            ]
            for col in pct_cols:
                if col in day_pred_df.columns:
                    sh.set_column(day_pred_df.columns.get_loc(col), day_pred_df.columns.get_loc(col), 14, pct_fmt)
            for col in avg_cols:
                if col in day_pred_df.columns:
                    sh.set_column(day_pred_df.columns.get_loc(col), day_pred_df.columns.get_loc(col), 14, avg_fmt)

            # Best Bets tables (include avg goals + sorted)
            t1, t2, t3, t4 = make_best_bets_tables(day_pred_df)
            startrow = (len(day_pred_df) + 2) if not day_pred_df.empty else 2

            def write_block(title, df, startrow):
                sh.write(startrow, 0, title, bold)
                if df.empty:
                    sh.write(startrow+1, 0, "— No matches —")
                    return startrow + 3
                df.to_excel(xw, sheet_name=sheet_name, index=False, startrow=startrow+1, startcol=0)
                for c, colname in enumerate(df.columns):
                    sh.write(startrow+1, c, colname, header_fmt)
                # formats
                for nm in ("composite_pct","home_component","away_component"):
                    if nm in df.columns:
                        ci = df.columns.get_loc(nm)
                        sh.set_column(ci, ci, 14, pct_fmt)
                for nm in ("home_avg_goals","away_avg_goals","composite_avg_goals"):
                    if nm in df.columns:
                        ci = df.columns.get_loc(nm)
                        sh.set_column(ci, ci, 14, avg_fmt)
                return startrow + 2 + len(df) + 1

            startrow = write_block("Best Bets — 1P Under 2.5 (Overall)",            t1, startrow)
            startrow = write_block("Best Bets — 1P Under 2.5 (Split)",               t2, startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Overall)",       t3, startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Split)",         t4, startrow)

            # collect for tuning
            if not day_pred_df.empty:
                all_preds.append(day_pred_df[[
                    "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
                    "Outcome_U2.5_1P","Outcome_U1.5_10"
                ]].copy().assign(
                    RESULT_U2_5=lambda d: d["Outcome_U2.5_1P"]=="WIN",
                    RESULT_U1_5_10=lambda d: d["Outcome_U1.5_10"]=="WIN"
                ))

            # index summary
            index_rows.append({
                "date": ds,
                "games": int(day_games_df["game_id"].nunique()) if not day_games_df.empty else 0,
            })

            if not day_team_df.empty:
                cumulative_teams.append(day_team_df)

            d += timedelta(days=1)

        # INDEX
        idx = pd.DataFrame(index_rows)
        if not idx.empty:
            idx.to_excel(xw, sheet_name="INDEX", index=False)

        # TUNING
        if all_preds:
            df_all = pd.concat(all_preds, ignore_index=True)
            def tune(df, comp_col, res_col, min_signals=10):
                best = {"thr": None, "signals": 0, "hits": 0, "hit_rate": 0.0}
                for thr in np.round(np.arange(0.50, 0.70, 0.005), 3):
                    sig = df[comp_col] >= thr
                    signals = int(sig.sum())
                    if signals < min_signals: continue
                    hits = int((sig & df[res_col].fillna(False)).sum())
                    hr = hits/signals if signals else 0
                    if hr > best["hit_rate"]:
                        best = {"thr": float(thr), "signals": signals, "hits": hits, "hit_rate": float(hr)}
                return best

            recs = []
            for typ, comp_col, res_col in [
                ("U2.5 Overall","U2.5_overall_avg","RESULT_U2_5"),
                ("U2.5 Split",  "U2.5_split_avg",  "RESULT_U2_5"),
                ("U1.5 Overall","U1.5_10_overall_avg","RESULT_U1_5_10"),
                ("U1.5 Split",  "U1.5_10_split_avg",  "RESULT_U1_5_10"),
            ]:
                best = tune(df_all, comp_col, res_col, min_signals=10)
                recs.append({
                    "type": typ, "best_threshold": best["thr"],
                    "signals": best["signals"], "hits": best["hits"], "hit_rate": round(best["hit_rate"], 3)
                })
            pd.DataFrame(recs).to_excel(xw, sheet_name="TUNING", index=False)


def current_local_date():
    return datetime.now(gettz(USER_TZ)).date()

def infer_regular_season_start(today: date) -> date:
    if today.month >= 8:
        return date(today.year, 10, 1)
    else:
        return date(today.year - 1, 10, 1)

def _safe_get_game_id(game_obj):
    for k in ("id","gameId","gamePk"):
        if k in game_obj:
            return str(game_obj[k])
    if "game" in game_obj and isinstance(game_obj["game"], dict) and "id" in game_obj["game"]:
        return str(game_obj["game"]["id"])
    raise KeyError(f"Could not find game id in keys: {list(game_obj.keys())}")

def fetch_day_games(client: NHLClient, date_str: str):
    data = client.game_center.daily_scores(date=date_str)
    games = data.get("games", data)
    if games is None:
        return []
    if isinstance(games, dict):
        games = games.get("games", [])
    return games

def _to_int(x):
    try: return int(x)
    except: return None

def _mmss_to_seconds(mmss: str) -> int:
    try:
        m, s = mmss.split(":")
        return int(m)*60 + int(s)
    except: return 0

def goals_in_period_and_first10(pbp: dict, id_to_abbr: dict):
    """Count 1P goals and first-10 goals; attribute by team abbrev."""
    plays = pbp.get("plays") or pbp.get("allPlays") or []
    goals_1p = 0
    goals_first10 = 0
    per_team = {}
    for play in plays:
        if play.get("typeDescKey") != "goal": 
            continue
        if (play.get("periodDescriptor") or {}).get("number") != 1:
            continue
        t = play.get("timeInPeriod") or play.get("clock") or "00:00"
        sec = _mmss_to_seconds(t)
        goals_1p += 1
        if sec <= 600: goals_first10 += 1
        details = play.get("details") or {}
        team_abbr = (
            details.get("eventOwnerTeamAbbrev")
            or play.get("teamAbbrev")
            or id_to_abbr.get(_to_int(details.get("eventOwnerTeamId")))
            or id_to_abbr.get(_to_int(details.get("teamId")))
            or id_to_abbr.get(_to_int(play.get("teamId")))
        )
        if team_abbr:
            slot = per_team.setdefault(team_abbr, {"goals_1p":0,"goals_first10":0})
            slot["goals_1p"] += 1
            if sec <= 600: slot["goals_first10"] += 1
    return goals_1p, goals_first10, per_team

def fetch_box_and_pbp(client: NHLClient, game_id: str):
    try: box = client.game_center.boxscore(game_id)
    except Exception:
        time.sleep(REQUEST_PAUSE_SEC); box = client.game_center.boxscore(game_id)
    time.sleep(REQUEST_PAUSE_SEC)
    try: pbp = client.game_center.play_by_play(game_id)
    except Exception:
        time.sleep(REQUEST_PAUSE_SEC); pbp = client.game_center.play_by_play(game_id)
    return box, pbp

def extract_team_ids(box):
    away_info = box.get("awayTeam") or {}
    home_info = box.get("homeTeam") or {}
    away = away_info.get("abbrev"); home = home_info.get("abbrev")
    away_id = _to_int(away_info.get("id")); home_id = _to_int(home_info.get("id"))
    return away, home, away_id, home_id

# ----------------------
# Data fetch (day) with per-team goals + logos
# ----------------------
@st.cache_data(show_spinner=False)
def fetch_day_stats(date_str: str):
    """
    Returns:
      day_games_df: per-game totals + per-team goals + result flags
      day_team_df : per-team rows for aggregation
      team_logo_map: {abbr: {"id": id, "logo_url": url}}
    """
    client = NHLClient()
    games = fetch_day_games(client, date_str)
    game_rows, team_rows = [], []
    team_logo_map = {}

    def logo_url_from_box(obj: dict | None):
        if not obj: return None
        for k in ("logo", "logoUrl", "teamLogo", "teamLogoUrl"):
            if obj.get(k): return obj[k]
        return None

    def logo_url_from_id(team_id: int | None):
        if team_id is None: return None
        return f"https://assets.nhle.com/logos/nhl/teams/{team_id}_light.png"

    for g in games:
        try:
            game_id = _safe_get_game_id(g)
        except Exception:
            gid = g.get("id") or (g.get("game") or {}).get("id")
            if gid is None: 
                continue
            game_id = str(gid)

        try:
            box, pbp = fetch_box_and_pbp(client, game_id)
        except Exception:
            continue

        away_info = box.get("awayTeam") or {}
        home_info = box.get("homeTeam") or {}

        away = away_info.get("abbrev")
        home = home_info.get("abbrev")
        away_id = _to_int(away_info.get("id"))
        home_id = _to_int(home_info.get("id"))

        if not away or not home:
            continue

        # Logos: prefer feed URL, fallback to CDN
        away_logo = logo_url_from_box(away_info) or logo_url_from_id(away_id)
        home_logo = logo_url_from_box(home_info) or logo_url_from_id(home_id)

        team_logo_map.setdefault(away, {"id": away_id, "logo_url": away_logo})
        team_logo_map.setdefault(home, {"id": home_id, "logo_url": home_logo})

        # ID->abbr map for attribution
        id_to_abbr = {}
        if away_id is not None: id_to_abbr[away_id] = away
        if home_id is not None: id_to_abbr[home_id] = home

        goals_1p, goals_first10, per_team = goals_in_period_and_first10(pbp, id_to_abbr)

        # per-team goals for both criteria
        home_g1p = int((per_team.get(home) or {}).get("goals_1p", 0))
        away_g1p = int((per_team.get(away) or {}).get("goals_1p", 0))
        home_g10 = int((per_team.get(home) or {}).get("goals_first10", 0))
        away_g10 = int((per_team.get(away) or {}).get("goals_first10", 0))

        result_u25_1p = (goals_1p <= 2)
        result_u15_10 = (goals_first10 <= 1)

        game_rows.append({
            "date": date_str,
            "game_id": game_id,
            "away": away, "home": home,
            "goals_1P_total": goals_1p,
            "goals_first_10_total": goals_first10,
            "RESULT_U2.5_1P": result_u25_1p,
            "RESULT_U1.5_10": result_u15_10,
            # per-team goals for display (for the selected date)
            "home_goals_1P": home_g1p, "away_goals_1P": away_g1p,
            "home_goals_10": home_g10, "away_goals_10": away_g10,
        })

        # Per-team rows (for aggregates)
        for loc, team in (("away", away), ("home", home)):
            team_rows.append({
                "date": date_str, "team": team, "home_away": loc, "game_id": game_id,
                "UNDER_2.5_1P": result_u25_1p,
                "UNDER_1.5_first_10": result_u15_10,
                "team_goals_1P": (per_team.get(team) or {}).get("goals_1p", 0),
                "team_goals_first_10": (per_team.get(team) or {}).get("goals_first10", 0),
            })

    return pd.DataFrame(game_rows), pd.DataFrame(team_rows), team_logo_map

# ----------------------
# Aggregates -> use AVERAGE GOALS instead of totals
# ----------------------
def aggregate_views(team_df: pd.DataFrame, min_games_overall=0, min_games_home=0, min_games_away=0):
    """
    Returns three DataFrames (overall, home, away) with:
      - games, under% columns (same as before)
      - AVG_1P_goals (team average 1P goals scored)
      - AVG_1st10_goals (team average goals in first 10:00)
    """
    if team_df.empty:
        cols = [
            "team","games","under25_hits","under15_10_hits",
            "UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct",
            "AVG_1P_goals","AVG_1st10_goals"
        ]
        empty = pd.DataFrame(columns=cols)
        return empty, empty, empty

    def _agg(df):
        g = df.groupby("team", as_index=False).agg(
            games=("game_id","nunique"),
            under25_hits=("UNDER_2.5_1P","sum"),
            under15_10_hits=("UNDER_1.5_first_10","sum"),
            team_1P_goals=("team_goals_1P","sum"),
            team_first10_goals=("team_goals_first_10","sum"),
        )
        g["UNDER_2.5_1P_pct"] = (g["under25_hits"]/g["games"]).round(3)
        g["UNDER_1.5_first_10_pct"] = (g["under15_10_hits"]/g["games"]).round(3)
        # NEW: averages per team for each criterion
        g["AVG_1P_goals"] = (g["team_1P_goals"]/g["games"]).round(3)
        g["AVG_1st10_goals"] = (g["team_first10_goals"]/g["games"]).round(3)
        return g

    overall = _agg(team_df)
    home    = _agg(team_df[team_df["home_away"]=="home"])
    away    = _agg(team_df[team_df["home_away"]=="away"])

    if min_games_overall>0: overall = overall[overall["games"]>=min_games_overall]
    if min_games_home>0:    home    = home[home["games"]>=min_games_home]
    if min_games_away>0:    away    = away[away["games"]>=min_games_away]

    # Sort: strongest under% first; you can change to sort by AVG if you prefer
    overall = overall.sort_values(["UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct"], ascending=False)
    home    = home.sort_values(["UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct"], ascending=False)
    away    = away.sort_values(["UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct"], ascending=False)
    return overall, home, away

# ----------------------
# Build the "DAY" predictions sheet with outcomes + goals + AVG GOALS
# ----------------------
def build_day_prediction_sheet(day_games_df: pd.DataFrame,
                               overall: pd.DataFrame, home: pd.DataFrame, away: pd.DataFrame,
                               day_str: str, thresholds: dict):
    """
    Adds:
      - per-team AVG goals (overall/home/away for 1P and first10)
      - composite AVG goals (mean of the two teams) for tie-breaking and display
    """
    cols = [
        "date","game_id","matchup",
        "home_team","home_U2.5_overall","home_U2.5_home","home_U1.5_10_overall","home_U1.5_10_home",
        "away_team","away_U2.5_overall","away_U2.5_away","away_U1.5_10_overall","away_U1.5_10_away",
        # NEW per-team average goals (overall/split)
        "home_AVG_1P_overall","home_AVG_1P_home","home_AVG_1st10_overall","home_AVG_1st10_home",
        "away_AVG_1P_overall","away_AVG_1P_away","away_AVG_1st10_overall","away_AVG_1st10_away",
        # composites: percentages and NEW avg-goals composites
        "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
        "U2.5_overall_avg_goals","U2.5_split_avg_goals","U1.5_10_overall_avg_goals","U1.5_10_split_avg_goals",
        # predictions
        "PRED_U2.5_OVERALL","PRED_U2.5_SPLIT","PRED_U1.5_10_OVERALL","PRED_U1.5_10_SPLIT",
        # outcomes & goals for this date
        "home_goals_1P","away_goals_1P","total_goals_1P","Outcome_U2.5_1P",
        "home_goals_10","away_goals_10","total_goals_10","Outcome_U1.5_10"
    ]
    if day_games_df.empty:
        return pd.DataFrame(columns=cols)

    # Maps for %s AND AVERAGE GOALS
    cols_pct = ["UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct"]
    cols_avg = ["AVG_1P_goals","AVG_1st10_goals"]
    o = overall.set_index("team")[cols_pct + cols_avg]
    h = home.set_index("team")[cols_pct + cols_avg]
    a = away.set_index("team")[cols_pct + cols_avg]

    def _val(df, team, col):
        try: return float(df.loc[team, col])
        except Exception: return float("nan")

    todays = day_games_df[day_games_df["date"] == day_str].copy()
    rows = []
    for _, r in todays.iterrows():
        home_tm = r["home"]; away_tm = r["away"]
        matchup = f"{away_tm} @ {home_tm}"

        # % components
        h_u25_overall = _val(o, home_tm, "UNDER_2.5_1P_pct")
        h_u25_home    = _val(h, home_tm, "UNDER_2.5_1P_pct")
        h_u15_overall = _val(o, home_tm, "UNDER_1.5_first_10_pct")
        h_u15_home    = _val(h, home_tm, "UNDER_1.5_first_10_pct")

        a_u25_overall = _val(o, away_tm, "UNDER_2.5_1P_pct")
        a_u25_away    = _val(a, away_tm, "UNDER_2.5_1P_pct")
        a_u15_overall = _val(o, away_tm, "UNDER_1.5_first_10_pct")
        a_u15_away    = _val(a, away_tm, "UNDER_1.5_first_10_pct")

        # AVG goal components (overall/split per team)
        h_avg1p_overall   = _val(o, home_tm, "AVG_1P_goals")
        h_avg1p_home      = _val(h, home_tm, "AVG_1P_goals")
        h_avg10_overall   = _val(o, home_tm, "AVG_1st10_goals")
        h_avg10_home      = _val(h, home_tm, "AVG_1st10_goals")

        a_avg1p_overall   = _val(o, away_tm, "AVG_1P_goals")
        a_avg1p_away      = _val(a, away_tm, "AVG_1P_goals")
        a_avg10_overall   = _val(o, away_tm, "AVG_1st10_goals")
        a_avg10_away      = _val(a, away_tm, "AVG_1st10_goals")

        # composite %s
        u25_overall_avg = pd.Series([h_u25_overall, a_u25_overall]).mean(skipna=True)
        u25_split_avg   = pd.Series([h_u25_home, a_u25_away]).mean(skipna=True)
        u15_overall_avg = pd.Series([h_u15_overall, a_u15_overall]).mean(skipna=True)
        u15_split_avg   = pd.Series([h_u15_home, a_u15_away]).mean(skipna=True)

        # NEW: composite avg goals (tie-breakers)
        u25_overall_avg_goals = pd.Series([h_avg1p_overall, a_avg1p_overall]).mean(skipna=True)
        u25_split_avg_goals   = pd.Series([h_avg1p_home, a_avg1p_away]).mean(skipna=True)
        u15_overall_avg_goals = pd.Series([h_avg10_overall, a_avg10_overall]).mean(skipna=True)
        u15_split_avg_goals   = pd.Series([h_avg10_home, a_avg10_away]).mean(skipna=True)

        # predictions (unchanged)
        pred_u25_overall = (u25_overall_avg >= thresholds["overall_u25"])
        pred_u25_split   = (u25_split_avg   >= thresholds["split_u25"])
        pred_u15_overall = (u15_overall_avg >= thresholds["overall_u15"])
        pred_u15_split   = (u15_split_avg   >= thresholds["split_u15"])

        # goals & outcomes for the selected date
        hg1p = int(r.get("home_goals_1P", 0))
        ag1p = int(r.get("away_goals_1P", 0))
        tot1p = hg1p + ag1p

        hg10 = int(r.get("home_goals_10", 0))
        ag10 = int(r.get("away_goals_10", 0))
        tot10 = hg10 + ag10

        res_u25_known = pd.notna(r.get("RESULT_U2.5_1P"))
        res_u15_known = pd.notna(r.get("RESULT_U1.5_10"))
        def outcome_u25(): return "PENDING" if not res_u25_known else ("WIN" if tot1p <= 2 else "LOSS")
        def outcome_u15(): return "PENDING" if not res_u15_known else ("WIN" if tot10 <= 1 else "LOSS")

        rows.append({
            "date": r["date"], "game_id": r["game_id"], "matchup": matchup,

            "home_team": home_tm,
            "home_U2.5_overall": h_u25_overall, "home_U2.5_home": h_u25_home,
            "home_U1.5_10_overall": h_u15_overall, "home_U1.5_10_home": h_u15_home,

            "away_team": away_tm,
            "away_U2.5_overall": a_u25_overall, "away_U2.5_away": a_u25_away,
            "away_U1.5_10_overall": a_u15_overall, "away_U1.5_10_away": a_u15_away,

            # NEW per-team avg goals
            "home_AVG_1P_overall": h_avg1p_overall, "home_AVG_1P_home": h_avg1p_home,
            "home_AVG_1st10_overall": h_avg10_overall, "home_AVG_1st10_home": h_avg10_home,
            "away_AVG_1P_overall": a_avg1p_overall, "away_AVG_1P_away": a_avg1p_away,
            "away_AVG_1st10_overall": a_avg10_overall, "away_AVG_1st10_away": a_avg10_away,

            # composites (% + avg goals)
            "U2.5_overall_avg": u25_overall_avg, "U2.5_split_avg": u25_split_avg,
            "U1.5_10_overall_avg": u15_overall_avg, "U1.5_10_split_avg": u15_split_avg,
            "U2.5_overall_avg_goals": u25_overall_avg_goals, "U2.5_split_avg_goals": u25_split_avg_goals,
            "U1.5_10_overall_avg_goals": u15_overall_avg_goals, "U1.5_10_split_avg_goals": u15_split_avg_goals,

            # predictions
            "PRED_U2.5_OVERALL": pred_u25_overall, "PRED_U2.5_SPLIT": pred_u25_split,
            "PRED_U1.5_10_OVERALL": pred_u15_overall, "PRED_U1.5_10_SPLIT": pred_u15_split,

            # outcomes
            "home_goals_1P": hg1p, "away_goals_1P": ag1p, "total_goals_1P": tot1p, "Outcome_U2.5_1P": outcome_u25(),
            "home_goals_10": hg10, "away_goals_10": ag10, "total_goals_10": tot10, "Outcome_U1.5_10": outcome_u15(),
        })

    df = pd.DataFrame(rows)
    return df[cols] if not df.empty else pd.DataFrame(columns=cols)

# ----------------------
# Best Bets tables with outcomes + goals + AVG GOALS (tie-break)
# ----------------------
def make_best_bets_tables(day_df: pd.DataFrame):
    """
    Adds composite average-goals columns for each criterion and sorts:
    composite% DESC, then composite avg goals ASC.
    """
    empty_cols = [
        "matchup","composite_pct","home_component","away_component",
        "home_goals","away_goals","total_goals","Outcome",
        "home_avg_goals","away_avg_goals","composite_avg_goals"
    ]
    if day_df.empty:
        return (pd.DataFrame(columns=empty_cols),)*4

    def table(flag_col, comp_col, home_pct_col, away_pct_col,
              home_avg_col, away_avg_col, composite_avg_col_name,
              goals_home_col, goals_away_col, total_col, outcome_col):
        sub = day_df[day_df[flag_col] == True].copy()
        sub = sub.assign(
            composite_pct=sub[comp_col].astype(float),
            home_component=sub[home_pct_col].astype(float),
            away_component=sub[away_pct_col].astype(float),
            home_avg_goals=sub[home_avg_col].astype(float),
            away_avg_goals=sub[away_avg_col].astype(float),
            composite_avg_goals=sub[composite_avg_col_name].astype(float),
            home_goals=sub[goals_home_col].astype(int),
            away_goals=sub[goals_away_col].astype(int),
            total_goals=sub[total_col].astype(int),
            Outcome=sub[outcome_col].astype(str),
        )
        keep = [
            "matchup","composite_pct","home_component","away_component",
            "home_avg_goals","away_avg_goals","composite_avg_goals",
            "home_goals","away_goals","total_goals","Outcome"
        ]
        sub = sub[keep].sort_values(
            by=["composite_pct","composite_avg_goals"],
            ascending=[False, True]  # lower avg goals is better for unders
        )
        return sub

    # Map the correct average-goals columns per criterion
    # U2.5 Overall uses overall 1P avg goals
    t1 = table(
        "PRED_U2.5_OVERALL","U2.5_overall_avg","home_U2.5_overall","away_U2.5_overall",
        "home_AVG_1P_overall","away_AVG_1P_overall","U2.5_overall_avg_goals",
        "home_goals_1P","away_goals_1P","total_goals_1P","Outcome_U2.5_1P"
    )
    # U2.5 Split uses home 1P avg (home team) + away 1P avg (away team)
    t2 = table(
        "PRED_U2.5_SPLIT","U2.5_split_avg","home_U2.5_home","away_U2.5_away",
        "home_AVG_1P_home","away_AVG_1P_away","U2.5_split_avg_goals",
        "home_goals_1P","away_goals_1P","total_goals_1P","Outcome_U2.5_1P"
    )
    # First 10 Overall uses overall first10 avg goals
    t3 = table(
        "PRED_U1.5_10_OVERALL","U1.5_10_overall_avg","home_U1.5_10_overall","away_U1.5_10_overall",
        "home_AVG_1st10_overall","away_AVG_1st10_overall","U1.5_10_overall_avg_goals",
        "home_goals_10","away_goals_10","total_goals_10","Outcome_U1.5_10"
    )
    # First 10 Split uses home/away first10 avg goals
    t4 = table(
        "PRED_U1.5_10_SPLIT","U1.5_10_split_avg","home_U1.5_10_home","away_U1.5_10_away",
        "home_AVG_1st10_home","away_AVG_1st10_away","U1.5_10_split_avg_goals",
        "home_goals_10","away_goals_10","total_goals_10","Outcome_U1.5_10"
    )
    return t1, t2, t3, t4

# ----------------------
# Build aggregates up to selected date - 1, then fetch selected date games
# ----------------------
def no_leak_build_until(selected_date: date, min_overall, min_home, min_away):
    client_today = selected_date
    season_start = infer_regular_season_start(client_today)
    cumulative_team_rows = []
    team_logo_map = {}

    d = season_start
    while d < client_today:
        ds = d.isoformat()
        _, day_team_df, logos = fetch_day_stats(ds)
        if not day_team_df.empty:
            cumulative_team_rows.append(day_team_df)
        for k, v in logos.items():
            team_logo_map.setdefault(k, v)
        d += timedelta(days=1)

    cum_team_df = pd.concat(cumulative_team_rows, ignore_index=True) if cumulative_team_rows else pd.DataFrame()
    overall, home, away = aggregate_views(cum_team_df, min_overall, min_home, min_away)
    sel_games_df, _, logos_today = fetch_day_stats(selected_date.isoformat())
    for k, v in logos_today.items():
        team_logo_map.setdefault(k, v)
    return overall, home, away, sel_games_df, team_logo_map

# ----------------------
# Sidebar
# ----------------------
with st.sidebar:
    st.title("⚙️ Controls")
    today = current_local_date()
    season_start_guess = infer_regular_season_start(today)
    selected_date = st.date_input(
        "Select date",
        value=today, min_value=season_start_guess, max_value=today,
        help="Aggregates use games BEFORE this date; table shows this date’s matchups."
    )

    # In your existing sidebar block, after the "Min games gates" rows:
    st.markdown("---")
    if st.button("🧱 Build/Refresh backtest & load thresholds"):
        with st.spinner("Building backtest workbook…"):
            try:
                build_backtest_to_excel(BACKTEST_FILE)
                # refresh any cached fetches so app sees latest data
                st.cache_data.clear()
                # load TUNING into the current session thresholds
                tdf = pd.read_excel(BACKTEST_FILE, sheet_name="TUNING")
                mapping = {
                    "U2.5 Overall":"overall_u25","U2.5 Split":"split_u25",
                    "U1.5 Overall":"overall_u15","U1.5 Split":"split_u15",
                }
                for _, row in tdf.iterrows():
                    key = mapping.get(str(row["type"]))
                    if key and pd.notna(row["best_threshold"]):
                        st.session_state[key] = float(row["best_threshold"])
                st.success("Backtest built and thresholds loaded from TUNING.")
            except Exception as e:
                st.error(f"Backtest build failed: {e}")

    st.markdown("**Prediction thresholds**")
    col_t1, col_t2 = st.columns(2)
    with col_t1:
        overall_u25 = st.number_input(
            "U2.5 Overall (avg)", 0.0, 1.0, float(st.session_state.get("overall_u25", DEFAULT_THRESH["overall_u25"])), 0.01
        )
        overall_u15 = st.number_input(
            "U1.5 First 10 Overall", 0.0, 1.0, float(st.session_state.get("overall_u15", DEFAULT_THRESH["overall_u15"])), 0.01
        )
    with col_t2:
        split_u25   = st.number_input(
            "U2.5 Split (H/A)", 0.0, 1.0, float(st.session_state.get("split_u25", DEFAULT_THRESH["split_u25"])), 0.01
        )
        split_u15   = st.number_input(
            "U1.5 First 10 Split", 0.0, 1.0, float(st.session_state.get("split_u15", DEFAULT_THRESH["split_u15"])), 0.01
        )

    st.markdown("**Min games gates (optional)**")
    col_m1, col_m2, col_m3 = st.columns(3)
    with col_m1:
        min_overall = st.number_input("Overall ≥ games", 0, 82, DEFAULT_MIN_GAMES["overall"], 1)
    with col_m2:
        min_home    = st.number_input("Home ≥ games", 0, 41, DEFAULT_MIN_GAMES["home"], 1)
    with col_m3:
        min_away    = st.number_input("Away ≥ games", 0, 41, DEFAULT_MIN_GAMES["away"], 1)

    

thresholds = {
    "overall_u25": overall_u25, "split_u25": split_u25,
    "overall_u15": overall_u15, "split_u15": split_u15,
}


# ----------------------
# Build data
# ----------------------
with st.spinner("Building season-to-date aggregates..."):
    overall_df, home_df, away_df, day_games_df, team_logo_map = no_leak_build_until(selected_date, min_overall, min_home, min_away)
    day_sheet_df = build_day_prediction_sheet(day_games_df, overall_df, home_df, away_df, selected_date.isoformat(), thresholds)
    bets_u25_overall, bets_u25_split, bets_u15_overall, bets_u15_split = make_best_bets_tables(day_sheet_df)


def build_excel_bytes(overall_df: pd.DataFrame,
                      home_df: pd.DataFrame,
                      away_df: pd.DataFrame,
                      day_df: pd.DataFrame,
                      bets_u25_overall: pd.DataFrame,
                      bets_u25_split: pd.DataFrame,
                      bets_u15_overall: pd.DataFrame,
                      bets_u15_split: pd.DataFrame,
                      thresholds: dict,
                      filename_date: str) -> bytes:
    """
    Rebuilds the on-screen formatting into an Excel workbook (in-memory).
    """
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="xlsxwriter") as xw:
        wb = xw.book

        # Formats
        fmt_pct = wb.add_format({"num_format": "0.0%"})
        fmt_pct1 = wb.add_format({"num_format": "0.0%"})
        fmt_avg = wb.add_format({"num_format": "0.00"})
        fmt_header = wb.add_format({"bold": True, "bg_color": "#e8f1ff", "border": 1})
        fmt_bold = wb.add_format({"bold": True})

        fmt_hit_green = wb.add_format({"bg_color": "#217331", "font_color": "#FFFFFF"})  # composite threshold
        fmt_win = wb.add_format({"bg_color": "#c6efce", "font_color": "#006100"})
        fmt_loss = wb.add_format({"bg_color": "#ffc7ce", "font_color": "#9c0006"})

        # Helper to write any df with header formatting + basic widths
        def _write_df(sheet_name, df, startrow=0, startcol=0, pct_cols=None, avg_cols=None):
            df.to_excel(xw, sheet_name=sheet_name, startrow=startrow, startcol=startcol, index=False)
            sh = xw.sheets[sheet_name]
            # headers
            for c, col in enumerate(df.columns, startcol):
                sh.write(startrow, c, col, fmt_header)
                # default width
                sh.set_column(c, c, max(12, min(24, len(str(col)) + 2)))
            # numeric formats
            if pct_cols:
                for col in pct_cols:
                    if col in df.columns:
                        idx = df.columns.get_loc(col) + startcol
                        sh.set_column(idx, idx, 14, fmt_pct1)
            if avg_cols:
                for col in avg_cols:
                    if col in df.columns:
                        idx = df.columns.get_loc(col) + startcol
                        sh.set_column(idx, idx, 14, fmt_avg)
            return sh

        # ---------- OVERALL / HOME / AWAY ----------
        pct_cols_agg = ["UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct"]
        avg_cols_agg = ["AVG_1P_goals","AVG_1st10_goals"]

        _write_df("OVERALL", overall_df, pct_cols=pct_cols_agg, avg_cols=avg_cols_agg)
        _write_df("HOME",    home_df,    pct_cols=pct_cols_agg, avg_cols=avg_cols_agg)
        _write_df("AWAY",    away_df,    pct_cols=pct_cols_agg, avg_cols=avg_cols_agg)

        # ---------- DAY sheet ----------
        day_name = f"DAY_{filename_date}"
        sh = _write_df(
            day_name, day_df,
            pct_cols=[
                "home_U2.5_overall","home_U2.5_home","home_U1.5_10_overall","home_U1.5_10_home",
                "away_U2.5_overall","away_U2.5_away","away_U1.5_10_overall","away_U1.5_10_away",
                "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
            ],
            avg_cols=[
                "home_AVG_1P_overall","home_AVG_1P_home","home_AVG_1st10_overall","home_AVG_1st10_home",
                "away_AVG_1P_overall","away_AVG_1P_away","away_AVG_1st10_overall","away_AVG_1st10_away",
                "U2.5_overall_avg_goals","U2.5_split_avg_goals","U1.5_10_overall_avg_goals","U1.5_10_split_avg_goals",
            ],
        )

        if not day_df.empty:
            r0 = 1  # first data row (0-based includes header)
            r1 = r0 + len(day_df) - 1

            # Composite threshold highlights (same #217331)
            comp_and_thr = [
                ("U2.5_overall_avg", thresholds["overall_u25"]),
                ("U2.5_split_avg",   thresholds["split_u25"]),
                ("U1.5_10_overall_avg", thresholds["overall_u15"]),
                ("U1.5_10_split_avg",   thresholds["split_u15"]),
            ]
            for col_name, thr in comp_and_thr:
                if col_name in day_df.columns:
                    c = day_df.columns.get_loc(col_name)
                    sh.conditional_format(r0, c, r1, c, {
                        "type": "cell", "criteria": ">=", "value": thr, "format": fmt_hit_green
                    })

            # Outcome conditional formats
            def _cond_outcome(col_name):
                if col_name in day_df.columns:
                    c = day_df.columns.get_loc(col_name)
                    # WIN
                    sh.conditional_format(r0, c, r1, c, {
                        "type": "text", "criteria": "containing", "value": "WIN", "format": fmt_win
                    })
                    # LOSS
                    sh.conditional_format(r0, c, r1, c, {
                        "type": "text", "criteria": "containing", "value": "LOSS", "format": fmt_loss
                    })
            _cond_outcome("Outcome_U2.5_1P")
            _cond_outcome("Outcome_U1.5_10")

            # ---------- Best Bets blocks beneath the table ----------
            def write_block(title, df_block, startrow):
                sh.write(startrow, 0, title, fmt_bold)
                if df_block.empty:
                    sh.write(startrow+1, 0, "— No matches —")
                    return startrow + 3
                df_block.to_excel(xw, sheet_name=day_name, index=False, startrow=startrow+1, startcol=0)
                # re-apply header format & widths
                for c, col in enumerate(df_block.columns):
                    sh.write(startrow+1, c, col, fmt_header)
                    sh.set_column(c, c, max(12, min(24, len(str(col))+2)))
                # number formats
                for nm in ("composite_pct","home_component","away_component"):
                    if nm in df_block.columns:
                        ci = df_block.columns.get_loc(nm)
                        sh.set_column(ci, ci, 14, fmt_pct)
                for nm in ("home_avg_goals","away_avg_goals","composite_avg_goals"):
                    if nm in df_block.columns:
                        ci = df_block.columns.get_loc(nm)
                        sh.set_column(ci, ci, 14, fmt_avg)
                # Outcome color
                if "Outcome" in df_block.columns:
                    c = df_block.columns.get_loc("Outcome")
                    r0b = startrow + 2
                    r1b = r0b + len(df_block) - 1
                    sh.conditional_format(r0b, c, r1b, c, {
                        "type": "text", "criteria": "containing", "value": "WIN", "format": fmt_win
                    })
                    sh.conditional_format(r0b, c, r1b, c, {
                        "type": "text", "criteria": "containing", "value": "LOSS", "format": fmt_loss
                    })
                return startrow + 2 + len(df_block) + 1

            startrow = (len(day_df) + 2)  # leave a gap after main table
            startrow = write_block("Best Bets — 1P Under 2.5 (Overall)",            bets_u25_overall, startrow)
            startrow = write_block("Best Bets — 1P Under 2.5 (Split: Home vs Away)", bets_u25_split,   startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Overall)",       bets_u15_overall, startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Split)",         bets_u15_split,   startrow)

    bio.seek(0)
    return bio.read()


# ----------------------
# UI
# ----------------------
st.title("🏒 NHL 1st-Period Unders Dashboard")
st.caption(f"Season start ≈ {infer_regular_season_start(selected_date)} • View date: {selected_date.isoformat()}")

tab1, tab2, tab3, tab4 = st.tabs(["OVERALL", "HOME", "AWAY", "DAY (Today-style)"])

# OVERALL/HOME/AWAY now show AVG goals per criterion
with tab1:
    st.subheader("League-Wide (Overall)")
    st.dataframe(
        overall_df.style.format({
            "UNDER_2.5_1P_pct":"{:.1%}","UNDER_1.5_first_10_pct":"{:.1%}",
            "AVG_1P_goals":"{:.2f}","AVG_1st10_goals":"{:.2f}",
        }),
        use_container_width=True, hide_index=True
    )

with tab2:
    st.subheader("Home Splits")
    st.dataframe(
        home_df.style.format({
            "UNDER_2.5_1P_pct":"{:.1%}","UNDER_1.5_first_10_pct":"{:.1%}",
            "AVG_1P_goals":"{:.2f}","AVG_1st10_goals":"{:.2f}",
        }),
        use_container_width=True, hide_index=True
    )

with tab3:
    st.subheader("Away Splits")
    st.dataframe(
        away_df.style.format({
            "UNDER_2.5_1P_pct":"{:.1%}","UNDER_1.5_first_10_pct":"{:.1%}",
            "AVG_1P_goals":"{:.2f}","AVG_1st10_goals":"{:.2f}",
        }),
        use_container_width=True, hide_index=True
    )

with tab4:
    st.subheader(f"{selected_date.isoformat()} — Games & Predictions")
    if day_sheet_df.empty:
        st.info("No games for this date.")
    else:
        # Main DAY table with composite threshold highlighting (green #217331)
        def _fmt(df: pd.DataFrame):
            fmt = df.copy()
            pct_cols = [
                "home_U2.5_overall","home_U2.5_home","home_U1.5_10_overall","home_U1.5_10_home",
                "away_U2.5_overall","away_U2.5_away","away_U1.5_10_overall","away_U1.5_10_away",
                "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
            ]
            for c in pct_cols:
                if c in fmt.columns: fmt[c] = fmt[c].astype(float)
            # Avg goals columns
            avg_cols = [
                "home_AVG_1P_overall","home_AVG_1P_home","home_AVG_1st10_overall","home_AVG_1st10_home",
                "away_AVG_1P_overall","away_AVG_1P_away","away_AVG_1st10_overall","away_AVG_1st10_away",
                "U2.5_overall_avg_goals","U2.5_split_avg_goals","U1.5_10_overall_avg_goals","U1.5_10_split_avg_goals",
            ]
            for c in avg_cols:
                if c in fmt.columns: fmt[c] = fmt[c].astype(float)
            return fmt

        def highlight_thresholds(data: pd.DataFrame, thresholds: dict):
            out = pd.DataFrame('', index=data.index, columns=data.columns)
            rules = {
                "U2.5_overall_avg": thresholds["overall_u25"],
                "U2.5_split_avg":   thresholds["split_u25"],
                "U1.5_10_overall_avg": thresholds["overall_u15"],
                "U1.5_10_split_avg":   thresholds["split_u15"],
            }
            for col, thr in rules.items():
                if col in data.columns:
                    out[col] = np.where(data[col] >= thr, 'background-color: #217331', '')
            return out

        day_table_styled = _fmt(day_sheet_df).style \
            .format({
                # %s
                "home_U2.5_overall":"{:.1%}","home_U2.5_home":"{:.1%}",
                "home_U1.5_10_overall":"{:.1%}","home_U1.5_10_home":"{:.1%}",
                "away_U2.5_overall":"{:.1%}","away_U2.5_away":"{:.1%}",
                "away_U1.5_10_overall":"{:.1%}","away_U1.5_10_away":"{:.1%}",
                "U2.5_overall_avg":"{:.1%}","U2.5_split_avg":"{:.1%}",
                "U1.5_10_overall_avg":"{:.1%}","U1.5_10_split_avg":"{:.1%}",
                # avg goals
                "home_AVG_1P_overall":"{:.2f}","home_AVG_1P_home":"{:.2f}",
                "home_AVG_1st10_overall":"{:.2f}","home_AVG_1st10_home":"{:.2f}",
                "away_AVG_1P_overall":"{:.2f}","away_AVG_1P_away":"{:.2f}",
                "away_AVG_1st10_overall":"{:.2f}","away_AVG_1st10_away":"{:.2f}",
                "U2.5_overall_avg_goals":"{:.2f}","U2.5_split_avg_goals":"{:.2f}",
                "U1.5_10_overall_avg_goals":"{:.2f}","U1.5_10_split_avg_goals":"{:.2f}",
            }) \
            .apply(highlight_thresholds, thresholds=thresholds, axis=None)

        st.dataframe(day_table_styled, use_container_width=True, hide_index=True)

        # Best Bets tables (Outcome colors + goals + avg-goals columns)
        def style_bets(df: pd.DataFrame):
            if df.empty:
                return df
            def color_outcome(series: pd.Series):
                if series.name != "Outcome":
                    return [''] * len(series)
                return [
                    'background-color: #217331' if v == 'WIN'
                    else ('background-color: #df3046' if v == 'LOSS' else '')
                    for v in series
                ]
            styled = df.style.format({
                "composite_pct":"{:.1%}",
                "home_component":"{:.1%}",
                "away_component":"{:.1%}",
                "home_avg_goals":"{:.2f}",
                "away_avg_goals":"{:.2f}",
                "composite_avg_goals":"{:.2f}",
            }).apply(color_outcome, axis=0)
            return styled

        st.markdown("### Best Bets (tables)")
        #c1, c2 = st.columns(2)
        #with c1:
        st.markdown("**1P Under 2.5 (Overall)**")
        st.dataframe(style_bets(bets_u25_overall), use_container_width=True, hide_index=True)
        st.markdown("**First 10 Under 1.5 (Overall)**")
        st.dataframe(style_bets(bets_u15_overall), use_container_width=True, hide_index=True)
        #with c2:
        st.markdown("**1P Under 2.5 (Split: Home vs Away)**")
        st.dataframe(style_bets(bets_u25_split), use_container_width=True, hide_index=True)
        st.markdown("**First 10 Under 1.5 (Split: Home vs Away)**")
        st.dataframe(style_bets(bets_u15_split), use_container_width=True, hide_index=True)

        # Logo cards with outcomes, goals, and avg-goals summary
        def logo_for(team_abbr: str):
            meta = team_logo_map.get(team_abbr) or {}
            return meta.get("logo_url")

        def card(title: str, best_bets_df: pd.DataFrame):
            with st.expander(title, expanded=False):
                if best_bets_df.empty:
                    st.info("No signals.")
                    return
                top = best_bets_df.head(8)
                for _, row in top.iterrows():
                    cols = st.columns([0.9, 2.7, 1.3, 2.1])

                    matchup = str(row["matchup"])
                    parts = matchup.split("@")
                    away = parts[0].strip() if len(parts) == 2 else ""
                    home = parts[1].strip() if len(parts) == 2 else ""

                    with cols[0]:
                        if away and logo_for(away): st.image(logo_for(away), caption=away, width=56)
                        if home and logo_for(home): st.image(logo_for(home), caption=home, width=56)

                    with cols[1]:
                        st.markdown(f"**{matchup}**")
                        outcome = str(row.get("Outcome", "")).upper() if "Outcome" in row else ""
                        if outcome == "WIN":   st.markdown("✅ **WIN**")
                        elif outcome == "LOSS": st.markdown("❌ **LOSS**")
                        elif outcome == "PENDING": st.markdown("⏳ **PENDING**")
                        if all(k in row for k in ["home_goals","away_goals","total_goals"]):
                            st.caption(f"Goals (H-A / Tot): {int(row['home_goals'])}-{int(row['away_goals'])} / {int(row['total_goals'])}")

                    with cols[2]:
                        comp = float(row.get("composite_pct", float("nan")))
                        st.metric("Composite %", f"{comp*100:.1f}%")

                    with cols[3]:
                        st.caption("Avg goals (H / A / Avg)")
                        if "home_avg_goals" in row and "away_avg_goals" in row and "composite_avg_goals" in row:
                            st.write(f"{float(row['home_avg_goals']):.2f} / {float(row['away_avg_goals']):.2f} / {float(row['composite_avg_goals']):.2f}")

        card("🎯 1P Under 2.5 — Overall (Top signals)", bets_u25_overall)
        card("🎯 1P Under 2.5 — Split (Top signals)",   bets_u25_split)
        card("🎯 First 10 Under 1.5 — Overall (Top)",    bets_u15_overall)
        card("🎯 First 10 Under 1.5 — Split (Top)",      bets_u15_split)

        # ---------- Download Excel with same formatting ----------
        st.markdown("### Export")
        if st.button("Build Excel (with formatting)"):
            try:
                excel_bytes = build_excel_bytes(
                    overall_df, home_df, away_df,
                    day_sheet_df,
                    bets_u25_overall, bets_u25_split, bets_u15_overall, bets_u15_split,
                    thresholds,
                    filename_date=selected_date.isoformat()
                )
                st.session_state["excel_payload"] = excel_bytes
                st.success("Excel built.")
            except Exception as e:
                st.error(f"Excel build failed: {e}")

        if "excel_payload" in st.session_state:
            st.download_button(
                label="⬇️ Download Excel",
                data=st.session_state["excel_payload"],
                file_name=f"NHL_1P_Unders_{selected_date.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


st.markdown("---")
st.caption("Notes: Aggregates use only games prior to the selected date. Historical dates show outcomes; today’s games show PENDING.")
