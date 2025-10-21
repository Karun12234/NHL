# ============================================================
# NHL Daily Backtest (Results + AVG Goals + Tuning)
# - Per-day sheet up to yesterday
# - INDEX + TUNING sheets
# - Adds per-team average goals (overall/split) & composite avg goals
# - Best Bets sorted by composite% DESC, then composite avg goals ASC
# ------------------------------------------------------------
# pip install nhl-api-py pandas numpy xlsxwriter openpyxl python-dateutil
# run: python build_nhl_daily_backtest_with_results_and_tuning.py
# ============================================================

import time
from datetime import datetime, timedelta, date
from dateutil.tz import gettz
import numpy as np
import pandas as pd
from nhlpy import NHLClient

OUTPUT_FILENAME = "nhl_first_period_backtest.xlsx"
USER_TZ = "America/Toronto"
REQUEST_PAUSE_SEC = 0.15

# starting thresholds; tuning will suggest updates
THRESH_OVERALL_U25 = 0.58
THRESH_SPLIT_U25   = 0.60
THRESH_OVERALL_U15 = 0.58
THRESH_SPLIT_U15   = 0.60

def current_local_date():
    return datetime.now(gettz(USER_TZ)).date()

def infer_regular_season_start(today: date) -> date:
    if today.month >= 8:
        return date(today.year, 10, 1)
    else:
        return date(today.year - 1, 10, 1)

def _safe_get_game_id(game_obj):
    for k in ("id", "gameId", "gamePk"):
        if k in game_obj:
            return str(game_obj[k])
    if "game" in game_obj and isinstance(game_obj["game"], dict) and "id" in game_obj["game"]:
        return str(game_obj["game"]["id"])
    raise KeyError("Could not find game id")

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
        if sec <= 600:
            goals_first10 += 1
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

def fetch_day_stats(client: NHLClient, date_str: str):
    games = fetch_day_games(client, date_str)
    game_rows, team_rows = [], []
    for g in games:
        try:
            game_id = _safe_get_game_id(g)
        except Exception:
            gid = g.get("id") or (g.get("game") or {}).get("id")
            if gid is None:
                continue
            game_id = str(gid)

        try:
            box = client.game_center.boxscore(game_id)
        except Exception:
            time.sleep(REQUEST_PAUSE_SEC)
            try:
                box = client.game_center.boxscore(game_id)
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

        id_to_abbr = {}
        if away_id is not None: id_to_abbr[away_id] = away
        if home_id is not None: id_to_abbr[home_id] = home

        time.sleep(REQUEST_PAUSE_SEC)
        try:
            pbp = client.game_center.play_by_play(game_id)
        except Exception:
            time.sleep(REQUEST_PAUSE_SEC)
            try:
                pbp = client.game_center.play_by_play(game_id)
            except Exception:
                continue

        goals_1p, goals_first10, per_team = goals_in_period_and_first10(pbp, id_to_abbr)

        result_u25_1p = (goals_1p <= 2)
        result_u15_10 = (goals_first10 <= 1)

        game_rows.append({
            "date": date_str,
            "game_id": game_id,
            "away": away,
            "home": home,
            "goals_1P_total": goals_1p,
            "goals_first_10_total": goals_first10,
            "RESULT_U2.5_1P": result_u25_1p,
            "RESULT_U1.5_10": result_u15_10,
        })

        for loc, team in (("away", away), ("home", home)):
            team_rows.append({
                "date": date_str,
                "team": team,
                "home_away": loc,
                "game_id": game_id,
                "UNDER_2.5_1P": result_u25_1p,
                "UNDER_1.5_first_10": result_u15_10,
                "team_goals_1P": (per_team.get(team) or {}).get("goals_1p", 0),
                "team_goals_first_10": (per_team.get(team) or {}).get("goals_first10", 0),
            })

    return pd.DataFrame(game_rows), pd.DataFrame(team_rows)

def aggregate_views(team_df: pd.DataFrame):
    """
    Aggregates with AVG goals per criterion.
    """
    if team_df.empty:
        cols = [
            "team","games","under25_hits","under15_10_hits",
            "UNDER_2.5_1P_pct","UNDER_1.5_first_10_pct",
            "AVG_1P_goals","AVG_1st10_goals"
        ]
        return (pd.DataFrame(columns=cols),)*3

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
        g["AVG_1P_goals"]    = (g["team_1P_goals"]/g["games"]).round(3)
        g["AVG_1st10_goals"] = (g["team_first10_goals"]/g["games"]).round(3)
        return g

    overall = _agg(team_df)
    home    = _agg(team_df[team_df["home_away"]=="home"])
    away    = _agg(team_df[team_df["home_away"]=="away"])
    return overall, home, away

def build_day_prediction_sheet(day_games_df: pd.DataFrame,
                               overall: pd.DataFrame, home: pd.DataFrame, away: pd.DataFrame,
                               day_str: str):
    """
    Adds per-team average goals and composite average goals; outcomes; predictions.
    """
    cols = [
        "date","game_id","matchup",
        "home_team","home_U2.5_overall","home_U2.5_home","home_U1.5_10_overall","home_U1.5_10_home",
        "away_team","away_U2.5_overall","away_U2.5_away","away_U1.5_10_overall","away_U1.5_10_away",

        # per-team average goals
        "home_AVG_1P_overall","home_AVG_1P_home","home_AVG_1st10_overall","home_AVG_1st10_home",
        "away_AVG_1P_overall","away_AVG_1P_away","away_AVG_1st10_overall","away_AVG_1st10_away",

        # composites (% + avg-goals)
        "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
        "U2.5_overall_avg_goals","U2.5_split_avg_goals","U1.5_10_overall_avg_goals","U1.5_10_split_avg_goals",

        # predictions (from global thresholds at top)
        "PRED_U2.5_OVERALL","PRED_U2.5_SPLIT","PRED_U1.5_10_OVERALL","PRED_U1.5_10_SPLIT",

        # date outcomes & counts
        "home_goals_1P","away_goals_1P","total_goals_1P","Outcome_U2.5_1P",
        "home_goals_10","away_goals_10","total_goals_10","Outcome_U1.5_10"
    ]
    if day_games_df.empty:
        return pd.DataFrame(columns=cols)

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

        # avg goal components
        h_avg1p_overall = _val(o, home_tm, "AVG_1P_goals")
        h_avg1p_home    = _val(h, home_tm, "AVG_1P_goals")
        h_avg10_overall = _val(o, home_tm, "AVG_1st10_goals")
        h_avg10_home    = _val(h, home_tm, "AVG_1st10_goals")

        a_avg1p_overall = _val(o, away_tm, "AVG_1P_goals")
        a_avg1p_away    = _val(a, away_tm, "AVG_1P_goals")
        a_avg10_overall = _val(o, away_tm, "AVG_1st10_goals")
        a_avg10_away    = _val(a, away_tm, "AVG_1st10_goals")

        # composite %s
        u25_overall_avg = pd.Series([h_u25_overall, a_u25_overall]).mean(skipna=True)
        u25_split_avg   = pd.Series([h_u25_home, a_u25_away]).mean(skipna=True)
        u15_overall_avg = pd.Series([h_u15_overall, a_u15_overall]).mean(skipna=True)
        u15_split_avg   = pd.Series([h_u15_home, a_u15_away]).mean(skipna=True)

        # composite avg-goals
        u25_overall_avg_goals = pd.Series([h_avg1p_overall, a_avg1p_overall]).mean(skipna=True)
        u25_split_avg_goals   = pd.Series([h_avg1p_home, a_avg1p_away]).mean(skipna=True)
        u15_overall_avg_goals = pd.Series([h_avg10_overall, a_avg10_overall]).mean(skipna=True)
        u15_split_avg_goals   = pd.Series([h_avg10_home, a_avg10_away]).mean(skipna=True)

        # predictions using module defaults
        pred_u25_overall = (u25_overall_avg >= THRESH_OVERALL_U25)
        pred_u25_split   = (u25_split_avg   >= THRESH_SPLIT_U25)
        pred_u15_overall = (u15_overall_avg >= THRESH_OVERALL_U15)
        pred_u15_split   = (u15_split_avg   >= THRESH_SPLIT_U15)

        # outcomes for this date
        hg1p = int(r.get("goals_1P_total", 0) - 0)  # total already on row; below we compute per-team differently
        tot1p = int(r.get("goals_1P_total", 0))
        tot10 = int(r.get("goals_first_10_total", 0))
        # We don't have per-team goals on game_rows; leave them blank here and show totals only (Excel will still be useful)
        home_g1p = np.nan; away_g1p = np.nan
        home_g10 = np.nan; away_g10 = np.nan

        res_u25_bool = r.get("RESULT_U2.5_1P")
        res_u15_bool = r.get("RESULT_U1.5_10")

        def outcome_u25():
            if pd.isna(res_u25_bool):
                return "PENDING"
            return "WIN" if bool(res_u25_bool) else "LOSS"

        def outcome_u15():
            if pd.isna(res_u15_bool):
                return "PENDING"
            return "WIN" if bool(res_u15_bool) else "LOSS"

        rows.append({
            "date": r["date"], "game_id": r["game_id"], "matchup": matchup,

            "home_team": home_tm,
            "home_U2.5_overall": h_u25_overall, "home_U2.5_home": h_u25_home,
            "home_U1.5_10_overall": h_u15_overall, "home_U1.5_10_home": h_u15_home,

            "away_team": away_tm,
            "away_U2.5_overall": a_u25_overall, "away_U2.5_away": a_u25_away,
            "away_U1.5_10_overall": a_u15_overall, "away_U1.5_10_away": a_u15_away,

            # avg goals
            "home_AVG_1P_overall": h_avg1p_overall, "home_AVG_1P_home": h_avg1p_home,
            "home_AVG_1st10_overall": h_avg10_overall, "home_AVG_1st10_home": h_avg10_home,
            "away_AVG_1P_overall": a_avg1p_overall, "away_AVG_1P_away": a_avg1p_away,
            "away_AVG_1st10_overall": a_avg10_overall, "away_AVG_1st10_away": a_avg10_away,

            # composite % + avg-goals
            "U2.5_overall_avg": u25_overall_avg, "U2.5_split_avg": u25_split_avg,
            "U1.5_10_overall_avg": u15_overall_avg, "U1.5_10_split_avg": u15_split_avg,
            "U2.5_overall_avg_goals": u25_overall_avg_goals, "U2.5_split_avg_goals": u25_split_avg_goals,
            "U1.5_10_overall_avg_goals": u15_overall_avg_goals, "U1.5_10_split_avg_goals": u15_split_avg_goals,

            # predictions
            "PRED_U2.5_OVERALL": pred_u25_overall,
            "PRED_U2.5_SPLIT":   pred_u25_split,
            "PRED_U1.5_10_OVERALL": pred_u15_overall,
            "PRED_U1.5_10_SPLIT":   pred_u15_split,

            # results & totals (team splits omitted in backtest sheet to keep it lean)
            "home_goals_1P": home_g1p, "away_goals_1P": away_g1p, "total_goals_1P": tot1p,
            "Outcome_U2.5_1P": outcome_u25(),
            "home_goals_10": home_g10, "away_goals_10": away_g10, "total_goals_10": tot10,
            "Outcome_U1.5_10": outcome_u15(),
        })

    df = pd.DataFrame(rows)
    return df[cols] if not df.empty else pd.DataFrame(columns=cols)

def make_best_bets_tables(day_df: pd.DataFrame):
    empty = [
        "matchup","composite_pct","home_component","away_component",
        "home_avg_goals","away_avg_goals","composite_avg_goals",
        "total_goals","Outcome"
    ]
    if day_df.empty:
        return (pd.DataFrame(columns=empty),)*4

    def table(flag_col, comp_col, home_pct_col, away_pct_col,
              home_avg_col, away_avg_col, composite_avg_col,
              total_col, outcome_col):
        sub = day_df[day_df[flag_col] == True].copy()
        sub = sub.assign(
            composite_pct=sub[comp_col].astype(float),
            home_component=sub[home_pct_col].astype(float),
            away_component=sub[away_pct_col].astype(float),
            home_avg_goals=sub[home_avg_col].astype(float),
            away_avg_goals=sub[away_avg_col].astype(float),
            composite_avg_goals=sub[composite_avg_col].astype(float),
            total_goals=sub[total_col].astype(int),
            Outcome=sub[outcome_col].astype(str),
        )
        keep = [
            "matchup","composite_pct","home_component","away_component",
            "home_avg_goals","away_avg_goals","composite_avg_goals",
            "total_goals","Outcome"
        ]
        sub = sub[keep].sort_values(
            by=["composite_pct","composite_avg_goals"],
            ascending=[False, True]
        )
        return sub

    t1 = table("PRED_U2.5_OVERALL","U2.5_overall_avg","home_U2.5_overall","away_U2.5_overall",
               "home_AVG_1P_overall","away_AVG_1P_overall","U2.5_overall_avg_goals",
               "total_goals_1P","Outcome_U2.5_1P")
    t2 = table("PRED_U2.5_SPLIT","U2.5_split_avg","home_U2.5_home","away_U2.5_away",
               "home_AVG_1P_home","away_AVG_1P_away","U2.5_split_avg_goals",
               "total_goals_1P","Outcome_U2.5_1P")
    t3 = table("PRED_U1.5_10_OVERALL","U1.5_10_overall_avg","home_U1.5_10_overall","away_U1.5_10_overall",
               "home_AVG_1st10_overall","away_AVG_1st10_overall","U1.5_10_overall_avg_goals",
               "total_goals_10","Outcome_U1.5_10")
    t4 = table("PRED_U1.5_10_SPLIT","U1.5_10_split_avg","home_U1.5_10_home","away_U1.5_10_away",
               "home_AVG_1st10_home","away_AVG_1st10_away","U1.5_10_split_avg_goals",
               "total_goals_10","Outcome_U1.5_10")
    return t1, t2, t3, t4

def tune_threshold(df, comp_col, result_col, min_signals=10):
    best = {"thr": None, "signals": 0, "hits": 0, "hit_rate": 0.0}
    for thr in np.round(np.arange(0.50, 0.70, 0.005), 3):
        sig = df[comp_col] >= thr
        signals = int(sig.sum())
        if signals < min_signals:
            continue
        hits = int((sig & df[result_col].fillna(False)).sum())
        hr = hits / signals if signals else 0
        if hr > best["hit_rate"]:
            best = {"thr": float(thr), "signals": signals, "hits": hits, "hit_rate": float(hr)}
    return best

def main():
    client = NHLClient()
    today = current_local_date()
    season_start = infer_regular_season_start(today)

    cumulative_teams = []
    index_rows = []
    all_preds = []

    with pd.ExcelWriter(OUTPUT_FILENAME, engine="xlsxwriter") as xw:
        wb = xw.book
        pct_fmt = wb.add_format({"num_format": "0.0%"})
        avg_fmt = wb.add_format({"num_format": "0.00"})
        header_fmt = wb.add_format({"bold": True, "bg_color": "#e8f1ff", "border": 1})
        hit_fmt = wb.add_format({"bg_color": "#c6efce", "font_color": "#006100"})
        miss_fmt = wb.add_format({"bg_color": "#ffc7ce", "font_color": "#9c0006"})
        bold = wb.add_format({"bold": True})

        d = season_start
        while d < today:
            ds = d.isoformat()

            # aggregates from season_start .. (d-1)
            cum_team_df = pd.concat(cumulative_teams, ignore_index=True) if cumulative_teams else pd.DataFrame()
            overall, home, away = aggregate_views(cum_team_df)

            # fetch the day (for results and schedule)
            day_games_df, day_team_df = fetch_day_stats(client, ds)

            # build the prediction sheet for ds (using aggregates prior to ds)
            day_pred_df = build_day_prediction_sheet(day_games_df, overall, home, away, ds)
            sheet_name = ds
            day_pred_df.to_excel(xw, sheet_name=sheet_name, index=False)
            sh = xw.sheets[sheet_name]

            # collect for tuning
            if not day_pred_df.empty:
                all_preds.append(day_pred_df[[
                    "U2.5_overall_avg","U2.5_split_avg","U1.5_10_overall_avg","U1.5_10_split_avg",
                    "Outcome_U2.5_1P","Outcome_U1.5_10"
                ]].copy().assign(
                    RESULT_U2_5=lambda d: d["Outcome_U2.5_1P"]=="WIN",
                    RESULT_U1_5_10=lambda d: d["Outcome_U1.5_10"]=="WIN"
                ))

            # column formats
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
            for name in pct_cols:
                if name in day_pred_df.columns:
                    idx = day_pred_df.columns.get_loc(name)
                    sh.set_column(idx, idx, 14, pct_fmt)
            for name in avg_cols:
                if name in day_pred_df.columns:
                    idx = day_pred_df.columns.get_loc(name)
                    sh.set_column(idx, idx, 14, avg_fmt)

            # conditional formats: highlight composites meeting thresholds
            if not day_pred_df.empty:
                first_data_row = 1
                last_row = first_data_row + len(day_pred_df) - 1
                # green for meeting threshold
                for col_name, threshold in [
                    ("U2.5_overall_avg", THRESH_OVERALL_U25),
                    ("U2.5_split_avg",   THRESH_SPLIT_U25),
                    ("U1.5_10_overall_avg", THRESH_OVERALL_U15),
                    ("U1.5_10_split_avg",   THRESH_SPLIT_U15),
                ]:
                    col_idx = day_pred_df.columns.get_loc(col_name)
                    sh.conditional_format(first_data_row, col_idx, last_row, col_idx, {
                        "type": "cell", "criteria": ">=", "value": threshold, "format": hit_fmt
                    })
                # hit/miss for outcomes if you want (we retain only outcomes text)

            # Best Bets blocks with avg-goals and sorting
            def tidy(df, flag_col, comp_col, home_pct, away_pct, home_avg, away_avg, comp_avg_goals, total_col, outcome_col):
                sub = df[df[flag_col]==True].copy()
                sub["composite_pct"] = sub[comp_col]
                sub["home_component"] = sub[home_pct]
                sub["away_component"] = sub[away_pct]
                sub["home_avg_goals"] = sub[home_avg]
                sub["away_avg_goals"] = sub[away_avg]
                sub["composite_avg_goals"] = sub[comp_avg_goals]
                sub["total_goals"] = sub[total_col]
                sub["Outcome"] = sub[outcome_col]
                keep = ["matchup","composite_pct","home_component","away_component",
                        "home_avg_goals","away_avg_goals","composite_avg_goals",
                        "total_goals","Outcome"]
                sub = sub[keep].sort_values(by=["composite_pct","composite_avg_goals"], ascending=[False, True])
                return sub

            t1 = tidy(day_pred_df, "PRED_U2.5_OVERALL","U2.5_overall_avg","home_U2.5_overall","away_U2.5_overall",
                      "home_AVG_1P_overall","away_AVG_1P_overall","U2.5_overall_avg_goals",
                      "total_goals_1P","Outcome_U2.5_1P")
            t2 = tidy(day_pred_df, "PRED_U2.5_SPLIT","U2.5_split_avg","home_U2.5_home","away_U2.5_away",
                      "home_AVG_1P_home","away_AVG_1P_away","U2.5_split_avg_goals",
                      "total_goals_1P","Outcome_U2.5_1P")
            t3 = tidy(day_pred_df, "PRED_U1.5_10_OVERALL","U1.5_10_overall_avg","home_U1.5_10_overall","away_U1.5_10_overall",
                      "home_AVG_1st10_overall","away_AVG_1st10_overall","U1.5_10_overall_avg_goals",
                      "total_goals_10","Outcome_U1.5_10")
            t4 = tidy(day_pred_df, "PRED_U1.5_10_SPLIT","U1.5_10_split_avg","home_U1.5_10_home","away_U1.5_10_away",
                      "home_AVG_1st10_home","away_AVG_1st10_away","U1.5_10_split_avg_goals",
                      "total_goals_10","Outcome_U1.5_10")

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
                        col_idx = df.columns.get_loc(nm)
                        sh.set_column(col_idx, col_idx, 14, wb.add_format({"num_format": "0.0%"}))
                for nm in ("home_avg_goals","away_avg_goals","composite_avg_goals"):
                    if nm in df.columns:
                        col_idx = df.columns.get_loc(nm)
                        sh.set_column(col_idx, col_idx, 14, wb.add_format({"num_format": "0.00"}))
                return startrow + 2 + len(df) + 1

            startrow = write_block("Best Bets — 1P Under 2.5 (Overall)",            t1, startrow)
            startrow = write_block("Best Bets — 1P Under 2.5 (Home vs Away Split)",  t2, startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Overall)",       t3, startrow)
            startrow = write_block("Best Bets — First 10 Under 1.5 (Home vs Away)",  t4, startrow)

            # index summary
            idx_row = {
                "date": ds,
                "games": int(day_games_df["game_id"].nunique()) if not day_games_df.empty else 0,
                "signals_u2.5_overall": int((day_pred_df.get("PRED_U2.5_OVERALL")==True).sum()),
                "signals_u2.5_split":   int((day_pred_df.get("PRED_U2.5_SPLIT")==True).sum()),
                "signals_u1.5_10_overall": int((day_pred_df.get("PRED_U1.5_10_OVERALL")==True).sum()),
                "signals_u1.5_10_split":   int((day_pred_df.get("PRED_U1.5_10_SPLIT")==True).sum()),
            }
            index_rows.append(idx_row)

            # accumulate AFTER predictions
            if not day_team_df.empty:
                cumulative_teams.append(day_team_df)

            d += timedelta(days=1)

        # INDEX sheet
        index_df = pd.DataFrame(index_rows)
        if not index_df.empty:
            index_df.to_excel(xw, sheet_name="INDEX", index=False)

        # TUNING (from all_preds)
        if all_preds:
            df_all = pd.concat(all_preds, ignore_index=True)
            recs = []
            for typ, comp_col, res_col in [
                ("U2.5 Overall","U2.5_overall_avg","RESULT_U2_5"),
                ("U2.5 Split",  "U2.5_split_avg",  "RESULT_U2_5"),
                ("U1.5 Overall","U1.5_10_overall_avg","RESULT_U1_5_10"),
                ("U1.5 Split",  "U1.5_10_split_avg",  "RESULT_U1_5_10"),
            ]:
                best = tune_threshold(df_all, comp_col, res_col, min_signals=10)
                recs.append({
                    "type": typ,
                    "best_threshold": best["thr"],
                    "signals": best["signals"],
                    "hits": best["hits"],
                    "hit_rate": round(best["hit_rate"], 3),
                })
            tuning_df = pd.DataFrame(recs)
            tuning_df.to_excel(xw, sheet_name="TUNING", index=False)

    print(f"Done. Wrote: {OUTPUT_FILENAME}")

if __name__ == "__main__":
    main()
