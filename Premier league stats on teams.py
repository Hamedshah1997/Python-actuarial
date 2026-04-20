# =============================================================
# EPL PATTERN SCANNER — Python 3.12 compatible
# =============================================================
# INSTALL FIRST (run in your terminal):
#
#   pip install understatapi pandas
#
# Then run:   python epl_pattern_scanner.py
# =============================================================

import pandas as pd
import warnings
warnings.filterwarnings('ignore')

try:
    from understatapi import UnderstatClient
except ImportError:
    print("Missing package. Run:  pip install understatapi pandas")
    exit()


# =============================================================
# STAGE 1 — PULL DATA
# =============================================================

def pull_data(seasons=None):
    """
    Pulls match data for each season from Understat.
    The actual JSON structure per match is:
        m["h"]["title"]    -> home team name
        m["a"]["title"]    -> away team name
        m["goals"]["h"]    -> home goals scored
        m["goals"]["a"]    -> away goals scored
        m["xG"]["h"]       -> home xG
        m["xG"]["a"]       -> away xG
        m["datetime"]      -> match date
    """
    if seasons is None:
        seasons = ["2018", "2019", "2020", "2021", "2022", "2023", "2024"]

    all_rows = []

    with UnderstatClient() as understat:
        for season in seasons:
            print(f"  Fetching {season}/{int(season)+1} season...")
            try:
                matches = understat.league(league="EPL").get_match_data(season=season)

                # DEBUG: uncomment these 2 lines if something looks wrong again
                # print("Sample match keys:", list(matches[0].keys()))
                # print("Sample match:", matches[0])

                for m in matches:
                    # Skip upcoming fixtures (no result yet)
                    if not m.get("isResult"):
                        continue

                    h_goals = int(m["goals"].get("h", 0) or 0)
                    a_goals = int(m["goals"].get("a", 0) or 0)
                    h_xg    = float(m["xG"].get("h", 0) or 0)
                    a_xg    = float(m["xG"].get("a", 0) or 0)

                    # Add one row for home team, one for away team
                    all_rows.append({
                        "season":   season,
                        "date":     m.get("datetime", ""),
                        "team":     m["h"]["title"],
                        "opponent": m["a"]["title"],
                        "scored":   h_goals,
                        "missed":   a_goals,
                        "xG":       h_xg,
                        "xGA":      a_xg,
                        "is_home":  True,
                    })
                    all_rows.append({
                        "season":   season,
                        "date":     m.get("datetime", ""),
                        "team":     m["a"]["title"],
                        "opponent": m["h"]["title"],
                        "scored":   a_goals,
                        "missed":   h_goals,
                        "xG":       a_xg,
                        "xGA":      h_xg,
                        "is_home":  False,
                    })

            except Exception as e:
                print(f"    Could not fetch {season}: {e}")

    print(f"  Done — {len(all_rows)} team-match records loaded.\n")
    return pd.DataFrame(all_rows)


# =============================================================
# STAGE 2 — CLEAN & STRUCTURE
# =============================================================

def clean_data(df):
    """Add result and pattern columns."""
    df = df.copy()
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df = df.sort_values(["season", "date"]).reset_index(drop=True)

    # Gameweek = rank of each unique date within a season
    df["gameweek"] = df.groupby("season")["date"].transform(
        lambda x: x.rank(method="dense").astype(int)
    )

    df["won"]         = df["scored"] > df["missed"]
    df["drawn"]       = df["scored"] == df["missed"]
    df["lost"]        = df["scored"] < df["missed"]
    df["clean_sheet"] = df["missed"] == 0
    df["btts"]        = (df["scored"] > 0) & (df["missed"] > 0)
    df["over_2_5"]    = (df["scored"] + df["missed"]) > 2.5
    df["total_goals"] = df["scored"] + df["missed"]
    df["xG_diff"]     = df["scored"] - df["xG"]  # positive = outperforming xG

    return df


# =============================================================
# STAGE 3 — PATTERN SCANNER FUNCTIONS
# =============================================================

def slow_starters(df, gw_threshold=5, max_win_rate=0.35, min_seasons=3):
    """Teams with consistently low win rates in their first N games."""
    early  = df[df["gameweek"] <= gw_threshold]
    rate   = early.groupby(["team", "season"])["won"].mean()
    avg    = rate.groupby("team").mean()
    count  = rate.groupby("team").count()
    result = avg[(avg <= max_win_rate) & (count >= min_seasons)]
    return result.sort_values().rename("early_win_rate")


def strong_finishers(df, last_n_gws=5, min_win_rate=0.6, min_seasons=3):
    """Teams with consistently high win rates in their last N games."""
    season_max = df.groupby(["team", "season"])["gameweek"].transform("max")
    late   = df[df["gameweek"] >= (season_max - last_n_gws)]
    rate   = late.groupby(["team", "season"])["won"].mean()
    avg    = rate.groupby("team").mean()
    count  = rate.groupby("team").count()
    result = avg[(avg >= min_win_rate) & (count >= min_seasons)]
    return result.sort_values(ascending=False).rename("late_win_rate")


def recurring_clean_sheet_teams(df, min_rate=0.40, min_seasons=3):
    """Teams with consistently high clean sheet rates."""
    rate   = df.groupby(["team", "season"])["clean_sheet"].mean()
    avg    = rate.groupby("team").mean()
    count  = rate.groupby("team").count()
    result = avg[(avg >= min_rate) & (count >= min_seasons)]
    return result.sort_values(ascending=False).rename("clean_sheet_rate")


def xg_underperformers(df, threshold=-0.25, min_seasons=3):
    """Teams that consistently score fewer goals than their xG predicts."""
    avg     = df.groupby(["team", "season"])["xG_diff"].mean()
    overall = avg.groupby("team").mean()
    count   = avg.groupby("team").count()
    result  = overall[(overall <= threshold) & (count >= min_seasons)]
    return result.sort_values().rename("avg_xG_diff")


def xg_overperformers(df, threshold=0.25, min_seasons=3):
    """Teams that consistently score more goals than their xG predicts."""
    avg     = df.groupby(["team", "season"])["xG_diff"].mean()
    overall = avg.groupby("team").mean()
    count   = avg.groupby("team").count()
    result  = overall[(overall >= threshold) & (count >= min_seasons)]
    return result.sort_values(ascending=False).rename("avg_xG_diff")


def home_away_splits(df, min_seasons=3):
    """Teams with the biggest gap between home and away win rates."""
    home   = df[df["is_home"]].groupby(["team","season"])["won"].mean().groupby("team").mean()
    away   = df[~df["is_home"]].groupby(["team","season"])["won"].mean().groupby("team").mean()
    gap    = (home - away).dropna()
    count  = df.groupby("team")["season"].nunique()
    result = gap[count >= min_seasons]
    return result.sort_values(ascending=False).rename("home_away_win_gap")


def gameweek_patterns(df, target_gw, min_seasons=3, min_rate=0.6):
    """Teams that consistently win in a specific gameweek."""
    gw_data  = df[df["gameweek"] == target_gw]
    win_rate = gw_data.groupby(["team", "season"])["won"].mean()
    avg      = win_rate.groupby("team").mean()
    count    = win_rate.groupby("team").count()
    result   = avg[(avg >= min_rate) & (count >= min_seasons)]
    return result.sort_values(ascending=False).rename(f"gw{target_gw}_win_rate")


def h2h_patterns(df, team_a, team_b, min_matches=4):
    """
    Historical patterns when two specific teams meet.
    Returns a dict, or None if not enough data.
    """
    h2h = df[(df["team"] == team_a) & (df["opponent"] == team_b)]
    if len(h2h) < min_matches:
        return None
    return {
        "matches":            len(h2h),
        "team_a_win_rate":    f"{h2h['won'].mean()*100:.0f}%",
        "btts_rate":          f"{h2h['btts'].mean()*100:.0f}%",
        "over_2_5_rate":      f"{h2h['over_2_5'].mean()*100:.0f}%",
        "avg_goals":          f"{h2h['total_goals'].mean():.1f}",
        "team_a_clean_sheet": f"{h2h['clean_sheet'].mean()*100:.0f}%",
    }


def high_btts_fixtures(df, min_rate=0.65, min_matches=4):
    """Fixture pairings that historically produce BTTS most often."""
    btts   = df.groupby(["team", "opponent"])["btts"].agg(["mean", "count"])
    result = btts[(btts["mean"] >= min_rate) & (btts["count"] >= min_matches)]
    return result.sort_values("mean", ascending=False).rename(
        columns={"mean": "btts_rate", "count": "matches"}
    )


# =============================================================
# STAGE 4 — PRE-GAMEWEEK REPORT
# =============================================================

def pregameweek_report(upcoming_fixtures, df, target_gw=None):
    """
    Prints all relevant patterns for each fixture.

    Usage:
        fixtures = [("Liverpool", "Arsenal"), ("Chelsea", "Manchester City")]
        pregameweek_report(fixtures, df, target_gw=32)
    """
    print("\n" + "=" * 62)
    print("  PRE-GAMEWEEK PATTERN REPORT")
    print("=" * 62)

    slow    = slow_starters(df)
    strong  = strong_finishers(df)
    xg_bad  = xg_underperformers(df)
    xg_good = xg_overperformers(df)
    cs      = recurring_clean_sheet_teams(df)
    h_a     = home_away_splits(df)
    gw_pats = gameweek_patterns(df, target_gw) if target_gw else pd.Series(dtype=float)

    for home, away in upcoming_fixtures:
        print(f"\n  {home.upper()}  vs  {away.upper()}")
        print("  " + "-" * 46)
        findings = []

        # H2H
        h2h = h2h_patterns(df, home, away)
        if h2h:
            findings.append(
                f"H2H ({h2h['matches']} games): {home} win {h2h['team_a_win_rate']} | "
                f"BTTS {h2h['btts_rate']} | Over 2.5 {h2h['over_2_5_rate']} | "
                f"Avg goals {h2h['avg_goals']}"
            )

        for team in [home, away]:
            if team in slow.index:
                findings.append(f"⚠️  {team}: slow starter — {slow[team]*100:.0f}% win rate in first 5 GWs")
            if team in strong.index:
                findings.append(f"💪 {team}: strong finisher — {strong[team]*100:.0f}% win rate in last 5 GWs")
            if team in xg_bad.index:
                findings.append(f"📉 {team}: underperforms xG by {abs(xg_bad[team]):.2f} goals/game — due a correction")
            if team in xg_good.index:
                findings.append(f"📈 {team}: outperforms xG by {xg_good[team]:.2f} goals/game — clinical")
            if team in cs.index:
                findings.append(f"🧤 {team}: clean sheet {cs[team]*100:.0f}% of the time")
            if target_gw and team in gw_pats.index:
                findings.append(f"📅 {team}: win {gw_pats[team]*100:.0f}% of GW{target_gw} fixtures historically")

        if home in h_a.index and h_a[home] > 0.25:
            findings.append(f"🏠 {home}: +{h_a[home]*100:.0f}% win rate at home vs away")
        if away in h_a.index and h_a[away] < -0.2:
            findings.append(f"✈️  {away}: notably weak away from home")

        if findings:
            for f in findings:
                print(f"    → {f}")
        else:
            print("    No strong patterns found for this fixture")

    print("\n" + "=" * 62)
    print("  END OF REPORT")
    print("=" * 62 + "\n")


def league_wide_summary(df):
    """Prints league-wide pattern summary."""
    print("\n" + "=" * 62)
    print("  LEAGUE-WIDE PATTERN SUMMARY")
    print("=" * 62)

    sections = [
        ("Slowest starters",           slow_starters(df),             "{:.0f}%",  lambda v: v*100),
        ("Strongest finishers",        strong_finishers(df),          "{:.0f}%",  lambda v: v*100),
        ("Biggest xG underperformers", xg_underperformers(df),        "{:.2f} goals/game below xG", lambda v: v),
        ("Best clean sheet teams",     recurring_clean_sheet_teams(df),"{:.0f}%",  lambda v: v*100),
        ("Biggest home/away splits",   home_away_splits(df),          "+{:.0f}% at home vs away", lambda v: v*100),
    ]

    for title, series, fmt, transform in sections:
        print(f"\n  {title}:")
        for team, val in series.head(5).items():
            print(f"    {team:<28} {fmt.format(transform(val))}")

    print("\n  Fixture pairings most likely to produce BTTS:")
    for (team, opp), row in high_btts_fixtures(df).head(5).iterrows():
        print(f"    {team} vs {opp:<22} {row['btts_rate']*100:.0f}%  ({int(row['matches'])} games)")

    print()


# =============================================================
# FULL PIPELINE
# =============================================================

def run(upcoming_fixtures, target_gw=None, seasons=None):
    """
    Runs everything end-to-end.

    Team names must match Understat spelling exactly:
        "Manchester City"          "Manchester United"
        "Tottenham"                "Newcastle United"
        "Wolverhampton Wanderers"  "Nottingham Forest"
        "West Ham"                 "Leicester"
        "Brighton"                 "Aston Villa"
        "Crystal Palace"           "Brentford"
        "Fulham"                   "Everton"
        "Southampton"              "Burnley"
        "Chelsea"                  "Arsenal"
        "Liverpool"                "Leeds"
        "Ipswich"                  "Sunderland"
    """
    print("\nStep 1/3 — Pulling data from Understat...")
    df_raw = pull_data(seasons)

    print("Step 2/3 — Cleaning data...")
    df = clean_data(df_raw)

    print("Step 3/3 — Running pattern scanner...")
    pregameweek_report(upcoming_fixtures, df, target_gw)
    league_wide_summary(df)

    return df


# =============================================================
# ✏️  EDIT ONLY THIS SECTION EACH GAMEWEEK
# =============================================================

if __name__ == "__main__":

    # ✏️  This weekend's fixtures (home team first)
    this_weeks_fixtures = [
        ("Liverpool", "Arsenal"),
        ("Chelsea", "Manchester City"),
        ("Manchester United", "Tottenham"),
        ("Newcastle United", "Aston Villa"),
        ("Brighton", "Wolverhampton Wanderers"),
    ]

    # ✏️  Current gameweek number
    this_gameweek = 32

    df = run(
        upcoming_fixtures=this_weeks_fixtures,
        target_gw=this_gameweek,
        seasons=["2018", "2019", "2020", "2021", "2022", "2023", "2024"]
    )