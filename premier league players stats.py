# =============================================================
# EPL PLAYER STATS FINDER
# Pulls player data directly from FBref (no scraper library)
# + Understat for xG metrics
# =============================================================
# INSTALL:
#   pip install pandas requests lxml understatapi
#
# RUN:
#   python epl_player_stats.py
# =============================================================

import pandas as pd
import requests
import time
import warnings
warnings.filterwarnings("ignore")

try:
    from understatapi import UnderstatClient
except ImportError:
    print("Run:  pip install understatapi")
    exit()


# =============================================================
# CONFIG
# =============================================================

MIN_MINUTES  = 500     # ignore players with fewer minutes than this
TOP_N        = 7       # how many players to show per category
USTAT_SEASON = "2024"  # Understat season (year the season started)

# FBref stat pages for current EPL season
# If a page 404s next season, just update the URL slug
FBREF_PAGES = {
    "standard":  "https://fbref.com/en/comps/9/stats/Premier-League-Stats",
    "shooting":  "https://fbref.com/en/comps/9/shooting/Premier-League-Stats",
    "passing":   "https://fbref.com/en/comps/9/passing/Premier-League-Stats",
    "possession":"https://fbref.com/en/comps/9/possession/Premier-League-Stats",
    "defense":   "https://fbref.com/en/comps/9/defense/Premier-League-Stats",
    "misc":      "https://fbref.com/en/comps/9/misc/Premier-League-Stats",
}

# Browser-like headers so FBref doesn't block the request
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


# =============================================================
# PART 1 — FETCH FBREF
# pandas.read_html reads HTML tables directly from a URL
# FBref pages have two header rows so we skip the top one
# =============================================================

def fetch_fbref_page(name, url):
    """
    Fetches one FBref stat page and returns a clean DataFrame.
    FBref uses a double header row — we flatten it here.
    Columns are prefixed with the stat type e.g. 'possession_PrgC'
    """
    print(f"  Fetching {name}...")
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()

        # FBref tables have multi-level headers — read_html flattens to tuples
        tables = pd.read_html(resp.text, header=[0, 1])

        # Find the main player stats table (always the biggest one)
        df = max(tables, key=len)

        # Flatten multi-level column names: ("Performance", "Gls") -> "Gls"
        # Keep just the second level — it's the actual stat name
        df.columns = [
            col[1] if isinstance(col, tuple) else col
            for col in df.columns
        ]

        # FBref repeats header rows every 25 rows — drop them
        df = df[df["Player"] != "Player"].reset_index(drop=True)

        # Drop squad total rows
        df = df[df["Player"].notna()]
        df = df[~df["Player"].str.contains("Squad Total|vs. Squad", na=True)]

        # Rename core identity columns
        df = df.rename(columns={
            "Player": "player",
            "Squad":  "team",
            "Pos":    "position",
            "Age":    "age",
            "90s":    "minutes_90s",
            "Min":    "minutes",
        })

        # Convert minutes_90s to actual minutes if minutes col missing
        if "minutes" not in df.columns and "minutes_90s" in df.columns:
            df["minutes_90s"] = pd.to_numeric(df["minutes_90s"], errors="coerce")
            df["minutes"] = df["minutes_90s"] * 90

        # Prefix all non-identity columns with stat type name
        keep_as_is = {"player", "team", "position", "age",
                      "minutes", "minutes_90s"}
        df = df.rename(columns={
            c: f"{name}_{c}"
            for c in df.columns
            if c not in keep_as_is
        })

        # Convert everything numeric that can be
        for col in df.columns:
            if col not in keep_as_is:
                df[col] = pd.to_numeric(df[col], errors="coerce")

        time.sleep(4)  # polite pause — FBref rate limits aggressive scrapers
        return df

    except Exception as e:
        print(f"  ⚠️  Could not fetch {name}: {e}")
        return None


def fetch_all_fbref():
    """Fetches all FBref stat pages and merges into one DataFrame."""
    print("\nFetching FBref data (this takes ~30 seconds)...")
    merged = None

    for name, url in FBREF_PAGES.items():
        df = fetch_fbref_page(name, url)
        if df is None:
            continue

        if merged is None:
            merged = df
        else:
            # Merge on player + team
            join_on = [c for c in ["player", "team"]
                       if c in df.columns and c in merged.columns]
            # Drop duplicate non-join columns before merging
            drop_cols = [c for c in df.columns
                         if c in merged.columns and c not in join_on]
            df = df.drop(columns=drop_cols)
            merged = merged.merge(df, on=join_on, how="outer")

    # Filter by minimum minutes
    if "minutes" in merged.columns:
        merged["minutes"] = pd.to_numeric(merged["minutes"], errors="coerce")
        merged = merged[merged["minutes"] >= MIN_MINUTES]

    print(f"  Done — {len(merged)} players with {MIN_MINUTES}+ minutes.\n")
    return merged


# =============================================================
# PART 2 — FETCH UNDERSTAT
# =============================================================

def fetch_understat(season=USTAT_SEASON):
    """Pulls Understat player stats — xG, xA, xGChain, etc."""
    print(f"Fetching Understat data for {season} season...")
    with UnderstatClient() as u:
        players = u.league(league="EPL").get_player_data(season=season)

    df = pd.DataFrame(players)
    numeric_cols = ["goals", "assists", "shots", "xG", "xA",
                    "time", "npg", "npxG", "key_passes",
                    "xGChain", "xGBuildup"]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df = df.rename(columns={
        "player_name": "player",
        "time":        "minutes",
        "npg":         "non_pen_goals",
        "npxG":        "non_pen_xG",
    })

    df = df[df["minutes"] >= MIN_MINUTES]
    print(f"  Done — {len(df)} players.\n")
    return df


# =============================================================
# PART 3 — INTERESTING STAT FINDER
# Each entry: column_name -> (label, unit, "top" or "bottom")
# "top"    = highest value is most interesting
# "bottom" = lowest value is most interesting (e.g. most fouls)
# =============================================================

INTERESTING_STATS = {

    # ATTACKING
    "standard_Gls":         ("⚽ Top scorers",                       "goals",        "top"),
    "standard_xG":          ("🎯 Most xG (expected goals)",          "xG",           "top"),
    "standard_xAG":         ("🎯 Most xAG (exp. assisted goals)",    "xAG",          "top"),
    "standard_Ast":         ("🅰️  Most assists",                     "assists",       "top"),
    "standard_G+A":         ("🔥 Most goal contributions",           "G+A",          "top"),
    "standard_G-PK":        ("⚽ Most non-penalty goals",            "goals",        "top"),

    # SHOOTING
    "shooting_Sh":          ("💥 Most shots",                        "shots",        "top"),
    "shooting_SoT":         ("🎯 Most shots on target",              "shots",        "top"),
    "shooting_SoT%":        ("🎯 Best shot accuracy",                "%",            "top"),
    "shooting_Dist":        ("📏 Longest avg shot distance",         "yards",        "top"),
    "shooting_npxG/Sh":     ("💎 Highest xG per shot (shot quality)","xG/shot",      "top"),

    # PASSING
    "passing_KP":           ("🔑 Most key passes",                   "passes",       "top"),
    "passing_PrgP":         ("➡️  Most progressive passes",          "passes",       "top"),
    "passing_1/3":          ("📦 Most passes into final third",      "passes",       "top"),
    "passing_PPA":          ("📦 Most passes into penalty area",     "passes",       "top"),
    "passing_CrsPA":        ("🌐 Most crosses into penalty area",    "crosses",      "top"),
    "passing_Cmp%":         ("✅ Best pass completion rate",         "%",            "top"),

    # DRIBBLING & CARRYING
    "possession_Succ":      ("🏃 Most successful dribbles",          "dribbles",     "top"),
    "possession_Att":       ("🏃 Most dribble attempts",             "attempts",     "top"),
    "possession_Succ%":     ("🏃 Best dribble success rate",         "%",            "top"),
    "possession_PrgC":      ("➡️  Most progressive carries",         "carries",      "top"),
    "possession_TotDist":   ("📏 Most total carry distance",         "yards",        "top"),
    "possession_PrgDist":   ("📏 Most progressive carry distance",   "yards",        "top"),
    "possession_Mis":       ("❌ Most times dispossessed/miscontrol","times",        "bottom"),

    # DEFENDING
    "defense_Tkl":          ("🛡️  Most tackles",                     "tackles",      "top"),
    "defense_TklW":         ("🛡️  Most tackles won",                 "tackles",      "top"),
    "defense_Int":          ("✋ Most interceptions",                "interceptions","top"),
    "defense_Press":        ("⚡ Most pressures",                    "pressures",    "top"),
    "defense_Succ%":        ("⚡ Best pressure success rate",        "%",            "top"),
    "defense_Clr":          ("🧹 Most clearances",                   "clearances",   "top"),
    "defense_Blocks":       ("🚫 Most blocks",                       "blocks",       "top"),

    # MISC
    "misc_CrdY":            ("🟨 Most yellow cards",                 "cards",        "bottom"),
    "misc_Fls":             ("⚠️  Most fouls committed",             "fouls",        "bottom"),
    "misc_Fld":             ("🤸 Most fouls won",                    "fouls",        "top"),
    "misc_Won%":            ("✈️  Best aerial duel win rate",         "%",            "top"),
    "misc_AerWon":          ("✈️  Most aerial duels won",             "aerials",      "top"),
}


def print_leaderboard(df, col, label, unit, direction, top_n=TOP_N):
    """Prints a single stat leaderboard."""
    if col not in df.columns:
        return
    sub = df[["player", "team", col]].dropna(subset=[col])
    sub[col] = pd.to_numeric(sub[col], errors="coerce")
    sub = sub.dropna(subset=[col])
    if sub.empty or sub[col].max() == 0:
        return

    ranked = sub.nlargest(top_n, col) if direction == "top" \
             else sub.nsmallest(top_n, col)

    print(f"\n  {label}")
    print("  " + "-" * 52)
    for i, (_, row) in enumerate(ranked.iterrows(), 1):
        val  = row[col]
        fmt  = f"{val:.1f}" if isinstance(val, float) else str(int(val))
        team = str(row.get("team", "")).strip()
        print(f"  {i:>2}. {str(row['player']):<26} {fmt:>7} {unit:<14} {team}")


def find_interesting_stats(df_fbref, df_understat):
    """Runs all leaderboards."""

    print("\n" + "=" * 65)
    print("  EPL PLAYER STAT LEADERS  —  CURRENT SEASON")
    print(f"  Min {MIN_MINUTES} minutes | Top {TOP_N} per category")
    print("=" * 65)

    # FBref leaderboards
    for col, (label, unit, direction) in INTERESTING_STATS.items():
        print_leaderboard(df_fbref, col, label, unit, direction)

    # Understat-specific leaderboards
    print("\n\n  --- UNDERSTAT ADVANCED METRICS ---")

    understat_boards = [
        ("xGChain",    "⛓️  Highest xG chain (involved in most build-up)", "xGChain",  "top"),
        ("xGBuildup",  "🔧 Highest xG buildup (non-shot involvement)",    "xGBuildup","top"),
        ("non_pen_xG", "🎯 Most non-penalty xG (Understat model)",        "npxG",     "top"),
    ]
    for col, label, unit, direction in understat_boards:
        print_leaderboard(df_understat, col, label, unit, direction)

    # Goals vs xG gap — the most blog-worthy stat
    print("\n\n  --- GOALS vs xG OVER/UNDERPERFORMANCE ---")
    df_u = df_understat.copy()
    df_u["xG_diff"] = df_u["goals"] - df_u["xG"]

    print(f"\n  🔥 Most goals ABOVE xG  (clinical / 'lucky'?)")
    print("  " + "-" * 52)
    for i, (_, row) in enumerate(df_u.nlargest(TOP_N, "xG_diff").iterrows(), 1):
        diff = row["xG_diff"]
        print(f"  {i:>2}. {str(row['player']):<26} "
              f"+{diff:.2f}  ({int(row['goals'])}g from {row['xG']:.1f} xG)")

    print(f"\n  📉 Most goals BELOW xG  (due a correction?)")
    print("  " + "-" * 52)
    for i, (_, row) in enumerate(df_u.nsmallest(TOP_N, "xG_diff").iterrows(), 1):
        diff = row["xG_diff"]
        print(f"  {i:>2}. {str(row['player']):<26} "
              f" {diff:.2f}  ({int(row['goals'])}g from {row['xG']:.1f} xG)")

    print("\n" + "=" * 65 + "\n")


# =============================================================
# DEBUG HELPER — run with show_columns=True to see all columns
# =============================================================

def print_columns(df_fbref):
    """Prints every column name with a sample value."""
    print("\nAll available FBref columns:")
    for c in sorted(df_fbref.columns):
        sample = df_fbref[c].dropna().head(1).values
        val    = sample[0] if len(sample) else "N/A"
        print(f"  {c:<50}  e.g. {val}")


# =============================================================
# ENTRY POINT
# =============================================================

def run(show_columns=False):
    df_fbref     = fetch_all_fbref()
    df_understat = fetch_understat()

    if show_columns:
        print_columns(df_fbref)
        return df_fbref, df_understat

    find_interesting_stats(df_fbref, df_understat)
    return df_fbref, df_understat


if __name__ == "__main__":
    # show_columns=True prints every column name — useful if output
    # looks wrong or you want to add new stats to INTERESTING_STATS
    df_fbref, df_understat = run(show_columns=False)