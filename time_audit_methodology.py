"""
GMFC Time-Audit Methodology
============================

Reusable functions for interpreting the PowerShell window-activity logs
(Watch-WindowActivity.ps1 output, dual-machine: clayt-laptop + DESKTOP-A3FQ9A0,
logged MachineName in data is 'GMFC' / 'DESKTOP-A3FQ9A0') and the GMFC
production Supabase tree-creation data, in order to reconstruct what Clayton
actually did during a given stretch of June 2026.

Every function below encodes a rule that was *wrong on the first pass* and
corrected through back-and-forth validation against Clayton's lived memory
of the month. The comments document the wrong version too, because the
wrong version is exactly what a naive re-implementation would do.

Known unresolved items (not solved by this script):
  1. "AI assistant (Claude)" time is internally heterogeneous (project work,
     systems-build, security training, personal life) and currently requires
     manual sequence-reading to disambiguate (see `check_alternation` below).
     Open idea, not yet built: wrap a Claude API call per-conversation that
     reads the conversation context + surrounding window titles and answers
     a simple yes/no "is this related to the nearby activity?" -- would
     semi-automate what this script currently leaves to manual judgment.
  2. ChatGPT usage is invisible by title alone (it doesn't self-label like
     Claude does -- see `categorize_activity`). Detection requires finding
     an adjacent literal "ChatGPT - Brave" tab or a "chatgpt.com wants to
     open" permission-prompt row nearby. Not yet swept across the full
     dataset -- only spot-checked.
  3. Bare PowerShell windows with no file/content in the title are a real,
     currently-unresolvable gap (~5h/month in June). No content signal
     exists to attribute them further without deeper correlation work.
  4. This whole class of "what was Claude actually being used for" analysis
     is expected to need an ongoing manual sweep -- it is fuzzier than the
     directory-path-based project attribution, which is close to fully
     mechanical. Don't expect this script to become hands-off.
"""

import re
import pandas as pd


# ---------------------------------------------------------------------------
# STEP 0: Load + clean the raw CSV
# ---------------------------------------------------------------------------

def load_activity_log(path: str) -> pd.DataFrame:
    """
    Load one month's Watch-WindowActivity.ps1 CSV and remove the sleep/wake
    "ghost row" bug.

    THE BUG: when the machine sleeps and wakes, the logger computes the gap
    between the last pre-sleep timestamp and the first post-wake timestamp
    as if it were continuous foreground activity. This produces single rows
    with DurationSeconds in the tens of thousands (one was 204,950 seconds =
    57 hours, attributed to a LockApp / Idle window).

    VALIDATED FINDING (this session, May+June 2026 data): rows with
    DurationSeconds > 1800 (30 min) account for ~79% of *total logged
    duration* despite being <1% of rows. This matches Clayton's prior
    estimate of "74% of raw hours" affected. The threshold of 1800s is
    chosen because the 75th percentile of normal rows is ~30s -- anything
    in the *thousands* of seconds for a single window-poll interval is
    not real continuous use.

    NOTE: some monthly CSVs have an entirely empty 'Timestamp' column
    (seen in the May 2026 file) even though 'Date' and 'Time' are populated.
    Always reconstruct the timestamp from Date + Time, never trust the
    Timestamp column alone.
    """
    df = pd.read_csv(path, encoding="utf-8-sig")  # utf-8-sig strips the BOM
    # that otherwise prefixes the first column name (b'\xef\xbb\xbfTimestamp')
    df.columns = [c.strip() for c in df.columns]

    df["dt"] = pd.to_datetime(
        df["Date"].astype(str) + " " + df["Time"].astype(str), errors="coerce"
    )

    ghost_row_mask = df["DurationSeconds"] > 1800
    clean = df.loc[~ghost_row_mask & df["dt"].notna()].copy()
    clean = clean.sort_values("dt").reset_index(drop=True)
    return clean


# ---------------------------------------------------------------------------
# STEP 1: Project attribution via parent directory (the PRIMARY signal)
# ---------------------------------------------------------------------------

def resolve_project_directory(clean: pd.DataFrame, window_minutes: int = 90) -> pd.Series:
    """
    Attribute each row to a GMFC project folder name, e.g.
    "26-079 - Toronto Park Renos" or "26-063 - 40 Kingston Rd E - Ajax".

    PRIORITY ORDER (validated this session):
      1. DIRECT MATCH: the row's own WindowTitle contains the literal path
         "Forestry Consulting\\Reports\\<folder>". This works for Explorer
         and Excel, both of which show the full path in their title.
      2. FALLBACK: nearest-in-time row (within `window_minutes`) that DOES
         have a direct match. This is needed for progeCAD, which NEVER
         shows a folder path in its window title -- only the bare filename
         in brackets, e.g. "progeCAD 2025 Professional - [40 Kingston Rd;
         Ajax.dwg]". CAD filenames are an acceptable fallback ONLY when (a)
         no directory match exists nearby, AND (b) the filename itself
         isn't a third-party reference number (see note below).

    WHY 90 MINUTES, NOT "SAME DAY": an earlier pass used same-day matching
    and produced a false negative (a CAD session on 104-114 Finch Ave E
    looked unmatched) and, separately, risked false positives by pulling
    in an unrelated project's Explorer browsing from hours earlier in the
    day. Tightening to a window scoped around the actual CAD/file session
    span (not the whole day) and matching against the REAL folder name
    (not a loose keyword guess) resolved every case in this session's
    validation set.

    THIRD-PARTY NUMBER TRAP: a CAD filename or embedded drawing number can
    belong to someone else's numbering scheme and look like a GMFC project
    number. Example: "26-9035_RIOCAN_DURHAM CENTER_ARCH..." looked like it
    might be a new GMFC project, but the parent directory revealed it was
    actually a subfolder of GMFC project 26-063 (40 Kingston Rd E, Ajax) --
    "26-9035" was the architect's own drawing code, confirmed by an email
    thread referencing "AM#26-7023" as RioCan's separate internal reference.
    Directory resolves this ambiguity every time; filename numbers do not.
    """
    def direct_path(title: str):
        m = re.search(r"Forestry Consulting\\Reports\\([^\\]+)", str(title))
        return m.group(1).strip() if m else None

    clean = clean.copy()
    clean["proj_direct"] = clean["WindowTitle"].apply(direct_path)

    # Reference table: every row that resolved directly, used as the lookup
    # pool for the fallback merge below.
    ref = (
        clean[clean["proj_direct"].notna()][["dt", "proj_direct"]]
        .rename(columns={"proj_direct": "proj_ref"})
        .sort_values("dt")
        .reset_index(drop=True)
    )

    need_resolve = (
        clean[clean["proj_direct"].isna()][["dt"]]
        .copy()
        .sort_values("dt")
        .reset_index(drop=True)
    )
    merged = pd.merge_asof(
        need_resolve, ref, on="dt", direction="nearest",
        tolerance=pd.Timedelta(minutes=window_minutes),
    )

    resolved = clean["proj_direct"].copy()
    unresolved_idx = clean[clean["proj_direct"].isna()].index
    resolved.loc[unresolved_idx] = merged["proj_ref"].values
    return resolved


# ---------------------------------------------------------------------------
# STEP 2: Field-day detection
# ---------------------------------------------------------------------------

def detect_field_days(clean: pd.DataFrame, tree_df: pd.DataFrame) -> pd.DataFrame:
    """
    tree_df must have a 'mobile_created_at' column (tz-aware, local time)
    from the GMFC `trees` table, already filtered to Clayton's team and to
    the month in question.

    RULE 1 -- use mobile_created_at, never created_at:
    `created_at` is the DATABASE SYNC timestamp, not the field-capture time.
    A field visit's trees can sit unsynced for WEEKS (validated case: 30
    trees captured in the field on 2026-05-07 didn't sync to the DB until
    2026-06-16). `mobile_created_at` is written on-device at capture time
    and is reliable regardless of sync lag.

    RULE 2 -- desk-correction heuristic:
    A single tree added to a project where MULTIPLE trees were already
    added the day before is very likely a desk-entered correction, not a
    field visit. (Validated case: a lone tree added the day after a
    23-tree field session at the same site.) Use a minimum count threshold
    (we used >=3) before treating a day's tree records as field signal.

    RULE 3 -- "field day" needs a window-activity cross-check, not just
    presence/absence of machine activity:
    Naive "zero machine activity that day = field day" is WRONG on two
    counts: (a) it doesn't distinguish business hours from late-night/
    early-morning machine use that happens on what is otherwise a field
    day, and (b) tiny activity blips (e.g. 0.4h = 24 minutes) aren't a
    real desk day, they're a blip. Filter machine activity to BUSINESS
    HOURS (8am-6pm) before treating "zero" as meaningful, and treat field
    presence (tree records, even a short span) as the stronger signal
    when both exist on the same day -- many real field days also show
    *some* business-hours desk activity (split days), which is normal and
    doesn't disqualify the field-day finding.
    """
    clean = clean.copy()
    clean["hour"] = clean["dt"].dt.hour
    biz_hours = clean[(clean["hour"] >= 8) & (clean["hour"] < 18)]

    biz_by_day = biz_hours.groupby(biz_hours["dt"].dt.date)["DurationSeconds"].sum()

    tree_df = tree_df.copy()
    tree_df["field_day"] = tree_df["mobile_created_at"].dt.date
    tree_counts = tree_df.groupby("field_day").size()

    all_days = pd.date_range(
        clean["dt"].dt.date.min(), clean["dt"].dt.date.max(), freq="D"
    ).date

    rows = []
    for day in all_days:
        biz_sec = biz_by_day.get(day, 0)
        n_trees = tree_counts.get(day, 0)
        # desk-correction guard: treat <3 trees as inconclusive field signal
        # if it's a lone addition (caller should also check vs. prior day's
        # count when doing the full desk-correction check -- simplified here)
        field_signal = n_trees >= 3
        desk_signal = biz_sec >= 7200  # >= 2 hours of real business-hours use
        if field_signal and desk_signal:
            label = "split (field + desk)"
        elif field_signal:
            label = "field day"
        elif desk_signal:
            label = "desk day"
        elif biz_sec == 0 and n_trees == 0:
            label = "day off / unlogged"
        else:
            label = "fragment / low signal"
        rows.append({"day": day, "biz_hours": biz_sec / 3600, "trees": n_trees, "label": label})

    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# STEP 3: Activity categorization
# ---------------------------------------------------------------------------

def categorize_activity(row, proj_resolved) -> str:
    """
    Priority order matters: check activity-TYPE signals (email, AI
    assistant, systems-build process names, etc.) BEFORE falling through to
    project-directory attribution. An earlier version checked project
    attribution first and silently swallowed email/Claude/systems-build rows
    into "Deliverable" just because they happened to occur near a resolved
    project session -- e.g. Email duration dropped from a real ~6h/month to
    an obviously-wrong 22min/month when this was inverted by mistake.

    Project-directory attribution should ONLY be the fallback for rows from
    processes that have NO inherent activity-type signal of their own:
    pcad, explorer, EXCEL, WINWORD. Everything else keeps its own category
    even if it happens to be temporally adjacent to project work.

    CHATGPT BLIND SPOT: unlike Claude, which appends "- Claude - Brave" to
    every tab title, ChatGPT shows only the bare conversation title (e.g.
    "Construction Project Summary - Brave" with no model name at all).
    This function does NOT catch ChatGPT usage by title. Detecting it
    requires checking for a nearby literal "ChatGPT - Brave" tab or a
    "chatgpt.com wants to open" permission-prompt row in the same session --
    not yet automated here, only validated by spot-check.
    """
    proc = row["ProcessName"]
    tl = str(row["WindowTitle"]).lower()

    if any(k in tl for k in ["bluehost", "webmail", "appsuite"]) or proc == "thunderbird":
        return "Email"
    if "whatsapp" in proc.lower():
        return "WhatsApp (peer/team comms)"
    if proc in ("Zoom", "ZoomHybridConf"):
        return "Zoom calls"
    if (
        any(k in tl for k in ["discord", "antisyphon", "loom"])
        or re.search(r"lab 0\d", tl)
        or "session: build your own" in tl
    ):
        return "Security training"
    if "claude" in tl:
        # NOTE: this bucket is internally heterogeneous. See
        # check_alternation() below before trusting a sub-classification
        # of *what kind* of Claude use this is.
        return "AI assistant (Claude)"
    if proc in ("Windsurf", "Devin", "python3.11"):
        return "Systems build (personal automation OR product dev -- "\
               "disambiguate by checking for 'arborist-software' in title)"
    if proc in ("powershell", "WindowsTerminal", "Docker Desktop"):
        return "Systems build / terminal"
    if any(k in tl for k in ["icp_research", "oakville_da"]):
        return "Business dev"
    if any(
        k in tl
        for k in ["dashboard - arborist", "arbapp", "quickbooks", "estimate -",
                   "invoice -", "projects - brave", "login - arborist software"]
    ):
        return "GMFC webapp/admin"
    if proc in ("Spotify", "Photos") or "youtube" in tl:
        return "Personal/break"
    if proc in (
        "Idle", "LockApp", "SearchApp", "ShellExperienceHost", "Taskmgr",
        "StartMenuExperienceHost", "ApplicationFrameHost", "ScreenClippingHost",
        "SearchHost", "msrdc", "Cap", "chrome", "notepad", "Notepad",
        "GoogleDriveFS", "PhoneExperienceHost", "okular",
    ):
        return "OS/low-signal"
    if proc in ("pcad", "explorer", "EXCEL", "WINWORD") and pd.notna(proj_resolved):
        return "Deliverable (project-mapped)"
    return "Other (needs manual review)"


# ---------------------------------------------------------------------------
# STEP 4: Claude-conversation correlation (alternation, not proximity)
# ---------------------------------------------------------------------------

def check_alternation(clean: pd.DataFrame, title_substr: str, window_minutes: int = 15):
    """
    Determine whether a Claude conversation is genuinely related to nearby
    activity, by checking for ALTERNATION rather than mere proximity.

    THE MISTAKE THIS FIXES: an earlier pass aggregated everything within a
    +/-20min window of a Claude conversation and treated co-occurrence as
    correlation. This produced false positives -- e.g. "Regulatory audit
    pipeline review" looked tied to Sandover Park CAD work just because CAD
    activity happened to be running in parallel nearby. It wasn't related;
    the two were independent simultaneous threads.

    THE FIX: read the literal chronological sequence and check whether it
    alternates (Claude -> X -> Claude -> X -> Claude -> X...) versus holding
    one continuous block while something else happens once, separately.
    Repeated alternation = active cross-referencing (debugging, copying
    output back and forth). A single transition or parallel-but-independent
    blocks = NOT correlated, even if temporally close.

    ALSO IMPORTANT: only look within ONE CONTIGUOUS occurrence-cluster of
    the conversation title, not every reopening of that title across the
    whole day. A recurring tab title can be reopened hours apart for
    genuinely separate purposes; pooling all of them together produces
    false links (validated case: pooling all "Run Architect" occurrences
    wrongly pulled in unrelated CAD work from a much later, separate
    reopening of the same tab title that day).

    Returns the literal sequence (process, title, timestamp) for manual
    read -- this is intentionally NOT auto-classified. Per Clayton: this
    category of work is expected to need ongoing manual calibration, and
    the suggested next step (not yet built) is a Claude API call per
    conversation that takes the conversation context + this sequence and
    answers a simple yes/no "is this related" question, rather than fully
    automating the judgment here.
    """
    rows = clean[clean["WindowTitle"].str.contains(title_substr, case=False, na=False)]
    if len(rows) == 0:
        return None

    first_ts = rows.iloc[0]["dt"]
    window = clean[
        (clean["dt"] >= first_ts - pd.Timedelta(minutes=window_minutes))
        & (clean["dt"] <= first_ts + pd.Timedelta(minutes=window_minutes))
    ].sort_values("dt")

    return window[["dt", "ProcessName", "WindowTitle"]]


if __name__ == "__main__":
    # Example usage -- adjust paths as needed.
    june = load_activity_log("activity_2026-06.csv")
    june["proj_resolved"] = resolve_project_directory(june)
    june["category"] = june.apply(
        lambda r: categorize_activity(r, r["proj_resolved"]), axis=1
    )
    print(june.groupby("category")["DurationSeconds"].sum().sort_values(ascending=False) / 60)
