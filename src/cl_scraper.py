#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════╗
║       UEFA Champions League Results Scraper              ║
║       Source: FBref.com  |  Export: Excel (.xlsx)        ║
╚══════════════════════════════════════════════════════════╝
"""

import sys
import time
import re
import csv
import io
from datetime import datetime
from pathlib import Path

try:
    import requests
    from bs4 import BeautifulSoup
    import openpyxl
    from openpyxl.styles import (
        Font, PatternFill, Alignment, Border, Side, GradientFill
    )
    from openpyxl.utils import get_column_letter
    from rich.console import Console
    from rich.table import Table
    from rich.panel import Panel
    from rich.progress import Progress, SpinnerColumn, TextColumn, BarColumn, TaskProgressColumn
    from rich.prompt import Prompt, IntPrompt
    from rich.text import Text
    from rich.columns import Columns
    from rich import box
    from rich.live import Live
    from rich.layout import Layout
    from rich.rule import Rule
    try:
        import cloudscraper
    except ImportError:
        cloudscraper = None
except ImportError as e:
    print(f"[ERROR] Missing library: {e}")
    print("Run: pip install requests beautifulsoup4 openpyxl rich lxml cloudscraper")
    sys.exit(1)

console = Console()

# ─────────────────────────────────────────────
#  CONSTANTS
# ─────────────────────────────────────────────

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xhtml+xml;q=0.9,*/*;q=0.8",
    "Referer": "https://www.google.com/",
}

FBREF_BASE = "https://fbref.com"
OPEN_UCL_DATASET_API = "https://api.github.com/repos/Abbasmo72/UEFA-Champions-League/contents/UEFA%20Champions%20League"

# Season label → FBref URL path
SEASON_URLS = {
    2024: "/en/comps/8/2023-2024/schedule/2023-2024-Champions-League-Scores-and-Fixtures",
    2023: "/en/comps/8/2022-2023/schedule/2022-2023-Champions-League-Scores-and-Fixtures",
    2022: "/en/comps/8/2021-2022/schedule/2021-2022-Champions-League-Scores-and-Fixtures",
    2021: "/en/comps/8/2020-2021/schedule/2020-2021-Champions-League-Scores-and-Fixtures",
    2020: "/en/comps/8/2019-2020/schedule/2019-2020-Champions-League-Scores-and-Fixtures",
    2019: "/en/comps/8/2018-2019/schedule/2018-2019-Champions-League-Scores-and-Fixtures",
    2018: "/en/comps/8/2017-2018/schedule/2017-2018-Champions-League-Scores-and-Fixtures",
    2017: "/en/comps/8/2016-2017/schedule/2016-2017-Champions-League-Scores-and-Fixtures",
    2016: "/en/comps/8/2015-2016/schedule/2015-2016-Champions-League-Scores-and-Fixtures",
    2015: "/en/comps/8/2014-2015/schedule/2014-2015-Champions-League-Scores-and-Fixtures",
}

# Excel theme colors
COLOR_UCL_DARK   = "001E62"   # deep UCL navy
COLOR_UCL_MID    = "0B3D91"   # UCL blue
COLOR_UCL_ACCENT = "C0A040"   # UCL gold/star
COLOR_HEADER_BG  = "0B3D91"
COLOR_HEADER_FG  = "FFFFFF"
COLOR_ALT_ROW    = "EEF3FF"
COLOR_WHITE      = "FFFFFF"
COLOR_WIN_BG     = "D6F0D6"
COLOR_DRAW_BG    = "FFF9CC"
COLOR_LOSS_BG    = "FFE0E0"
COLOR_STAGE_BG   = "001E62"
COLOR_STAGE_FG   = "FFD700"

# ─────────────────────────────────────────────
#  BANNER
# ─────────────────────────────────────────────

def print_banner():
    console.print()
    banner = Text()
    banner.append("  ⚽  ", style="bold yellow")
    banner.append("UEFA CHAMPIONS LEAGUE", style="bold white on blue")
    banner.append("  ⚽  ", style="bold yellow")
    console.print(Panel(
        banner,
        subtitle="[dim]Results Scraper  •  FBref.com  •  Excel Export[/dim]",
        border_style="blue",
        padding=(1, 4),
    ))
    console.print()

# ─────────────────────────────────────────────
#  YEAR SELECTION
# ─────────────────────────────────────────────

def select_year() -> int:
    avail = sorted(SEASON_URLS.keys(), reverse=True)

    table = Table(
        title="[bold blue]Available Seasons[/bold blue]",
        box=box.ROUNDED,
        border_style="blue",
        show_header=True,
        header_style="bold white on dark_blue",
        title_style="bold",
    )
    table.add_column("#", style="dim", width=4)
    table.add_column("Season", style="bold yellow", width=12)
    table.add_column("Competition Label", style="cyan")

    for i, y in enumerate(avail, 1):
        table.add_row(str(i), str(y), f"UCL {y-1}–{str(y)[2:]}")

    console.print(table)
    console.print()

    while True:
        raw = Prompt.ask(
            "[bold yellow]Enter year[/bold yellow] (e.g. [cyan]2024[/cyan])",
            default="2024"
        )
        try:
            year = int(raw.strip())
            if year in SEASON_URLS:
                return year
            else:
                console.print(f"[red]✗  Year {year} not supported. Choose from: {avail}[/red]")
        except ValueError:
            console.print("[red]✗  Please enter a valid 4-digit year.[/red]")

# ─────────────────────────────────────────────
#  SCRAPING
# ─────────────────────────────────────────────

def fetch_page(url: str, progress, task) -> BeautifulSoup | None:
    progress.update(task, description=f"[cyan]Connecting to FBref…")
    blockers = []

    # First attempt: regular requests session
    try:
        time.sleep(1.5)   # polite delay
        resp = requests.get(url, headers=HEADERS, timeout=20)
        if resp.status_code == 403 or resp.headers.get("Cf-Mitigated"):
            blockers.append("requests: 403/Cloudflare challenge")
            raise requests.exceptions.HTTPError(f"403 challenge for url: {url}")
        resp.raise_for_status()
        progress.update(task, description="[green]Page fetched ✓")
        return BeautifulSoup(resp.text, "lxml")
    except requests.exceptions.HTTPError as e:
        console.print(f"\n[yellow]Primary fetch blocked: {e}[/yellow]")
    except requests.exceptions.ConnectionError:
        console.print("\n[red]Connection error. Check your internet.[/red]")
        return None
    except requests.exceptions.Timeout:
        console.print("\n[red]Request timed out.[/red]")
        return None

    # Fallback: cloudscraper can pass some Cloudflare anti-bot checks.
    if cloudscraper is not None:
        progress.update(task, description="[cyan]Retrying with Cloudflare fallback…")
        try:
            time.sleep(1.0)
            scraper = cloudscraper.create_scraper(browser={
                "browser": "chrome",
                "platform": "windows",
                "desktop": True,
            })
            resp = scraper.get(url, headers=HEADERS, timeout=30)
            if resp.status_code == 403 or resp.headers.get("Cf-Mitigated"):
                blockers.append("cloudscraper: 403/Cloudflare challenge")
                raise requests.exceptions.HTTPError(f"403 challenge for url: {url}")
            resp.raise_for_status()
            progress.update(task, description="[green]Page fetched via fallback ✓")
            return BeautifulSoup(resp.text, "lxml")
        except requests.exceptions.HTTPError as e:
            console.print(f"\n[red]HTTP Error: {e}[/red]")
        except requests.exceptions.ConnectionError:
            console.print("\n[red]Connection error. Check your internet.[/red]")
        except requests.exceptions.Timeout:
            console.print("\n[red]Request timed out.[/red]")
    else:
        console.print("\n[yellow]Tip: install cloudscraper for a stronger fallback: pip install cloudscraper[/yellow]")

    if blockers:
        console.print("[yellow]Blocked attempts:[/yellow] " + " | ".join(blockers))

    return None


def parse_matches(soup: BeautifulSoup, progress=None, task=None) -> list[dict]:
    if progress is not None and task is not None:
        progress.update(task, description="[cyan]Parsing match table…")

    table = soup.find("table", id="sched_all")
    if not table:
        # fallback: any schedule table
        table = soup.find("table", class_=re.compile("stats_table"))

    if not table:
        console.print("[red]Could not find match table on the page.[/red]")
        return []

    rows = table.find("tbody").find_all("tr")
    matches = []
    current_stage = "Group Stage"
    stage_keywords = {
        "Group Stage": ["group stage", "matchday", "group"],
        "Round of 16": ["round of 16", "last 16"],
        "Quarter-finals": ["quarter-final"],
        "Semi-finals": ["semi-final"],
        "Final": ["final"],
        "Play-off": ["play-off", "playoff"],
        "League Phase": ["league phase"],
    }

    for row in rows:
        # Detect stage separator rows
        if "thead" in row.get("class", []) or row.find("th", class_="thead"):
            txt = row.get_text(strip=True).lower()
            for stage, keywords in stage_keywords.items():
                if any(k in txt for k in keywords):
                    current_stage = stage
                    break
            continue

        # Skip divider rows
        if row.find("td") is None:
            continue

        cells = row.find_all(["td", "th"])
        if len(cells) < 5:
            continue

        def cell(i):
            return cells[i].get_text(strip=True) if i < len(cells) else ""

        # FBref schedule columns (typical order):
        # 0:Wk/Round 1:Day 2:Date 3:Time 4:Home 5:xG 6:Score 7:xG 8:Away 9:Attendance 10:Venue 11:Referee 12:Match Report 13:Notes
        score_raw = cell(6)
        home_team = cell(4)
        away_team = cell(8)

        if not home_team or not away_team:
            continue

        # Skip future matches (no score yet)
        if not score_raw or score_raw in ("", "–", "-", "vs"):
            continue

        # Parse score
        home_goals = away_goals = None
        score_match = re.match(r"(\d+)\s*[–\-]\s*(\d+)", score_raw)
        if score_match:
            home_goals = int(score_match.group(1))
            away_goals = int(score_match.group(2))

        # Determine result from home perspective
        result = ""
        if home_goals is not None and away_goals is not None:
            if home_goals > away_goals:
                result = "Home Win"
            elif home_goals < away_goals:
                result = "Away Win"
            else:
                result = "Draw"

        match_date = cell(2)
        match_time = cell(3)
        venue      = cell(10) if len(cells) > 10 else ""
        referee    = cell(11) if len(cells) > 11 else ""
        attendance = cell(9)  if len(cells) > 9  else ""

        # Infer stage from round column
        round_col = cell(0).strip()
        for stage, keywords in stage_keywords.items():
            if any(k in round_col.lower() for k in keywords):
                current_stage = stage
                break

        matches.append({
            "Stage":       current_stage,
            "Round":       round_col,
            "Date":        match_date,
            "Time":        match_time,
            "Home Team":   home_team,
            "Score":       score_raw,
            "Home Goals":  home_goals,
            "Away Goals":  away_goals,
            "Away Team":   away_team,
            "Result":      result,
            "Attendance":  attendance,
            "Venue":       venue,
            "Referee":     referee,
        })

    if progress is not None and task is not None:
        progress.update(task, description=f"[green]Parsed {len(matches)} matches ✓")
    return matches


def load_local_html(filepath: Path) -> BeautifulSoup | None:
    try:
        html = filepath.read_text(encoding="utf-8", errors="ignore")
    except OSError as e:
        console.print(f"[red]Could not read local file: {e}[/red]")
        return None

    return BeautifulSoup(html, "lxml")


def _clean_text(value: str) -> str:
    return re.sub(r"\[\d+\]", "", (value or "")).strip()


def _parse_score(score_raw: str) -> tuple[int | None, int | None]:
    txt = (score_raw or "").replace("−", "-").replace("–", "-")
    m = re.search(r"(\d+)\s*-\s*(\d+)", txt)
    if not m:
        return None, None
    return int(m.group(1)), int(m.group(2))


def _build_match(stage: str, round_name: str, home: str, away: str, score: str, date: str = "") -> dict | None:
    home_goals, away_goals = _parse_score(score)
    if home_goals is None or away_goals is None:
        return None

    if home_goals > away_goals:
        result = "Home Win"
    elif home_goals < away_goals:
        result = "Away Win"
    else:
        result = "Draw"

    return {
        "Stage": stage,
        "Round": round_name,
        "Date": date,
        "Time": "",
        "Home Team": _clean_text(home),
        "Score": score,
        "Home Goals": home_goals,
        "Away Goals": away_goals,
        "Away Team": _clean_text(away),
        "Result": result,
        "Attendance": "",
        "Venue": "",
        "Referee": "",
    }


def _download_text(url: str) -> str | None:
    try:
        resp = requests.get(url, headers={"User-Agent": HEADERS["User-Agent"]}, timeout=30)
        resp.raise_for_status()
        return resp.text
    except requests.RequestException:
        return None


def _parse_group_matrix_csv(text: str, group_name: str) -> list[dict]:
    reader = csv.DictReader(io.StringIO(text))
    rows = list(reader)
    if not rows or not reader.fieldnames:
        return []

    fieldnames = reader.fieldnames
    team_col = next((c for c in fieldnames if "team" in c.lower()), None)
    if not team_col:
        return []

    if "Unnamed: 11" in fieldnames:
        idx = fieldnames.index("Unnamed: 11")
        result_cols = fieldnames[idx + 1:]
    else:
        result_cols = []

    if not result_cols:
        return []

    code_to_team = {}
    for i, code in enumerate(result_cols):
        if i < len(rows):
            code_to_team[code] = _clean_text(rows[i].get(team_col, ""))

    stage_label = f"Group Stage ({group_name})"
    parsed = []

    for row in rows:
        home_team = _clean_text(row.get(team_col, ""))
        if not home_team:
            continue

        for code in result_cols:
            score = (row.get(code) or "").strip()
            if not score or score in ("—", "-"):
                continue

            away_team = code_to_team.get(code, code)
            m = _build_match(stage_label, group_name, home_team, away_team, score)
            if m:
                parsed.append(m)

    return parsed


def _parse_knockout_ties_csv(text: str, stage_name: str) -> list[dict]:
    reader = csv.DictReader(io.StringIO(text))
    rows = list(reader)
    if not rows or not reader.fieldnames:
        return []

    fns = {
        f.replace("\ufeff", "").strip().lower(): f
        for f in reader.fieldnames
        if f
    }
    team1_col = fns.get("team 1") or fns.get("home team")
    team2_col = fns.get("team 2") or fns.get("away team")
    first_leg_col = fns.get("1st leg")
    second_leg_col = fns.get("2nd leg")
    score_col = fns.get("score")

    parsed = []
    for row in rows:
        team1 = _clean_text(row.get(team1_col, "")) if team1_col else ""
        team2 = _clean_text(row.get(team2_col, "")) if team2_col else ""
        if not team1 or not team2:
            continue

        if first_leg_col and second_leg_col:
            first_score = (row.get(first_leg_col) or "").strip()
            second_score = (row.get(second_leg_col) or "").strip()

            m1 = _build_match(stage_name, "1st Leg", team1, team2, first_score)
            if m1:
                parsed.append(m1)

            m2 = _build_match(stage_name, "2nd Leg", team2, team1, second_score)
            if m2:
                parsed.append(m2)
        elif score_col:
            score = (row.get(score_col) or "").strip()
            m = _build_match(stage_name, stage_name, team1, team2, score)
            if m:
                parsed.append(m)

    return parsed


def _parse_results_matchday_csv(text: str, stage_name: str, round_name: str) -> list[dict]:
    reader = csv.DictReader(io.StringIO(text))
    rows = list(reader)
    if not rows or not reader.fieldnames:
        return []

    fns = {
        f.replace("\ufeff", "").strip().lower(): f
        for f in reader.fieldnames
        if f
    }
    home_col = fns.get("home team") or fns.get("team 1")
    away_col = fns.get("away team") or fns.get("team 2")
    score_col = fns.get("score")

    if not home_col or not away_col or not score_col:
        return []

    parsed = []
    for row in rows:
        m = _build_match(
            stage_name,
            round_name,
            row.get(home_col, ""),
            row.get(away_col, ""),
            row.get(score_col, ""),
        )
        if m:
            parsed.append(m)

    return parsed


def _fetch_wikipedia_final(year: int) -> dict | None:
    url = f"https://en.wikipedia.org/wiki/{year}_UEFA_Champions_League_final"
    html = _download_text(url)
    if not html:
        return None

    soup = BeautifulSoup(html, "lxml")
    box = soup.find("table", class_=lambda c: c and "vevent" in c)
    if not box:
        return None

    home = away = score = ""
    date = ""

    for tr in box.find_all("tr"):
        cells = tr.find_all("td")
        if len(cells) == 3 and not score:
            mid = _clean_text(cells[1].get_text(" ", strip=True))
            if _parse_score(mid)[0] is not None:
                home = _clean_text(cells[0].get_text(" ", strip=True))
                score = mid
                away = _clean_text(cells[2].get_text(" ", strip=True))

        # Common final-page format with packed score row in th cells.
        ths = tr.find_all("th")
        if not score and len(ths) >= 6:
            maybe_home = _clean_text(ths[0].get_text(" ", strip=True))
            maybe_away = _clean_text(ths[1].get_text(" ", strip=True))
            g1 = _clean_text(ths[-2].get_text(" ", strip=True))
            g2 = _clean_text(ths[-1].get_text(" ", strip=True))
            if maybe_home and maybe_away and g1.isdigit() and g2.isdigit():
                home = maybe_home
                away = maybe_away
                score = f"{g1}–{g2}"

        th = tr.find("th")
        td = tr.find("td")
        if th and td and _clean_text(th.get_text(" ", strip=True)).lower() == "date":
            date = _clean_text(td.get_text(" ", strip=True))

    if not home or not away or not score:
        return None

    return _build_match("Final", "Final", home, away, score, date=date)


def fetch_matches_from_open_dataset(year: int, progress=None, task=None) -> list[dict]:
    if progress is not None and task is not None:
        progress.update(task, description="[cyan]Trying automatic dataset fallback…")

    folder = f"{year - 1955}-{year - 1}-{year}"
    folder_api = f"{OPEN_UCL_DATASET_API}/{folder}?ref=main"
    try:
        resp = requests.get(
            folder_api,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": HEADERS["User-Agent"],
            },
            timeout=30,
        )
        resp.raise_for_status()
        files = resp.json()
    except requests.RequestException:
        return []

    matches = []
    stage_file_order = [
        "Group ",
        "Results Matchday ",
        "Knockout phase play-offs.csv",
        "Round of 16.csv",
        "Quarter-finals.csv",
        "Semi-finals.csv",
        "Final.csv",
    ]

    def _sort_key(item):
        name = item.get("name", "")
        for i, prefix in enumerate(stage_file_order):
            if name.startswith(prefix):
                return i, name
        return 99, name

    for item in sorted(files, key=_sort_key):
        if item.get("type") != "file":
            continue
        name = item.get("name", "")
        lower_name = name.lower()
        if not lower_name.endswith(".csv"):
            continue

        download_url = item.get("download_url")
        if not download_url:
            continue

        text = _download_text(download_url)
        if not text:
            continue

        if name.startswith("Group "):
            group_name = name.replace(".csv", "")
            matches.extend(_parse_group_matrix_csv(text, group_name))
        elif name.startswith("Results Matchday "):
            round_name = name.replace(".csv", "")
            matches.extend(_parse_results_matchday_csv(text, "League Phase", round_name))
        elif name == "Knockout phase play-offs.csv":
            matches.extend(_parse_knockout_ties_csv(text, "Knockout Phase Play-offs"))
        elif name == "Round of 16.csv":
            matches.extend(_parse_knockout_ties_csv(text, "Round of 16"))
        elif name == "Quarter-finals.csv":
            matches.extend(_parse_knockout_ties_csv(text, "Quarter-finals"))
        elif name == "Semi-finals.csv":
            matches.extend(_parse_knockout_ties_csv(text, "Semi-finals"))
        elif name == "Final.csv":
            matches.extend(_parse_knockout_ties_csv(text, "Final"))

    # Some seasons in this dataset do not include a Final.csv file.
    if not any(m["Stage"] == "Final" for m in matches):
        final_match = _fetch_wikipedia_final(year)
        if final_match:
            matches.append(final_match)

    if progress is not None and task is not None and matches:
        progress.update(task, description=f"[green]Dataset fallback parsed {len(matches)} matches ✓")

    return matches

# ─────────────────────────────────────────────
#  PREVIEW TABLE
# ─────────────────────────────────────────────

def preview_matches(matches: list[dict], year: int):
    console.print()
    console.print(Rule(f"[bold yellow]⚽  UCL {year-1}–{str(year)[2:]} — Preview (first 15 results)[/bold yellow]"))

    t = Table(
        box=box.SIMPLE_HEAVY,
        show_header=True,
        header_style="bold white on dark_blue",
        border_style="blue",
        show_lines=False,
        expand=True,
    )
    t.add_column("Stage",     style="bold cyan",   width=14, no_wrap=True)
    t.add_column("Date",      style="dim white",   width=12)
    t.add_column("Home",      style="white",       width=22, no_wrap=True)
    t.add_column("Score",     style="bold yellow", width=8,  justify="center")
    t.add_column("Away",      style="white",       width=22, no_wrap=True)
    t.add_column("Result",    width=12,            justify="center")

    result_styles = {
        "Home Win":  "[bold green]Home Win[/bold green]",
        "Away Win":  "[bold red]Away Win[/bold red]",
        "Draw":      "[bold yellow]  Draw  [/bold yellow]",
    }

    for m in matches[:15]:
        t.add_row(
            m["Stage"],
            m["Date"],
            m["Home Team"],
            m["Score"],
            m["Away Team"],
            result_styles.get(m["Result"], m["Result"]),
        )

    console.print(t)
    console.print(f"  [dim]… and {max(0, len(matches)-15)} more matches in the Excel file.[/dim]")
    console.print()

# ─────────────────────────────────────────────
#  STATS SUMMARY
# ─────────────────────────────────────────────

def compute_stats(matches: list[dict]) -> dict:
    total   = len(matches)
    home_w  = sum(1 for m in matches if m["Result"] == "Home Win")
    away_w  = sum(1 for m in matches if m["Result"] == "Away Win")
    draws   = sum(1 for m in matches if m["Result"] == "Draw")
    goals   = sum((m["Home Goals"] or 0) + (m["Away Goals"] or 0) for m in matches)

    stages  = {}
    for m in matches:
        stages[m["Stage"]] = stages.get(m["Stage"], 0) + 1

    # Biggest win
    biggest = None
    for m in matches:
        if m["Home Goals"] is not None and m["Away Goals"] is not None:
            diff = abs(m["Home Goals"] - m["Away Goals"])
            if biggest is None or diff > biggest[0]:
                biggest = (diff, m)

    # Highest scoring
    highest = None
    for m in matches:
        if m["Home Goals"] is not None:
            total_g = m["Home Goals"] + m["Away Goals"]
            if highest is None or total_g > highest[0]:
                highest = (total_g, m)

    return {
        "total": total, "home_wins": home_w, "away_wins": away_w,
        "draws": draws, "goals": goals,
        "avg_goals": round(goals / total, 2) if total else 0,
        "stages": stages, "biggest": biggest, "highest": highest,
    }


def print_stats(stats: dict, year: int):
    console.print(Rule(f"[bold yellow]📊  Season Statistics — UCL {year-1}–{str(year)[2:]}[/bold yellow]"))
    console.print()

    panels = [
        Panel(f"[bold yellow]{stats['total']}[/bold yellow]\n[dim]Total Matches[/dim]",     border_style="blue", width=20),
        Panel(f"[bold green]{stats['home_wins']}[/bold green]\n[dim]Home Wins[/dim]",        border_style="green", width=20),
        Panel(f"[bold red]{stats['away_wins']}[/bold red]\n[dim]Away Wins[/dim]",            border_style="red", width=20),
        Panel(f"[bold yellow]{stats['draws']}[/bold yellow]\n[dim]Draws[/dim]",              border_style="yellow", width=20),
        Panel(f"[bold cyan]{stats['goals']}[/bold cyan]\n[dim]Total Goals[/dim]",            border_style="cyan", width=20),
        Panel(f"[bold magenta]{stats['avg_goals']}[/bold magenta]\n[dim]Avg Goals/Match[/dim]", border_style="magenta", width=20),
    ]
    console.print(Columns(panels, equal=True))
    console.print()

    # Stage breakdown
    stage_table = Table(box=box.ROUNDED, border_style="blue", show_header=True,
                        header_style="bold white on dark_blue", title="[bold]Matches by Stage[/bold]")
    stage_table.add_column("Stage", style="bold cyan")
    stage_table.add_column("Matches", justify="center", style="yellow")
    for stage, cnt in sorted(stats["stages"].items(), key=lambda x: -x[1]):
        stage_table.add_row(stage, str(cnt))
    console.print(stage_table)
    console.print()

    if stats["biggest"] and stats["biggest"][1]:
        m = stats["biggest"][1]
        console.print(f"  [bold]🏆 Biggest Win:[/bold]  "
                      f"[cyan]{m['Home Team']}[/cyan] [yellow]{m['Score']}[/yellow] "
                      f"[cyan]{m['Away Team']}[/cyan]  [dim]({m['Date']})[/dim]")

    if stats["highest"] and stats["highest"][1]:
        m = stats["highest"][1]
        console.print(f"  [bold]🎯 Most Goals:[/bold]   "
                      f"[cyan]{m['Home Team']}[/cyan] [yellow]{m['Score']}[/yellow] "
                      f"[cyan]{m['Away Team']}[/cyan]  [dim]({stats['highest'][0]} goals, {m['Date']})[/dim]")
    console.print()

# ─────────────────────────────────────────────
#  EXCEL EXPORT
# ─────────────────────────────────────────────

def hex_fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def thin_border() -> Border:
    thin = Side(style="thin", color="BBCCEE")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def bold_border() -> Border:
    med = Side(style="medium", color=COLOR_UCL_DARK)
    return Border(left=med, right=med, top=med, bottom=med)


def export_excel(matches: list[dict], stats: dict, year: int, filepath: Path, progress, task):
    progress.update(task, description="[cyan]Creating workbook…")
    wb = openpyxl.Workbook()

    # ── Sheet 1: All Matches ──────────────────────────────────────────
    ws = wb.active
    ws.title = "All Matches"
    _write_matches_sheet(ws, matches, year, stats)
    progress.update(task, advance=30, description="[cyan]Writing matches sheet…")

    # ── Sheet 2: By Stage ────────────────────────────────────────────
    ws2 = wb.create_sheet("By Stage")
    _write_by_stage_sheet(ws2, matches, year)
    progress.update(task, advance=30, description="[cyan]Writing stage sheets…")

    # ── Sheet 3: Summary ────────────────────────────────────────────
    ws3 = wb.create_sheet("Summary")
    _write_summary_sheet(ws3, stats, year)
    progress.update(task, advance=20, description="[cyan]Writing summary sheet…")

    wb.save(str(filepath))
    progress.update(task, advance=20, description="[green]Excel saved ✓")


def _write_matches_sheet(ws, matches, year, stats):
    # Title row
    ws.merge_cells("A1:M1")
    title_cell = ws["A1"]
    title_cell.value = f"⚽  UEFA Champions League {year-1}–{str(year)[2:]}  —  All Match Results"
    title_cell.font      = Font(name="Arial", bold=True, size=16, color=COLOR_UCL_ACCENT)
    title_cell.fill      = hex_fill(COLOR_UCL_DARK)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 38

    # Sub-header row
    ws.merge_cells("A2:M2")
    sub = ws["A2"]
    sub.value     = f"Source: FBref.com  |  Scraped: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  Total: {stats['total']} matches  |  Goals: {stats['goals']}"
    sub.font      = Font(name="Arial", size=10, color="AABBDD")
    sub.fill      = hex_fill(COLOR_UCL_DARK)
    sub.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    # Column headers
    headers = ["Stage", "Round", "Date", "Time", "Home Team", "Score",
               "Home Goals", "Away Goals", "Away Team", "Result", "Attendance", "Venue", "Referee"]
    col_widths = [15, 12, 12, 8, 24, 10, 12, 12, 24, 12, 13, 28, 22]

    for col_idx, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        cell.font      = Font(name="Arial", bold=True, size=11, color=COLOR_HEADER_FG)
        cell.fill      = hex_fill(COLOR_HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = thin_border()
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[3].height = 22

    # Data rows
    result_fills = {
        "Home Win": COLOR_WIN_BG,
        "Away Win": COLOR_LOSS_BG,
        "Draw":     COLOR_DRAW_BG,
    }

    for row_idx, m in enumerate(matches, 4):
        alt = (row_idx % 2 == 0)
        row_fill = hex_fill(COLOR_ALT_ROW if alt else COLOR_WHITE)

        values = [
            m["Stage"], m["Round"], m["Date"], m["Time"],
            m["Home Team"], m["Score"], m["Home Goals"], m["Away Goals"],
            m["Away Team"], m["Result"], m["Attendance"], m["Venue"], m["Referee"]
        ]

        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font      = Font(name="Arial", size=10)
            cell.alignment = Alignment(horizontal="center" if col_idx not in (5, 9, 12, 13) else "left",
                                       vertical="center")
            cell.border    = thin_border()

            # Result column coloring
            if col_idx == 10 and m["Result"] in result_fills:
                cell.fill = hex_fill(result_fills[m["Result"]])
                cell.font = Font(name="Arial", size=10, bold=True)
            else:
                cell.fill = row_fill

        ws.row_dimensions[row_idx].height = 17

    # Freeze panes
    ws.freeze_panes = "A4"

    # Auto-filter
    ws.auto_filter.ref = f"A3:M{3 + len(matches)}"


def _write_by_stage_sheet(ws2, matches, year):
    ws2.merge_cells("A1:M1")
    t = ws2["A1"]
    t.value     = f"UCL {year-1}–{str(year)[2:]}  —  Results by Stage"
    t.font      = Font(name="Arial", bold=True, size=15, color=COLOR_UCL_ACCENT)
    t.fill      = hex_fill(COLOR_UCL_DARK)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 35

    headers = ["Stage", "Round", "Date", "Home Team", "Score", "Away Team", "Result", "Venue"]
    col_widths = [15, 12, 12, 24, 10, 24, 12, 28]

    from itertools import groupby
    from operator import itemgetter

    sorted_matches = sorted(matches, key=itemgetter("Stage"))
    current_row = 2
    result_fills = {"Home Win": COLOR_WIN_BG, "Away Win": COLOR_LOSS_BG, "Draw": COLOR_DRAW_BG}

    for stage, group in groupby(sorted_matches, key=itemgetter("Stage")):
        group_list = list(group)

        # Stage header
        ws2.merge_cells(f"A{current_row}:H{current_row}")
        sc = ws2[f"A{current_row}"]
        sc.value     = f"  🏆  {stage.upper()}  ({len(group_list)} matches)"
        sc.font      = Font(name="Arial", bold=True, size=12, color=COLOR_STAGE_FG)
        sc.fill      = hex_fill(COLOR_STAGE_BG)
        sc.alignment = Alignment(horizontal="left", vertical="center")
        ws2.row_dimensions[current_row].height = 24
        current_row += 1

        # Column headers
        for col_idx, (h, w) in enumerate(zip(headers, col_widths), 1):
            cell = ws2.cell(row=current_row, column=col_idx, value=h)
            cell.font      = Font(name="Arial", bold=True, size=10, color=COLOR_HEADER_FG)
            cell.fill      = hex_fill(COLOR_HEADER_BG)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = thin_border()
            ws2.column_dimensions[get_column_letter(col_idx)].width = w
        ws2.row_dimensions[current_row].height = 20
        current_row += 1

        # Match rows
        for i, m in enumerate(group_list):
            alt = (i % 2 == 0)
            base_fill = hex_fill(COLOR_ALT_ROW if alt else COLOR_WHITE)
            row_vals = [m["Stage"], m["Round"], m["Date"], m["Home Team"],
                        m["Score"], m["Away Team"], m["Result"], m["Venue"]]
            for col_idx, val in enumerate(row_vals, 1):
                cell = ws2.cell(row=current_row, column=col_idx, value=val)
                cell.font      = Font(name="Arial", size=10)
                cell.alignment = Alignment(horizontal="center" if col_idx not in (4, 6, 8) else "left",
                                           vertical="center")
                cell.border    = thin_border()
                if col_idx == 7 and m["Result"] in result_fills:
                    cell.fill = hex_fill(result_fills[m["Result"]])
                    cell.font = Font(name="Arial", size=10, bold=True)
                else:
                    cell.fill = base_fill
            ws2.row_dimensions[current_row].height = 17
            current_row += 1

        current_row += 1  # spacing between stages

    ws2.freeze_panes = "A2"


def _write_summary_sheet(ws3, stats, year):
    ws3.column_dimensions["A"].width = 28
    ws3.column_dimensions["B"].width = 20
    ws3.column_dimensions["C"].width = 35

    # Title
    ws3.merge_cells("A1:C1")
    t = ws3["A1"]
    t.value     = f"⚽  UCL {year-1}–{str(year)[2:]}  Season Summary"
    t.font      = Font(name="Arial", bold=True, size=16, color=COLOR_UCL_ACCENT)
    t.fill      = hex_fill(COLOR_UCL_DARK)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 38

    def write_section_header(row, label):
        ws3.merge_cells(f"A{row}:C{row}")
        c = ws3[f"A{row}"]
        c.value     = label
        c.font      = Font(name="Arial", bold=True, size=12, color=COLOR_STAGE_FG)
        c.fill      = hex_fill(COLOR_STAGE_BG)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws3.row_dimensions[row].height = 24

    def write_stat(row, label, value, note=""):
        cells_data = [(f"A{row}", label), (f"B{row}", value), (f"C{row}", note)]
        fills = [hex_fill("EEF3FF"), hex_fill("DDEEFF"), hex_fill("F5F8FF")]
        for (addr, val), fill in zip(cells_data, fills):
            c = ws3[addr]
            c.value     = val
            c.font      = Font(name="Arial", size=11, bold=(addr == f"B{row}"))
            c.fill      = fill
            c.alignment = Alignment(horizontal="left" if addr[0] != "B" else "center", vertical="center", indent=1)
            c.border    = thin_border()
        ws3.row_dimensions[row].height = 20

    # ── Overall Stats ──
    write_section_header(3, "  📊  Overall Statistics")
    write_stat(4,  "Total Matches Played",  stats["total"])
    write_stat(5,  "Total Goals Scored",    stats["goals"])
    write_stat(6,  "Avg Goals per Match",   stats["avg_goals"])
    write_stat(7,  "Home Wins",             stats["home_wins"], f"{round(stats['home_wins']/stats['total']*100,1)}% of matches" if stats["total"] else "")
    write_stat(8,  "Away Wins",             stats["away_wins"], f"{round(stats['away_wins']/stats['total']*100,1)}% of matches" if stats["total"] else "")
    write_stat(9,  "Draws",                 stats["draws"],     f"{round(stats['draws']/stats['total']*100,1)}% of matches" if stats["total"] else "")

    # ── Matches by Stage ──
    write_section_header(11, "  🏆  Matches by Stage")
    for i, (stage, cnt) in enumerate(sorted(stats["stages"].items(), key=lambda x: -x[1]), 12):
        write_stat(i, stage, cnt, f"{round(cnt/stats['total']*100,1)}% of total" if stats["total"] else "")

    next_row = 12 + len(stats["stages"]) + 1

    # ── Notable Matches ──
    write_section_header(next_row, "  ⭐  Notable Matches")
    if stats["biggest"] and stats["biggest"][1]:
        m = stats["biggest"][1]
        write_stat(next_row+1, "Biggest Win",
                   f"{m['Home Team']} {m['Score']} {m['Away Team']}",
                   f"{m['Date']} — {m['Stage']}")
    if stats["highest"] and stats["highest"][1]:
        m = stats["highest"][1]
        write_stat(next_row+2, "Highest Scoring",
                   f"{m['Home Team']} {m['Score']} {m['Away Team']}",
                   f"{stats['highest'][0]} total goals — {m['Date']}")

    # Scrape timestamp
    ts_row = next_row + 5
    ws3.merge_cells(f"A{ts_row}:C{ts_row}")
    ts = ws3[f"A{ts_row}"]
    ts.value     = f"Data source: FBref.com  |  Scraped on {datetime.now().strftime('%B %d, %Y at %H:%M')}"
    ts.font      = Font(name="Arial", italic=True, size=9, color="999999")
    ts.alignment = Alignment(horizontal="center")


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────

def main():
    print_banner()

    # 1. Year selection
    year = select_year()
    season_label = f"{year-1}-{str(year)[2:]}"
    url = FBREF_BASE + SEASON_URLS[year]

    console.print()
    console.print(Panel(
        f"[bold]Season:[/bold] [yellow]UCL {season_label}[/yellow]\n"
        f"[bold]Source:[/bold] [dim]{url}[/dim]",
        title="[bold blue]Selected Season[/bold blue]",
        border_style="blue",
        padding=(0, 2),
    ))
    console.print()

    # 2. Scrape
    matches = []
    soup = None
    with Progress(
        SpinnerColumn(spinner_name="dots", style="bold blue"),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(bar_width=40, style="blue", complete_style="green"),
        TaskProgressColumn(),
        console=console,
        transient=False,
    ) as progress:
        task = progress.add_task("[cyan]Starting…", total=100)

        soup = fetch_page(url, progress, task)
        if soup is not None:
            progress.update(task, advance=30)
            matches = parse_matches(soup, progress, task)
            progress.update(task, advance=30)

    if soup is None:
        console.print("[yellow]Live FBref fetch blocked. Trying automatic fallback dataset…[/yellow]")
        matches = fetch_matches_from_open_dataset(year)

        if matches:
            console.print(f"[green]✓  Loaded {len(matches)} matches from fallback dataset.[/green]")
        else:
            console.print(Panel(
                "[bold red]Automatic fallback also failed.[/bold red]\n\n"
                "You can still run the full parser/export by using a saved FBref HTML page.\n"
                "In your browser, open the same URL and save the page as .html, then provide the file path below.",
                title="[yellow]Fallback Option[/yellow]", border_style="yellow"
            ))
            local_path = Prompt.ask(
                "[bold yellow]Local FBref HTML path[/bold yellow] (leave blank to abort)",
                default=""
            ).strip()

            if not local_path:
                console.print("[bold red]✗  Aborted (no local file provided).[/bold red]")
                sys.exit(1)

            local_file = Path(local_path)
            if not local_file.exists():
                console.print(f"[bold red]✗  File not found:[/bold red] [dim]{local_file}[/dim]")
                sys.exit(1)

            soup = load_local_html(local_file)
            if soup is None:
                console.print("[bold red]✗  Failed to load local HTML file.[/bold red]")
                sys.exit(1)

            matches = parse_matches(soup)

    if not matches:
        console.print(Panel(
            "[bold red]No match data found.[/bold red]\n\n"
            "This may happen because:\n"
            "  • FBref blocked the request (try again in a moment)\n"
            "  • The season page structure changed\n"
            "  • The season hasn't started yet",
            title="[red]Error[/red]", border_style="red"
        ))
        sys.exit(1)

    console.print(f"\n  [bold green]✓  Scraped [yellow]{len(matches)}[/yellow] matches successfully![/bold green]\n")

    # 3. Preview & stats
    preview_matches(matches, year)
    stats = compute_stats(matches)
    print_stats(stats, year)

    # 4. Output path
    default_name = f"UCL_{season_label}_Results.xlsx"
    out_path_str = Prompt.ask(
        "[bold yellow]Output file path[/bold yellow]",
        default=default_name
    )
    filepath = Path(out_path_str)
    if filepath.suffix.lower() != ".xlsx":
        filepath = filepath.with_suffix(".xlsx")

    # 5. Export Excel
    console.print()
    with Progress(
        SpinnerColumn(spinner_name="star", style="bold yellow"),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(bar_width=40, style="yellow", complete_style="green"),
        TaskProgressColumn(),
        console=console,
    ) as progress:
        task = progress.add_task("[cyan]Building Excel file…", total=100)
        export_excel(matches, stats, year, filepath, progress, task)

    # 6. Done
    console.print()
    console.print(Panel(
        f"[bold green]✓  Export Complete![/bold green]\n\n"
        f"  [bold]File:[/bold]    [cyan]{filepath.resolve()}[/cyan]\n"
        f"  [bold]Matches:[/bold] [yellow]{len(matches)}[/yellow]\n"
        f"  [bold]Goals:[/bold]   [yellow]{stats['goals']}[/yellow]\n"
        f"  [bold]Sheets:[/bold]  All Matches · By Stage · Summary",
        title="[bold green]🏆  Done[/bold green]",
        border_style="green",
        padding=(1, 4),
    ))
    console.print()


if __name__ == "__main__":
    main()