"""
Team dashboard (v2.11): binders made with this tool, time per binder and (optionally) estimated time saved.

Built only from this PC's run history - no SurePrep call. Output is ONE self-contained HTML file (no scripts, no
internet resources), so it opens anywhere and can be attached to an email.

Privacy: no client names, emails or SSNs exist in run history. Locators are left out unless asked for, and the
problem list strips quoted text (which can hold locators or file names) before grouping.

Time saved is an ESTIMATE and is shown only when the minutes a binder takes by hand are known
(SUREPREP_MANUAL_MINUTES_PER_BINDER in .env, or given in the request): binders x manual time - time the tool took.
"""

from __future__ import annotations

import html
import re
import statistics
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

DONE = {"SUBMITTED", "UPLOADED"}
FAILED = {"INVALID", "NO_DOCUMENTS", "CREATE_FAILED", "UPLOAD_FAILED", "SUBMIT_FAILED", "NOT_PROCESSED", "UNKNOWN"}


def period_range(period: Optional[str] = None, days: Optional[int] = None,
                 today: Optional[date] = None) -> Tuple[date, date, str]:
    """(first day, last day inclusive, label). Default: this month so far."""
    today = today or date.today()
    if days:
        start = today - timedelta(days=int(days) - 1)
        return start, today, f"last {int(days)} day{'s' if int(days) != 1 else ''}"
    p = (period or "this_month").strip().lower().replace(" ", "_")
    if p == "last_month":
        end = today.replace(day=1) - timedelta(days=1)
        return end.replace(day=1), end, end.strftime("%B %Y")
    if p in ("all", "all_time"):
        return date(2000, 1, 1), today, "all time"
    return today.replace(day=1), today, today.strftime("%B %Y") + " (so far)"


def _day(value: Any) -> Optional[date]:
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value)).date()
    except ValueError:
        return None


_QUOTED = re.compile(r"'[^']*'|\"[^\"]*\"")
_CODE = re.compile(r"\[(\d{3,4})\]|\berror (\d{3,4})\b|\b(1\d{3})\b")


def problem_key(error: Any) -> str:
    """Group errors without exposing locators/file names: '[1042] ...' by its code, else the wording with quotes removed."""
    text = str(error or "").strip()
    if not text:
        return "unknown"
    match = _CODE.search(text)
    first = _QUOTED.sub("'…'", text.split(";")[0]).strip()
    first = re.sub(r"\b\d{5,}\b", "…", first)  # binder IDs and similar numbers
    first = re.sub(r"(?:[A-Za-z]:\\|\\\\)[^\s;,]*", "…", first)  # folder paths (can hold a Windows user name)
    first = first[:90] + ("…" if len(first) > 90 else "")
    if match:
        code = next(g for g in match.groups() if g)
        return f"SurePrep error {code}: {first}" if f"[{code}]" not in first else first
    return first


@dataclass
class Stats:
    start: date
    end: date
    label: str
    manual_minutes: Optional[float] = None
    created: int = 0
    added: int = 0
    attention: int = 0
    documents: int = 0
    runs: int = 0
    seconds: List[float] = field(default_factory=list)
    per_day: Dict[date, int] = field(default_factory=dict)
    per_scope: Dict[Tuple[str, str], Dict[str, Any]] = field(default_factory=dict)
    problems: List[Tuple[str, int]] = field(default_factory=list)
    recent: List[Dict[str, Any]] = field(default_factory=list)
    triggers: Dict[str, int] = field(default_factory=dict)

    @property
    def average_seconds(self) -> Optional[float]:
        return statistics.mean(self.seconds) if self.seconds else None

    @property
    def median_seconds(self) -> Optional[float]:
        return statistics.median(self.seconds) if self.seconds else None

    @property
    def saved_hours(self) -> Optional[float]:
        """Estimate: created binders x manual minutes - the time this tool took for them."""
        if not self.manual_minutes or not self.created:
            return None
        spent = sum(self.seconds)  # only finished new binders carry seconds here
        return max(0.0, self.created * self.manual_minutes * 60 - spent) / 3600


def compute(binder_rows: List[Dict[str, Any]], run_rows: List[Dict[str, Any]], start: date, end: date, label: str,
            manual_minutes: Optional[float] = None, recent_limit: int = 15) -> Stats:
    stats = Stats(start, end, label, manual_minutes)
    in_window = lambda r: (d := _day(r.get("Finished"))) is not None and start <= d <= end  # noqa: E731
    problems: Counter = Counter()
    scope: Dict[Tuple[str, str], Dict[str, Any]] = defaultdict(lambda: {"created": 0, "added": 0, "attention": 0, "seconds": []})
    per_day: Dict[date, int] = defaultdict(int)
    triggers: Counter = Counter()
    for r in run_rows:
        if in_window(r):
            stats.runs += 1
            triggers[str(r.get("Trigger") or "manual")] += 1
    for r in binder_rows:
        if not in_window(r):
            continue
        key = (str(r.get("Environment") or "?"), str(r.get("Domain") or ""))
        status = str(r.get("Status") or "")
        mode = r.get("Mode") or "create"
        stats.documents += int(r.get("Documents uploaded") or 0)
        if status in DONE and r.get("Binder ID"):
            if mode == "add":
                stats.added += 1
                scope[key]["added"] += 1
            else:
                stats.created += 1
                scope[key]["created"] += 1
                per_day[_day(r.get("Finished"))] += 1
                if r.get("Time taken (s)") is not None:
                    stats.seconds.append(float(r["Time taken (s)"]))
                    scope[key]["seconds"].append(float(r["Time taken (s)"]))
        elif status in FAILED:
            stats.attention += 1
            scope[key]["attention"] += 1
            problems[problem_key(r.get("Error"))] += 1
        if r.get("Binder ID"):
            stats.recent.append(r)
    stats.recent = sorted(stats.recent, key=lambda r: str(r.get("Finished") or ""), reverse=True)[:recent_limit]
    stats.per_day = dict(sorted(per_day.items()))
    stats.per_scope = dict(sorted(scope.items()))
    stats.problems = problems.most_common(8)
    stats.triggers = dict(triggers)
    return stats


# --------------------------------------------------------------------------- HTML
def _e(value: Any) -> str:
    return html.escape("" if value is None else str(value), quote=True)


def _fmt_s(value: Optional[float]) -> str:
    return "-" if value is None else (f"{value:.1f} s" if value < 120 else f"{value / 60:.1f} min")


def _bars(per_day: Dict[date, int], start: date, end: date) -> str:
    days = []
    d = max(start, end - timedelta(days=61))  # at most ~2 months of bars
    while d <= end:
        days.append(d)
        d += timedelta(days=1)
    if not days:
        return ""
    peak = max([per_day.get(x, 0) for x in days] + [1])
    width, height, left, bottom = 760, 200, 36, 28
    slot = (width - left - 8) / len(days)
    bar = max(2.0, slot * 0.7)
    parts = [f'<svg viewBox="0 0 {width} {height + bottom}" role="img" aria-label="New binders per day" class="chart">']
    for frac in (0.5, 1.0):
        y = height - (height - 16) * frac
        parts.append(f'<line x1="{left}" x2="{width - 8}" y1="{y:.1f}" y2="{y:.1f}" class="grid"/>'
                     f'<text x="{left - 6}" y="{y + 4:.1f}" class="axis" text-anchor="end">{round(peak * frac)}</text>')
    parts.append(f'<line x1="{left}" x2="{width - 8}" y1="{height}" y2="{height}" class="base"/>')
    step = max(1, len(days) // 10)
    for i, day in enumerate(days):
        count = per_day.get(day, 0)
        x = left + i * slot + (slot - bar) / 2
        h = (height - 16) * count / peak
        if count:
            parts.append(f'<rect x="{x:.1f}" y="{height - h:.1f}" width="{bar:.1f}" height="{h:.1f}" rx="2" class="bar">'
                         f'<title>{_e(day.isoformat())}: {count}</title></rect>')
        if i % step == 0:
            parts.append(f'<text x="{x + bar / 2:.1f}" y="{height + 18}" class="axis" text-anchor="middle">'
                         f'{_e(day.strftime("%d %b"))}</text>')
    parts.append("</svg>")
    return "".join(parts)


CSS = """
:root{--ink:#1c2430;--muted:#5a6676;--line:#e4e9ef;--navy:#0f2a44;--teal:#1f7f7a;--tint:#e8f5f4;--warn:#b45309}
*{box-sizing:border-box}body{margin:0;font-family:"Segoe UI",system-ui,-apple-system,sans-serif;color:var(--ink);background:#f6f8fa}
header{background:var(--navy);color:#fff;padding:28px 40px}header h1{margin:0 0 4px;font-size:24px;font-weight:600}
header p{margin:0;color:#c9d6e2;font-size:14px}main{max-width:1060px;margin:0 auto;padding:24px 40px 48px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:22px}
.kpi{background:#fff;border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.kpi b{display:block;font-size:28px;color:var(--teal);font-weight:600;line-height:1.15}.kpi span{font-size:13px;color:var(--muted)}
.kpi.warn b{color:var(--warn)}section{background:#fff;border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:18px}
h2{font-size:16px;margin:0 0 10px;color:var(--navy);font-weight:600}table{width:100%;border-collapse:collapse;font-size:13.5px}
th{text-align:left;color:var(--muted);font-weight:600;font-size:12px;text-transform:uppercase;letter-spacing:.04em;border-bottom:1.5px solid #c9d2dc;padding:6px 8px}
td{border-bottom:1px solid var(--line);padding:6px 8px}td.n,th.n{text-align:right}.note{font-size:12.5px;color:var(--muted);margin:8px 0 0}
.chart{width:100%;height:auto}.chart .bar{fill:var(--teal)}.chart .grid{stroke:var(--line)}.chart .base{stroke:#9aa6b2}
.chart .axis{font-size:11px;fill:var(--muted)}.two{display:grid;grid-template-columns:1fr 1fr;gap:18px}.two section{margin:0}
footer{font-size:12px;color:var(--muted);margin-top:18px}@media print{body{background:#fff}section,.kpi{break-inside:avoid}}
"""


def render_html(stats: Stats, meta: Dict[str, Any], include_locators: bool = False) -> str:
    saved = stats.saved_hours
    kpis = [
        (str(stats.created), "new binders created and submitted", False),
        (_fmt_s(stats.median_seconds), "typical time per binder (median)", False),
        (f"{saved:.1f} h" if saved is not None else "-",
         f"estimated time saved ({stats.manual_minutes:g} min by hand each)" if saved is not None
         else "time saved: set the minutes a binder takes by hand", False),
        (str(stats.attention), "rows that needed attention", stats.attention > 0),
    ]
    out = ["<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>",
           f"<title>SurePrep Binder dashboard - {_e(stats.label)}</title><style>{CSS}</style></head><body>",
           f"<header><h1>SurePrep Binder dashboard</h1><p>{_e(stats.label)} · {_e(meta.get('scope_label', 'all environments'))}"
           f" · made {_e(meta.get('made', ''))}</p></header><main>",
           "<div class='kpis'>"]
    for value, label, warn in kpis:
        out.append(f"<div class='kpi{' warn' if warn else ''}'><b>{_e(value)}</b><span>{_e(label)}</span></div>")
    out.append("</div>")

    out.append("<section><h2>New binders per day</h2>")
    out.append(_bars(stats.per_day, stats.start, stats.end) if stats.per_day else "<p class='note'>No new binders in this period.</p>")
    extra = [f"{stats.added} existing binder{'s' if stats.added != 1 else ''} got late documents",
             f"{stats.documents} document{'s' if stats.documents != 1 else ''} uploaded",
             f"{stats.runs} run{'s' if stats.runs != 1 else ''}"]
    if stats.triggers:
        extra.append("started by " + ", ".join(f"{k} {v}" for k, v in sorted(stats.triggers.items())))
    out.append(f"<p class='note'>Also: {_e('; '.join(extra))}. Average time per binder {_e(_fmt_s(stats.average_seconds))}.</p></section>")

    out.append("<div class='two'><section><h2>By environment and domain</h2><table><tr><th>Where</th>"
               "<th class='n'>New</th><th class='n'>Late docs</th><th class='n'>Attention</th><th class='n'>Median time</th></tr>")
    for (env, domain), row in stats.per_scope.items():
        med = statistics.median(row["seconds"]) if row["seconds"] else None
        out.append(f"<tr><td>{_e(env)}{' / ' + _e(domain) if domain else ''}</td><td class='n'>{row['created']}</td>"
                   f"<td class='n'>{row['added']}</td><td class='n'>{row['attention']}</td><td class='n'>{_e(_fmt_s(med))}</td></tr>")
    if not stats.per_scope:
        out.append("<tr><td colspan='5'>Nothing in this period.</td></tr>")
    out.append("</table></section><section><h2>What needed attention</h2>")
    if stats.problems:
        out.append("<table><tr><th>Reason</th><th class='n'>Rows</th></tr>")
        out.extend(f"<tr><td>{_e(reason)}</td><td class='n'>{count}</td></tr>" for reason, count in stats.problems)
        out.append("</table><p class='note'>Each failed row keeps its documents in the Failed folder with a ready-to-fix sheet.</p>")
    else:
        out.append("<p class='note'>Nothing - every row went through.</p>")
    out.append("</section></div>")

    out.append("<section><h2>Latest binders</h2><table><tr><th>Finished</th><th>Where</th>"
               + ("<th>Locator</th>" if include_locators else "")
               + "<th class='n'>Binder ID</th><th>Status</th><th class='n'>Docs</th><th class='n'>Time</th></tr>")
    for r in stats.recent:
        where = f"{r.get('Environment')}{' / ' + str(r.get('Domain')) if r.get('Domain') else ''}"
        out.append(f"<tr><td>{_e(str(r.get('Finished') or '')[:16].replace('T', ' '))}</td><td>{_e(where)}</td>"
                   + (f"<td>{_e(r.get('Locator_No'))}</td>" if include_locators else "")
                   + f"<td class='n'>{_e(r.get('Binder ID'))}</td><td>{_e(r.get('Status'))}"
                   + (" (late documents)" if r.get("Mode") == "add" else "")
                   + f"</td><td class='n'>{_e(r.get('Documents uploaded'))}</td><td class='n'>{_e(_fmt_s(r.get('Time taken (s)')))}</td></tr>")
    if not stats.recent:
        out.append("<tr><td colspan='7'>No binders in this period.</td></tr>")
    out.append("</table></section>")

    notes = ["Source: this PC's run history of the SurePrep Binder Assistant (no SurePrep data was read). "
             "Binders made in FileRoom or on other PCs are not included."]
    if saved is not None:
        notes.append(f"Time saved is an estimate: {stats.created} binders x {stats.manual_minutes:g} minutes by hand, "
                     "minus the time the tool took.")
    notes.append("SurePrep's own API submission log already counts these submissions - do not add these numbers to "
                 "firm-wide analytics a second time.")
    out.append("<footer>" + "<br>".join(_e(n) for n in notes) + "</footer></main></body></html>")
    return "".join(out)


def chat_summary(stats: Stats) -> List[str]:
    saved = stats.saved_hours
    lines = [f"📊 {stats.label}: {stats.created} new binder{'s' if stats.created != 1 else ''} created and submitted, "
             f"{stats.added} got late documents, {stats.attention} row{'s' if stats.attention != 1 else ''} needed attention.",
             f"⏱️ Time per binder: median {_fmt_s(stats.median_seconds)}, average {_fmt_s(stats.average_seconds)} "
             f"({stats.documents} documents uploaded in {stats.runs} run{'s' if stats.runs != 1 else ''})."]
    if saved is not None:
        lines.append(f"💡 Estimated time saved: {saved:.1f} hours ({stats.manual_minutes:g} min by hand per binder).")
    else:
        lines.append("💡 Time saved: not estimated - tell me how many minutes one binder takes by hand in FileRoom, "
                     "or set SUREPREP_MANUAL_MINUTES_PER_BINDER in .env.")
    if stats.problems:
        lines.append("Top reason for attention: " + f"{stats.problems[0][0]} ({stats.problems[0][1]})")
    return lines
