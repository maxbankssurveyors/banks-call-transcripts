#!/usr/bin/env python3
"""
Daily call transcription for Banks Surveyors.

1. Reads Elevate "new call recording" emails (with .mp3 attachments) from a
   Microsoft 365 mailbox via Microsoft Graph.
2. Transcribes each recording locally with faster-whisper.
3. Writes one Markdown note per call, plus a daily index, to a SharePoint folder:
       <BASE_FOLDER>/<YYYY>/<YYYY-MM>/<YYYY-MM-DD HHMM> - <line> - <number>.md
       <BASE_FOLDER>/<YYYY>/<YYYY-MM>/<YYYY-MM-DD> - Daily index.md
4. Remembers which emails it has handled in <BASE_FOLDER>/_processed.json,
   so each call is only transcribed once and nothing in the mailbox is changed.

Configuration is by environment variable (set as GitHub Actions secrets/vars):
  AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET   (required)
  MAILBOX              mailbox receiving the recordings, e.g. maxwell@banks-surveyors.co.uk
  SHAREPOINT_SITE      e.g. bankssurveyors.sharepoint.com:/sites/BanksCharteredSurveyors
  BASE_FOLDER          folder inside the site's Documents library,
                       e.g. "Banks Chartered surveyors/Call Transcripts"
  LOOKBACK_DAYS        how far back to look for unprocessed emails (default 14)
  WHISPER_MODEL        default "large-v3-turbo" (near large-v3 accuracy, ~5x faster).
                       "large-v3" is the most accurate but needs far more runner time.
  SUBJECT_KEYWORDS     comma-separated words; an email is used only if its subject
                       contains one of them (default "recording")
  MAX_CALLS            safety cap per run (default 500)
  MIN_SECONDS          skip calls shorter than this (default 15)
  MAX_MINUTES          skip calls longer than this (default 25)
  EXTENSIONS           extension -> line owner, default "201=Luke Banks,202=Jessica Boulton,210=Banks Surveyors"
  SHARDS, SHARD        split one run into parallel batches (set by the workflow)
  INDEX_ONLY=1         only rebuild the daily index files (final step of a parallel run)
  DRY_RUN=1            transcribe and print, but do not upload or record state

Recordings can arrive one per email (Elevate's automatic notifications) or as a
.zip of many (the "Forward" button in the Elevate control panel); both work.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import quote
from zoneinfo import ZoneInfo

import requests

GRAPH = "https://graph.microsoft.com/v1.0"
UK = ZoneInfo("Europe/London")
AUDIO_EXT = (".mp3", ".wav", ".m4a", ".ogg", ".opus", ".wma", ".aac")

# Words the model should expect to hear; improves spelling of names and jargon.
DEFAULT_PROMPT = (
    "Banks Surveyors, Banks Chartered Surveyors, Luke Banks, Jessica Boulton, "
    "RICS, Level 2 survey, Level 3 survey, HomeBuyer Report, Building Survey, "
    "valuation, damp, subsidence, conveyancer, solicitor, estate agent, "
    "Lancashire, Longridge, Preston, Ribble Valley."
)


def env(name: str, default: str | None = None, required: bool = False) -> str:
    val = os.environ.get(name, default)
    if required and not val:
        sys.exit(f"Missing required setting: {name}")
    return val or ""


# --------------------------------------------------------------------------- Graph


class Graph:
    def __init__(self, tenant: str, client_id: str, secret: str):
        self.tenant, self.client_id, self.secret = tenant, client_id, secret
        self._token: str | None = None
        self._expires = 0.0
        self.s = requests.Session()

    def _auth(self) -> dict:
        if not self._token or time.time() > self._expires - 120:
            r = requests.post(
                f"https://login.microsoftonline.com/{self.tenant}/oauth2/v2.0/token",
                data={
                    "client_id": self.client_id,
                    "client_secret": self.secret,
                    "scope": "https://graph.microsoft.com/.default",
                    "grant_type": "client_credentials",
                },
                timeout=30,
            )
            r.raise_for_status()
            j = r.json()
            self._token = j["access_token"]
            self._expires = time.time() + int(j.get("expires_in", 3600))
        return {"Authorization": f"Bearer {self._token}"}

    def request(self, method: str, url: str, **kw) -> requests.Response:
        if not url.startswith("http"):
            url = GRAPH + url
        for attempt in range(5):
            r = self.s.request(method, url, headers={**self._auth(), **kw.pop("headers", {})}, timeout=120, **kw)
            if r.status_code in (429, 503, 504):
                time.sleep(int(r.headers.get("Retry-After", 2 ** attempt * 5)))
                continue
            return r
        return r

    def get_json(self, url: str, **kw) -> dict:
        r = self.request("GET", url, **kw)
        r.raise_for_status()
        return r.json()

    def paged(self, url: str, **kw):
        while url:
            j = self.get_json(url, **kw)
            yield from j.get("value", [])
            url = j.get("@odata.nextLink")
            kw = {}


# --------------------------------------------------------------------------- data


@dataclass
class Call:
    message_id: str
    attachment_id: str
    attachment_name: str
    subject: str
    received: dt.datetime            # UTC
    body_text: str
    when: dt.datetime = None         # UK local time of the call
    number: str = ""                 # other party's number, if found
    line: str = ""                   # whose line / storage owner, if found
    direction: str = ""              # Inbound / Outbound / ""
    duration_s: float = 0.0
    transcript_md: str = ""
    zip_member: str = ""             # set when the recording came inside a forwarded .zip
    extra: dict = field(default_factory=dict)

    @property
    def key(self) -> str:
        return f"{self.message_id}|{self.attachment_name}"


# Elevate extensions -> whose line it is. Override with EXTENSIONS="201=Luke Banks,202=..."
def extensions() -> dict[str, str]:
    raw = env("EXTENSIONS", "201=Luke Banks,202=Jessica Boulton,210=Banks Surveyors")
    return {k.strip(): v.strip() for k, v in (p.split("=", 1) for p in raw.split(",") if "=" in p)}


_ZIPS: dict[str, bytes] = {}  # attachment id -> zip bytes, so each zip downloads once per run


def html_to_text(html: str) -> str:
    html = re.sub(r"(?is)<(script|style).*?</\1>", " ", html)
    html = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", html)
    text = re.sub(r"<[^>]+>", " ", html)
    text = re.sub(r"&nbsp;", " ", text)
    text = re.sub(r"&amp;", "&", text)
    text = re.sub(r"[ \t]+", " ", text)
    return "\n".join(l.strip() for l in text.splitlines() if l.strip())


PHONE_RE = re.compile(r"(?<!\d)(\+?\d[\d ]{8,15}\d)(?!\d)")
MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
DT_PATTERNS = [
    # Elevate file name: cr_2026_Dec_08_14_11_39.mp3
    (re.compile(r"(20\d\d)[-_ ]([A-Za-z]{3})[-_ ](\d\d)[-_ ](\d\d)[-_.:](\d\d)(?:[-_.:](\d\d))?"), "ybd"),
    # 2026-12-01_10-04-33, 20261201_100433, 2026-12-01 10:04
    (re.compile(r"(20\d\d)[-_.]?(\d\d)[-_.]?(\d\d)[ T_-]+(\d\d)[-_.:]?(\d\d)(?:[-_.:]?(\d\d))?"), "ymd"),
    # Elevate email body: "Date/Time Received: 08/12/2026, 14:11:39 (GMT)"
    (re.compile(r"(\d\d)[-_./](\d\d)[-_./](20\d\d)[ ,T_-]+(\d\d)[-_.:](\d\d)(?:[-_.:](\d\d))?"), "dmy"),
]


def parse_datetime(text: str) -> dt.datetime | None:
    for rx, order in DT_PATTERNS:
        m = rx.search(text)
        if not m:
            continue
        groups = list(m.groups())
        if order == "ybd":
            mon = MONTHS.get(groups[1].lower())
            if not mon:
                continue
            groups[1] = str(mon)
        g = [int(x) if x else 0 for x in groups]
        try:
            if order in ("ymd", "ybd"):
                return dt.datetime(g[0], g[1], g[2], g[3], g[4], g[5], tzinfo=UK)
            return dt.datetime(g[2], g[1], g[0], g[3], g[4], g[5], tzinfo=UK)
        except ValueError:
            continue
    return None


def normalise_number(raw: str) -> str:
    n = re.sub(r"[^\d+]", "", raw)
    if n.startswith("+44"):
        n = "0" + n[3:]
    elif n.startswith("44") and len(n) == 12:
        n = "0" + n[2:]
    if len(n) == 11 and n.startswith("07"):
        return f"{n[:5]} {n[5:]}"
    if len(n) == 11 and n.startswith("0"):
        return f"{n[:5]} {n[5:]}" if n[1] != "2" else f"{n[:3]} {n[3:7]} {n[7:]}"
    return n


def enrich(call: Call, own_numbers: set[str]) -> None:
    """Pull date/time, other party's number, line and direction from the
    attachment name, subject and body. Elevate names recordings with the phone
    number, date and time; anything not found falls back to the email."""
    hay = " \n".join([call.attachment_name, call.subject, call.body_text])

    call.when = parse_datetime(call.attachment_name) or parse_datetime(call.subject) \
        or parse_datetime(call.body_text) or call.received.astimezone(UK)

    # Elevate bulk/forwarded file names: from_202_to_01632960555_cr_2026_Nov_16_09_24_53.mp3
    m = re.search(r"from_(\+?\d+)_to_(\+?\d+)", call.attachment_name)
    if m:
        exts = extensions()
        src, dst = m.group(1).lstrip("+"), m.group(2).lstrip("+")
        if src in exts:
            call.line, call.direction = exts[src], "Outbound"
            if dst not in exts:
                call.number = normalise_number(dst)
        elif dst in exts:
            call.line, call.direction = exts[dst], "Inbound"
            call.number = normalise_number(src)

    if not call.number:
        numbers = [normalise_number(m.group(1)) for m in PHONE_RE.finditer(hay)]
        numbers = [n for n in numbers if len(re.sub(r"\D", "", n)) >= 10]
        others = [n for n in numbers if re.sub(r"\D", "", n) not in own_numbers]
        if others:
            call.number = others[0]
        elif numbers:
            call.number = numbers[0]

    if not call.line:
        for name in ("Jessica Boulton", "Luke Banks", "Banks Surveyors"):
            if name.lower() in hay.lower():
                call.line = name
                break
    if not call.direction:
        m = re.search(r"\b(inbound|incoming|outbound|outgoing)\b", hay, re.I)
        if m:
            call.direction = "Inbound" if m.group(1).lower() in ("inbound", "incoming") else "Outbound"


# --------------------------------------------------------------------------- audio


def probe(path: Path) -> tuple[float, int]:
    out = subprocess.run(
        ["ffprobe", "-v", "error", "-select_streams", "a:0",
         "-show_entries", "stream=channels:format=duration", "-of", "json", str(path)],
        capture_output=True, text=True, check=True,
    ).stdout
    j = json.loads(out)
    dur = float(j.get("format", {}).get("duration", 0) or 0)
    ch = int((j.get("streams") or [{}])[0].get("channels", 1) or 1)
    return dur, ch


def split_channels(path: Path, workdir: Path) -> list[Path]:
    outs = []
    for i in (0, 1):
        o = workdir / f"{path.stem}.ch{i}.wav"
        subprocess.run(
            ["ffmpeg", "-v", "error", "-y", "-i", str(path),
             "-af", f"pan=mono|c0=c{i}", "-ar", "16000", str(o)],
            check=True,
        )
        outs.append(o)
    return outs


def channels_are_distinct(a: Path, b: Path) -> bool:
    """True if the two channels carry different audio (i.e. real stereo with
    one party per side) rather than the same mix duplicated."""
    import numpy as np  # bundled with faster-whisper's deps
    def load(p):
        raw = subprocess.run(["ffmpeg", "-v", "error", "-i", str(p), "-f", "s16le", "-ac", "1",
                              "-ar", "8000", "-"], capture_output=True, check=True).stdout
        return np.frombuffer(raw, dtype=np.int16).astype(np.float32)
    x, y = load(a), load(b)
    n = min(len(x), len(y))
    if n < 8000:
        return False
    x, y = x[:n], y[:n]
    if x.std() < 1 or y.std() < 1:
        return False
    corr = float(np.corrcoef(x, y)[0, 1])
    return corr < 0.9


def fmt_ts(sec: float) -> str:
    sec = int(round(sec))
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


class Transcriber:
    def __init__(self, model_name: str, prompt: str):
        from faster_whisper import WhisperModel
        cpu = os.cpu_count() or 2
        print(f"Loading Whisper model '{model_name}' on CPU ({cpu} threads)...", flush=True)
        self.model = WhisperModel(model_name, device="cpu", compute_type="int8", cpu_threads=cpu)
        self.prompt = prompt

    def _run(self, path: Path, words: bool):
        segs, _info = self.model.transcribe(
            str(path),
            language="en",
            beam_size=5,
            best_of=5,
            temperature=(0.0, 0.2, 0.4, 0.6),
            vad_filter=True,
            vad_parameters={"min_silence_duration_ms": 500},
            condition_on_previous_text=True,
            initial_prompt=self.prompt,
            word_timestamps=words,
        )
        return list(segs)

    def segments(self, path: Path):
        return [(s.start, s.end, s.text.strip()) for s in self._run(path, False) if s.text.strip()]

    def words(self, path: Path):
        out = []
        for s in self._run(path, True):
            for w in (s.words or []):
                if w.word.strip():
                    out.append((w.start, w.end, w.word.strip()))
        return out

    def transcribe(self, path: Path, workdir: Path, staff: str = "") -> tuple[str, float, str]:
        duration, channels = probe(path)
        mode = "single track (speakers not separated)"
        lines: list[str] = []
        if channels >= 2:
            left, right = split_channels(path, workdir)
            if channels_are_distinct(left, right):
                # Transcribe the call ONCE (mixed audio), then give each word to the
                # speaker whose channel is louder at that moment. Half the compute of
                # transcribing both channels separately, and keeps speaker labels.
                mode = "two-channel recording, speakers identified by channel"
                lines = speakers_by_channel(self.words(path), pcm(left), pcm(right), staff)
        if not lines:
            for s, _e, t in self.segments(path):
                lines.append(f"**[{fmt_ts(s)}]** {t}")
        if not lines:
            lines = ["_No speech detected in this recording._"]
        return "\n\n".join(lines), duration, mode


def pcm(path: Path, rate: int = 16000):
    import numpy as np
    raw = subprocess.run(["ffmpeg", "-v", "error", "-i", str(path), "-f", "s16le", "-ac", "1",
                          "-ar", str(rate), "-"], capture_output=True, check=True).stdout
    return np.frombuffer(raw, dtype=np.int16).astype(np.float32)


def speakers_by_channel(words, left, right, staff: str = "", rate: int = 16000) -> list[str]:
    """Assign each timed word to the louder channel, then group into turns."""
    import numpy as np
    tagged = []  # (start, end, speaker 'A'/'B', word)
    prev = "A"
    for s, e, w in words:
        i0, i1 = int(s * rate), max(int(e * rate), int(s * rate) + 160)
        a = float(np.sqrt(np.mean(left[i0:i1] ** 2))) if i1 <= len(left) and i0 < i1 else 0.0
        b = float(np.sqrt(np.mean(right[i0:i1] ** 2))) if i1 <= len(right) and i0 < i1 else 0.0
        if max(a, b) < 50:            # near silence on both: keep the current speaker
            who = prev
        elif a > b * 1.3:
            who = "A"
        elif b > a * 1.3:
            who = "B"
        else:                         # both talking / unclear: keep the current speaker
            who = prev
        tagged.append((s, e, who, w))
        prev = who
    # group into utterances: new one on speaker change or a pause
    utts: list[tuple[float, str, str]] = []  # (start, speaker, text)
    buf, start, who_now, last_end = [], None, None, None
    for s, e, who, w in tagged:
        gap = (s - last_end) if last_end is not None else 0
        if buf and (who != who_now or gap > 1.0 or (gap > 0.3 and buf[-1][-1:] in ".?!")):
            utts.append((start, who_now, " ".join(buf)))
            buf, start = [], None
        if start is None:
            start, who_now = s, who
        buf.append(w)
        last_end = e
    if buf:
        utts.append((start, who_now, " ".join(buf)))
    a_utts = [(s, t) for s, who, t in utts if who == "A"]
    b_utts = [(s, t) for s, who, t in utts if who == "B"]
    return interleave(a_utts, b_utts, staff)


def utterances(words: list[tuple[float, float, str]]) -> list[tuple[float, str]]:
    """Group one speaker's timed words into short utterances, split at pauses
    (or at sentence ends followed by a short pause), so the two sides of a
    call can be interleaved in the order things were actually said."""
    out: list[tuple[float, str]] = []
    start, buf, last_end = None, [], None
    for s, e, w in words:
        if buf and last_end is not None:
            gap = s - last_end
            if gap > 1.0 or (gap > 0.3 and buf[-1][-1:] in ".?!"):
                out.append((start, " ".join(buf)))
                start, buf = None, []
        if start is None:
            start = s
        buf.append(w)
        last_end = e
    if buf:
        out.append((start, " ".join(buf)))
    return out


def interleave(a: list[tuple[float, str]], b: list[tuple[float, str]], staff: str = "") -> list[str]:
    """Merge two speakers' utterances by time. If only one side says
    'Banks' (e.g. 'it's Jessica from Banks Surveyors'), name that side after
    the line owner and call the other side 'Caller'."""
    text_a = " ".join(t for _, t in a).lower()
    text_b = " ".join(t for _, t in b).lower()
    me = (staff.split()[0] if staff and staff != "Banks Surveyors" else "Banks Surveyors")
    name_a, name_b = "Speaker A", "Speaker B"
    if "banks" in text_b and "banks" not in text_a:
        name_a, name_b = "Caller", me
    elif "banks" in text_a and "banks" not in text_b:
        name_a, name_b = me, "Caller"
    merged = sorted([(s, name_a, t) for s, t in a] + [(s, name_b, t) for s, t in b], key=lambda x: x[0])
    lines: list[str] = []
    prev = None
    for s, who, t in merged:
        if who == prev and lines:
            lines[-1] += " " + t
        else:
            lines.append(f"**[{fmt_ts(s)}] {who}:** {t}")
        prev = who
    return lines


# --------------------------------------------------------------------------- SharePoint


class Folder:
    def __init__(self, g: Graph, site: str, base: str):
        self.g = g
        site_id = g.get_json(f"/sites/{site}")["id"]
        self.drive = f"/sites/{site_id}/drive"
        self.base = base.strip("/")

    def _path(self, rel: str) -> str:
        return quote(f"{self.base}/{rel}".strip("/"))

    def list(self, rel: str = "") -> list[dict]:
        """Children of a folder under BASE_FOLDER ([] if it doesn't exist)."""
        p = self._path(rel)
        url = f"{self.drive}/root:/{p}:/children?$select=name,folder,file&$top=999"
        out = []
        while url:
            r = self.g.request("GET", url)
            if r.status_code == 404:
                return []
            r.raise_for_status()
            j = r.json()
            out += j.get("value", [])
            url = j.get("@odata.nextLink")
        return out

    def read_text(self, rel: str) -> str | None:
        r = self.g.request("GET", f"{self.drive}/root:/{self._path(rel)}:/content")
        if r.status_code == 404:
            return None
        r.raise_for_status()
        return r.content.decode("utf-8")

    def write_text(self, rel: str, text: str) -> str:
        r = self.g.request(
            "PUT", f"{self.drive}/root:/{self._path(rel)}:/content",
            data=text.encode("utf-8"), headers={"Content-Type": "text/markdown; charset=utf-8"},
        )
        r.raise_for_status()
        return r.json().get("webUrl", "")


# --------------------------------------------------------------------------- notes


def safe(s: str) -> str:
    s = re.sub(r'[\\/:*?"<>|#%&{}~]', "", s)
    return re.sub(r"\s+", " ", s).strip() or "Unknown"


def note_name(c: Call) -> str:
    parts = [c.when.strftime("%Y-%m-%d %H%M")]
    if c.line:
        parts.append(c.line.split()[0])
    parts.append(c.number or "unknown number")
    return safe(" - ".join(parts)) + ".md"


def render_note(c: Call, model: str, mode: str) -> str:
    rows = [
        ("Date", c.when.strftime("%A %d %B %Y")),
        ("Time", c.when.strftime("%H:%M")),
        ("Length", fmt_ts(c.duration_s) if c.duration_s else "unknown"),
        ("Other party", c.number or "not shown"),
        ("Line", c.line or "not shown"),
    ]
    if c.direction:
        rows.append(("Direction", c.direction))
    rows += [
        ("Recording file", c.attachment_name),
        ("Email subject", c.subject),
        ("Transcribed", f"{dt.datetime.now(UK):%d %b %Y %H:%M} with Whisper {model}, {mode}"),
    ]
    table = "\n".join(f"| {k} | {str(v).replace('|', '/')} |" for k, v in rows)
    title = f"Call {c.when:%d %b %Y %H:%M}" + (f" with {c.number}" if c.number else "")
    return (
        f"# {title}\n\n| | |\n|---|---|\n{table}\n\n"
        f"## Transcript\n\n{c.transcript_md}\n\n---\n"
        f"_Automatic transcript. Names, numbers and addresses may be misheard - "
        f"check the recording before relying on them._\n"
    )


def render_index(day: dt.date, entries: list[dict]) -> str:
    entries = sorted(entries, key=lambda e: e["time"])
    lines = [f"# Calls on {day:%A %d %B %Y}\n", f"{len(entries)} recorded call(s).\n",
             "| Time | Line | Other party | Length | Summary | Note |", "|---|---|---|---|---|---|"]
    for e in entries:
        summ = (e.get("summary") or "").replace("|", "/")
        lines.append(f"| {e['time']} | {e['line'] or '-'} | {e['number'] or '-'} | {e['length']} | "
                     f"{summ or '-'} | {e['note']} |")
    return "\n".join(lines) + "\n"


# --------------------------------------------------------------------------- daily index


NOTE_RE = re.compile(r"^(\d{4}-\d\d-\d\d) (\d\d)(\d\d) - .*\.md$")


def rebuild_index(folder: Folder, day: dt.date, month_listing: list[dict] | None = None) -> None:
    """Write '<day> - Daily index.md' from the call notes in that month's folder."""
    rel_dir = f"{day:%Y}/{day:%Y-%m}"
    listing = month_listing if month_listing is not None else folder.list(rel_dir)
    entries = []
    for item in listing:
        name = item.get("name", "")
        m = NOTE_RE.match(name)
        if not m or m.group(1) != day.isoformat():
            continue
        text = folder.read_text(f"{rel_dir}/{name}") or ""
        def row(label):
            mm = re.search(rf"^\| {label} \| (.*?) \|$", text, re.M)
            v = mm.group(1).strip() if mm else ""
            return "" if v in ("not shown", "unknown") else v
        sm = re.search(r"^## Summary\s*\n+(.+?)(?:\n\n|\n##|$)", text, re.M | re.S)
        summary = re.split(r"(?<=[.!?])\s", sm.group(1).strip().replace("\n", " "))[0] if sm else ""
        entries.append({"time": f"{m.group(2)}:{m.group(3)}", "line": row("Line"),
                        "number": row("Other party"), "length": row("Length") or "-",
                        "summary": summary, "note": name[:-3]})
    if entries:
        folder.write_text(f"{rel_dir}/{day:%Y-%m-%d} - Daily index.md", render_index(day, entries))


def rebuild_all_indexes(folder: Folder) -> None:
    for year in folder.list(""):
        if "folder" not in year or not re.fullmatch(r"\d{4}", year["name"]):
            continue
        for month in folder.list(year["name"]):
            if "folder" not in month or not re.fullmatch(r"\d{4}-\d\d", month["name"]):
                continue
            listing = folder.list(f"{year['name']}/{month['name']}")
            days = sorted({NOTE_RE.match(i["name"]).group(1) for i in listing
                           if NOTE_RE.match(i.get("name", ""))})
            for d in days:
                rebuild_index(folder, dt.date.fromisoformat(d), listing)
                print(f"Index rebuilt for {d}", flush=True)


# --------------------------------------------------------------------------- main


def find_recording_emails(g: Graph, mailbox: str, since: dt.datetime, keywords: list[str]):
    import io
    import zipfile
    since_s = since.strftime("%Y-%m-%dT%H:%M:%SZ")
    url = (f"/users/{quote(mailbox)}/messages"
           f"?$filter=receivedDateTime ge {since_s} and hasAttachments eq true"
           f"&$select=id,subject,receivedDateTime,body&$orderby=receivedDateTime asc&$top=50")
    for m in g.paged(url, headers={"Prefer": 'outlook.body-content-type="text"'}):
        subj = m.get("subject") or ""
        if keywords and not any(k in subj.lower() for k in keywords):
            continue
        body = (m.get("body") or {}).get("content") or ""
        base = dict(message_id=m["id"], subject=subj,
                    received=dt.datetime.fromisoformat(m["receivedDateTime"].replace("Z", "+00:00")),
                    body_text=html_to_text(body) if "<" in body else body)
        atts = g.get_json(f"/users/{quote(mailbox)}/messages/{m['id']}/attachments"
                          f"?$select=id,name,contentType,size")
        for a in atts.get("value", []):
            name = a.get("name") or ""
            if name.lower().endswith(AUDIO_EXT) or (a.get("contentType") or "").startswith("audio/"):
                yield Call(attachment_id=a["id"], attachment_name=name, **base)
            elif name.lower().endswith(".zip"):
                # "Forward" from the Elevate control panel sends recordings as a zip
                if a["id"] not in _ZIPS:
                    r = g.request("GET", f"/users/{quote(mailbox)}/messages/{m['id']}/attachments/{a['id']}/$value")
                    r.raise_for_status()
                    _ZIPS[a["id"]] = r.content
                with zipfile.ZipFile(io.BytesIO(_ZIPS[a["id"]])) as z:
                    for member in sorted(z.namelist()):
                        if member.lower().endswith(AUDIO_EXT):
                            yield Call(attachment_id=a["id"], attachment_name=Path(member).name,
                                       zip_member=member, **base)


def fetch_audio(g: Graph, mailbox: str, c: Call) -> bytes:
    if c.zip_member:
        import io
        import zipfile
        with zipfile.ZipFile(io.BytesIO(_ZIPS[c.attachment_id])) as z:
            return z.read(c.zip_member)
    r = g.request("GET", f"/users/{quote(mailbox)}/messages/{c.message_id}/attachments/{c.attachment_id}/$value")
    r.raise_for_status()
    return r.content


def main() -> None:
    dry = env("DRY_RUN") == "1"
    g = Graph(env("AZURE_TENANT_ID", required=True), env("AZURE_CLIENT_ID", required=True),
              env("AZURE_CLIENT_SECRET", required=True))
    folder = Folder(g, env("SHAREPOINT_SITE", "bankssurveyors.sharepoint.com:/sites/BanksCharteredSurveyors"),
                    env("BASE_FOLDER", "Banks Chartered surveyors/Call Transcripts"))

    if env("INDEX_ONLY") == "1":  # final step after a parallel (sharded) run
        rebuild_all_indexes(folder)
        return

    mailbox = env("MAILBOX", "maxwell@banks-surveyors.co.uk")
    keywords = [k.strip().lower() for k in env("SUBJECT_KEYWORDS", "recording").split(",") if k.strip()]
    lookback = int(env("LOOKBACK_DAYS", "14"))
    max_calls = int(env("MAX_CALLS", "500"))
    model_name = env("WHISPER_MODEL", "large-v3-turbo")
    min_secs = float(env("MIN_SECONDS", "15"))        # skip calls shorter than this
    max_secs = float(env("MAX_MINUTES", "25")) * 60   # and longer than this
    shards = max(1, int(env("SHARDS", "1") or 1))
    shard = int(env("SHARD", "0") or 0)
    own_numbers = {re.sub(r"\D", "", n) for n in env("OWN_NUMBERS", "441772974601,441772974602").split(",")}
    own_numbers |= {"0" + n[2:] for n in own_numbers if n.startswith("44")}

    # State: which recordings are done. Parallel runs each keep their own file;
    # every run reads them all.
    done: dict = {}
    for item in folder.list(""):
        if re.fullmatch(r"_processed(-\d+)?\.json", item.get("name", "")):
            done.update(json.loads(folder.read_text(item["name"]) or "{}").get("processed", {}))
    state_name = "_processed.json" if shards == 1 else f"_processed-{shard}.json"
    mine: dict = dict(done) if shards == 1 else {}
    done_notes = {v.get("note") for v in done.values()}

    since = dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=lookback)
    todo, seen = [], set()
    for c in find_recording_emails(g, mailbox, since, keywords):
        if c.key in done:
            continue
        enrich(c, own_numbers)
        note = f"{c.when:%Y}/{c.when:%Y-%m}/{note_name(c)}"
        if note in done_notes or note in seen:  # same call arrived twice (e.g. emailed and forwarded)
            continue
        seen.add(note)
        todo.append(c)
    # Each call always lands in the same batch (by a hash of its note name), so
    # parallel batches never skip or double up, whatever order they start in.
    import zlib
    todo = [c for c in todo
            if zlib.crc32(f"{c.when:%Y-%m-%d %H%M%S} {c.number}".encode()) % shards == shard][:max_calls]
    print(f"{len(todo)} new recording(s) to transcribe"
          + (f" (batch {shard + 1} of {shards})." if shards > 1 else "."), flush=True)
    if not todo:
        return

    tr = Transcriber(model_name, env("WHISPER_PROMPT", DEFAULT_PROMPT))
    days: set[dt.date] = set()
    failures = 0
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp)
        for i, c in enumerate(todo, 1):
            try:
                audio = work / safe(c.attachment_name or f"call{i}.mp3")
                audio.write_bytes(fetch_audio(g, mailbox, c))
                length, _ch = probe(audio)
                if length < min_secs or length > max_secs:
                    why = "too short" if length < min_secs else "too long"
                    print(f"[{i}/{len(todo)}] SKIPPED {c.attachment_name}: {fmt_ts(length)} ({why})", flush=True)
                    if not dry:
                        mine[c.key] = {"note": None, "skipped": f"{why}, {fmt_ts(length)}",
                                       "at": dt.datetime.now(UK).isoformat()}
                        folder.write_text(state_name, json.dumps({"processed": mine}, indent=1))
                    continue
                t0 = time.time()
                c.transcript_md, c.duration_s, mode = tr.transcribe(audio, work, c.line)
                print(f"[{i}/{len(todo)}] {c.when:%Y-%m-%d %H:%M} {c.line or '?'} {c.number or '?'} "
                      f"({fmt_ts(c.duration_s)}) transcribed in {time.time() - t0:.0f}s", flush=True)
                rel = f"{c.when:%Y}/{c.when:%Y-%m}/{note_name(c)}"
                text = render_note(c, model_name, mode)
                if dry:
                    print(text)
                else:
                    folder.write_text(rel, text)
                    mine[c.key] = {"note": rel, "at": dt.datetime.now(UK).isoformat()}
                    # save progress after every call so a timeout loses nothing
                    folder.write_text(state_name, json.dumps({"processed": mine}, indent=1))
                days.add(c.when.date())
            except Exception as e:  # keep going; failed calls are retried next run
                failures += 1
                print(f"[{i}/{len(todo)}] FAILED {c.attachment_name}: {e}", file=sys.stderr, flush=True)

    if not dry and shards == 1:  # parallel runs leave the index to the final step
        for d in sorted(days):
            rebuild_index(folder, d)
    print(f"Done. {len(todo) - failures} transcribed, {failures} failed.")
    if failures:
        sys.exit(1)


if __name__ == "__main__":
    main()
