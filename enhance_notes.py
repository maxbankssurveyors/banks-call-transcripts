#!/usr/bin/env python3
"""
Claude review of call notes in SharePoint.

For every call note that hasn't been reviewed yet, Claude reads Whisper's
transcript and adds:
  - a short summary, action items and key details (client, property, job
    references, dates, money),
  - a corrected transcript: only clear transcription errors are fixed, anything
    uncertain is marked [?], nothing is invented,
and the original Whisper transcript is kept underneath, unchanged.

Claude cannot hear audio; it works from Whisper's text plus the context of the
whole call, which is enough to fix most misheard names, places and terms.

Settings (environment): the same Microsoft ones as transcribe_calls.py, plus
  ANTHROPIC_API_KEY   (required; skipped with a message if missing)
  CLAUDE_MODEL        default "claude-sonnet-5-5"
  REVIEW_LIMIT        max notes per run (default 500)
  REVIEW_WORKERS      notes reviewed at once (default 4)
"""

from __future__ import annotations

import datetime as dt
import json
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

import transcribe_calls as T

MARK = "| Reviewed by Claude |"

SYSTEM = """You review automatic transcripts of business phone calls for Banks Chartered Surveyors, \
a RICS firm of chartered surveyors and land agents in Lancashire, UK (staff include Luke Banks and \
Jessica Boulton). The transcripts come from Whisper speech recognition and contain mishearings.

Rules:
- Fix only clear transcription errors where the context makes the right word obvious \
(e.g. surveying terms, place names, repeated names spelled inconsistently, obvious homophones).
- If a word or name is unclear and you are not confident, leave it as heard and append [?].
- Never invent, add, remove or reorder what was said. Keep every line, timestamp and speaker \
label exactly as given. Do not tidy up speech (keep "yeah", repetition, false starts).
- British English spelling.
- The summary, actions and details must only state what the call actually says.

Reply with JSON only, no prose, in exactly this shape:
{"summary": "2-4 sentences",
 "actions": ["follow-up 1", "..."],
 "details": {"people": ["..."], "organisations": ["..."], "properties_or_land": ["..."],
             "job_references": ["..."], "dates_and_deadlines": ["..."], "money": ["..."],
             "phone_or_email": ["..."]},
 "corrected_transcript": "the full transcript, same lines, same format",
 "corrections": ["heard -> corrected (why)", "..."]}
Use empty lists where nothing applies."""


def claude(api_key: str, model: str, note_text: str) -> dict:
    body = {
        "model": model,
        "max_tokens": 16000,
        "system": SYSTEM,
        "messages": [{"role": "user", "content": "Here is the call note:\n\n" + note_text}],
    }
    for attempt in range(6):
        r = requests.post("https://api.anthropic.com/v1/messages", json=body, timeout=300, headers={
            "x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"})
        if r.status_code in (429, 500, 502, 503, 529):
            time.sleep(int(r.headers.get("retry-after", 0) or 0) or 5 * 2 ** attempt)
            continue
        r.raise_for_status()
        text = "".join(b.get("text", "") for b in r.json().get("content", []) if b.get("type") == "text")
        m = re.search(r"\{.*\}", text, re.S)
        if not m:
            raise ValueError("Claude did not return JSON")
        return json.loads(m.group(0))
    r.raise_for_status()
    raise RuntimeError("Claude API kept failing")


def bullets(items) -> str:
    items = [str(i).strip() for i in (items or []) if str(i).strip()]
    return "\n".join(f"- {i}" for i in items) if items else "- None"


def build_note(original: str, res: dict, model: str) -> str:
    head, sep, rest = original.partition("## Transcript")
    whisper = rest.split("\n---\n")[0].strip() if sep else ""
    footer = original[original.rfind("\n---\n"):] if "\n---\n" in original else ""
    head = head.rstrip() + f"\n{MARK} {dt.datetime.now(T.UK):%d %b %Y %H:%M} ({model}) |\n"

    d = res.get("details") or {}
    labels = [("people", "People"), ("organisations", "Organisations"),
              ("properties_or_land", "Property / land"), ("job_references", "Job references"),
              ("dates_and_deadlines", "Dates and deadlines"), ("money", "Money"),
              ("phone_or_email", "Phone / email")]
    detail_lines = [f"- **{lab}:** {', '.join(map(str, d.get(k) or []))}" for k, lab in labels if d.get(k)]

    corrected = (res.get("corrected_transcript") or "").strip() or whisper
    corrections = res.get("corrections") or []
    parts = [
        head,
        "## Summary\n\n" + (res.get("summary") or "").strip(),
        "## Action items\n\n" + bullets(res.get("actions")),
        "## Key details\n\n" + ("\n".join(detail_lines) if detail_lines else "- None"),
        "## Transcript (reviewed by Claude)\n\n"
        "_Clear mishearings corrected; [?] marks words that were unclear._\n\n" + corrected,
    ]
    if corrections:
        parts.append("## Corrections made\n\n" + bullets(corrections))
    parts.append("## Original Whisper transcript\n\n" + whisper)
    return "\n\n".join(parts) + "\n" + footer


def main() -> None:
    api_key = T.env("ANTHROPIC_API_KEY")
    if not api_key:
        print("ANTHROPIC_API_KEY not set - skipping Claude review.")
        return
    model = T.env("CLAUDE_MODEL", "claude-sonnet-5-5")
    limit = int(T.env("REVIEW_LIMIT", "500"))
    workers = int(T.env("REVIEW_WORKERS", "4"))
    g = T.Graph(T.env("AZURE_TENANT_ID", required=True), T.env("AZURE_CLIENT_ID", required=True),
                T.env("AZURE_CLIENT_SECRET", required=True))
    folder = T.Folder(g, T.env("SHAREPOINT_SITE", "bankssurveyors.sharepoint.com:/sites/BanksCharteredSurveyors"),
                      T.env("BASE_FOLDER", "Banks Chartered surveyors/Call Transcripts"))

    todo = []  # (relative path, text)
    for year in folder.list(""):
        if "folder" not in year or not re.fullmatch(r"\d{4}", year["name"]):
            continue
        for month in folder.list(year["name"]):
            if "folder" not in month:
                continue
            rel_dir = f"{year['name']}/{month['name']}"
            for item in folder.list(rel_dir):
                if T.NOTE_RE.match(item.get("name", "")):
                    text = folder.read_text(f"{rel_dir}/{item['name']}") or ""
                    if MARK not in text and "## Transcript" in text:
                        todo.append((f"{rel_dir}/{item['name']}", text))
    todo.sort(reverse=True)  # newest first
    todo = todo[:limit]
    print(f"{len(todo)} note(s) to review with {model}.", flush=True)

    days, failures = set(), 0

    def work(item):
        rel, text = item
        res = claude(api_key, model, text)
        folder.write_text(rel, build_note(text, res, model))
        return rel

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futs = {pool.submit(work, it): it[0] for it in todo}
        for f in as_completed(futs):
            rel = futs[f]
            try:
                f.result()
                days.add(dt.date.fromisoformat(T.NOTE_RE.match(rel.split("/")[-1]).group(1)))
                print(f"Reviewed {rel}", flush=True)
            except Exception as e:
                failures += 1
                print(f"FAILED {rel}: {e}", file=sys.stderr, flush=True)

    for d in sorted(days):
        T.rebuild_index(folder, d)
    print(f"Done. {len(todo) - failures} reviewed, {failures} failed.")
    if failures:
        sys.exit(1)


if __name__ == "__main__":
    main()
