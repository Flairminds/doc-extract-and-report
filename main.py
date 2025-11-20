import asyncio
import sys
import threading
import queue
import os
from pathlib import Path
from datetime import datetime
import hashlib
import re
from urllib.parse import urlparse, parse_qs
from crawl4ai import AsyncWebCrawler
from youtube_transcript_api import YouTubeTranscriptApi, TranscriptsDisabled, NoTranscriptFound, VideoUnavailable
import google.generativeai as genai
import PyPDF2
from docx import Document

if sys.platform.startswith("win"):
    asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

async def scrape(url: str) -> str:
    # Route: If YouTube, try transcript first; otherwise crawl
    if _is_youtube_url(url):
        vid = _extract_youtube_video_id(url)
        print(f"Extracted video ID: {vid}")
        if vid:
            try:
                return _fetch_youtube_transcript_text(vid)
            except Exception:
                # Fallback to crawling the page if transcript not available
                pass
    async with AsyncWebCrawler() as crawler:
        result = await crawler.arun(url)
        return result.markdown or ""

def run(url: str) -> str:
    try:
        loop = asyncio.get_running_loop()
    except RuntimeError:
        loop = None

    if loop and loop.is_running():
        # Run in a dedicated thread with its own event loop to avoid nested-loop issues
        q: "queue.Queue[tuple[bool, object]]" = queue.Queue()

        def worker():
            new_loop = asyncio.new_event_loop()
            asyncio.set_event_loop(new_loop)
            try:
                res = new_loop.run_until_complete(scrape(url))
                q.put((True, res))
            except Exception as e:
                q.put((False, e))
            finally:
                new_loop.close()

        t = threading.Thread(target=worker, daemon=True)
        t.start()
        ok, val = q.get()
        if ok:
            return val  # type: ignore[return-value]
        raise val  # type: ignore[misc]
    else:
        return asyncio.run(scrape(url))

def _safe_filename_from_url(url: str) -> str:
    parsed = urlparse(url)
    host = (parsed.netloc or "site")
    path = (parsed.path or "/").strip("/")
    raw_base = f"{host}_{path}" if path else host
    # Slugify: allow alnum, dash, underscore, dot; replace others with '_'
    chars = []
    for ch in raw_base:
        if ch.isalnum() or ch in "-_.":
            chars.append(ch)
        else:
            chars.append("_")
    base = "".join(chars).strip("._-") or "item"
    # Collapse consecutive underscores
    while "__" in base:
        base = base.replace("__", "_")
    digest = hashlib.sha1(url.encode("utf-8")).hexdigest()[:8]
    # Ensure max length 64 including suffix and extension
    suffix = f"_{digest}.txt"
    max_base_len = 64 - len(suffix)
    if max_base_len < 1:
        max_base_len = 1
    base = base[:max_base_len]
    return f"{base}{suffix}"

def _is_youtube_url(url: str) -> bool:
    parsed = urlparse(url)
    host = (parsed.netloc or "").lower()
    return any(h in host for h in ["youtube.com", "youtu.be"])

def _extract_youtube_video_id(url: str) -> str | None:
    parsed = urlparse(url)
    host = (parsed.netloc or "").lower()
    if "youtu.be" in host:
        # https://youtu.be/<id>
        vid = parsed.path.strip("/")
        return vid or None
    if "youtube.com" in host:
        # watch?v=ID
        qs = parse_qs(parsed.query)
        if "v" in qs and qs["v"]:
            return qs["v"][0]
        # shorts/ID or embed/ID
        parts = [p for p in parsed.path.split("/") if p]
        if len(parts) >= 2 and parts[0] in {"shorts", "embed", "live", "v"}:
            return parts[1]
    return None

def _fetch_youtube_transcript_text(video_id: str) -> str:
    """Fetches the transcript text using the modern list/fetch workflow."""
    
    preferred_langs = ["en", "en-US", "en-GB", "en-IN"]
    try:
        print(f"Video: {video_id}")
        # 1. Get the list of available transcripts
        ytt_api = YouTubeTranscriptApi()
        transcript_list = ytt_api.fetch(video_id)
        # transcript_list = YouTubeTranscriptApi.list(video_id=video_id)
        text = ""
        for snippet in transcript_list:
            text += "\n" + snippet.text
        
        header = f"YouTube Transcript (video_id={video_id})\n\n"
        return header + text.strip()
    
    except TranscriptsDisabled:
        return f"YouTube Transcript (video_id={video_id})\n\nTranscripts are disabled for this video."
    
    except (NoTranscriptFound, VideoUnavailable) as e:
        return f"YouTube Transcript (video_id={video_id})\n\nTranscript not found or video unavailable: {e}"
        
    except Exception as e:
        print(f"Failed to fetch transcript for video_id={video_id}: {e}")
        raise e

def _now_ts() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def _read_index(index_path: Path) -> list[tuple[str, str, str, str, str, str]]:
    entries: list[tuple[str, str, str, str, str, str]] = []
    if index_path.exists():
        for line in index_path.read_text(encoding="utf-8").splitlines():
            parts = line.split("\t")
            if len(parts) >= 6:
                entries.append((parts[0].strip(), parts[1].strip(), parts[2].strip(), parts[3].strip(), parts[4].strip(), parts[5].strip()))
            elif len(parts) == 5:
                entries.append((parts[0].strip(), parts[1].strip(), parts[2].strip(), parts[3].strip(), parts[4].strip(), ""))
            elif len(parts) == 4:
                entries.append((parts[0].strip(), parts[1].strip(), parts[2].strip(), parts[3].strip(), "", ""))
            elif len(parts) == 3:
                entries.append((parts[0].strip(), parts[1].strip(), parts[2].strip(), "", "", ""))
            elif len(parts) == 2:
                entries.append((parts[0].strip(), parts[1].strip(), "", "", "", ""))
    return entries

def _write_index(index_path: Path, entries: list[tuple[str, str, str, str, str, str]]) -> None:
    with index_path.open("w", encoding="utf-8") as f:
        for url, fname, ts, user_id, uploaded_flag, title in entries:
            ts_out = ts or _now_ts()
            f.write(f"{url}\t{fname}\t{ts_out}\t{user_id}\t{uploaded_flag}\t{title}\n")

def _remove_existing(url: str, out_dir: str, user_id: str = "") -> list[Path]:
    # Remove files and index entries for this url in given directory
    out_path = Path(out_dir)
    index_path = out_path / "index.txt"
    removed: list[Path] = []
    entries = _read_index(index_path)
    if not entries:
        return removed
    kept: list[tuple[str, str, str, str, str, str]] = []
    for u, fname, ts, uid, upl, title in entries:
        if u == url and (not user_id or uid == user_id):
            fp = out_path / fname
            if fp.exists():
                try:
                    fp.unlink()
                    removed.append(fp)
                except Exception:
                    pass
        else:
            kept.append((u, fname, ts, uid, upl, title))
    _write_index(index_path, kept)
    return removed

def save_extraction(url: str, text: str, out_dir: str = "extracted_data", replace: bool = False, user_id: str = "", uploaded_flag: bool = False, title: str = "") -> Path:
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    index_path = out_path / "index.txt"
    if replace:
        _remove_existing(url, out_dir, user_id=user_id)
    filename = _safe_filename_from_url(url)
    file_path = out_path / filename
    file_path.write_text(text or "", encoding="utf-8")
    ts = _now_ts()
    entries = _read_index(index_path)
    entries.append((url, filename, ts, user_id, "uploaded" if uploaded_flag else "", title or ""))
    _write_index(index_path, entries)
    return file_path

def extract_report_name(summary_text: str) -> str:
    """Extract a 'Report Name' from the summary text. Supports variants like 'Report Name: ...' or '**Report Name:** ...' at line start."""
    if not summary_text:
        return ""
    pattern = re.compile(r"(?im)^\s*(?:\*\*|__)?\s*report\s*name\s*:?\s*(.+?)\s*$")
    for line in summary_text.splitlines():
        m = pattern.match(line)
        if m:
            name = m.group(1).strip().strip("*_").strip()
            return name[:200]
    return ""

def set_extracted_title(url: str, title: str, user_id: str, out_dir: str = "extracted_data") -> bool:
    """Persist a human-friendly title for an extracted URL into the 6th column of index.txt."""
    if not title:
        return False
    out_path = Path(out_dir)
    index_path = out_path / "index.txt"
    entries = _read_index(index_path)
    if not entries:
        return False
    changed = False
    new_entries: list[tuple[str, str, str, str, str, str]] = []
    for u, fname, ts, uid, upl, t in entries:
        if u == url and (not user_id or uid == user_id):
            t = title
            changed = True
        new_entries.append((u, fname, ts, uid, upl, t))
    if changed:
        _write_index(index_path, new_entries)
    return changed

def backfill_youtube_titles(index_dir: str = "extracted_data", user_id: str | None = None) -> int:
    """Populate missing YouTube titles in the extracted_data index. Returns count updated."""
    out_path = Path(index_dir)
    index_path = out_path / "index.txt"
    entries = _read_index(index_path)
    if not entries:
        return 0
    updated = 0
    new_entries: list[tuple[str, str, str, str, str, str]] = []
    for url, fname, ts, uid, upl, title in entries:
        if (not user_id or uid == user_id) and _is_youtube_url(url) and not (title or "").strip():
            fetched = _fetch_page_title_sync(url)
            if fetched:
                title = fetched
                updated += 1
        new_entries.append((url, fname, ts, uid, upl, title or ""))
    if updated:
        _write_index(index_path, new_entries)
    return updated

def save_uploaded_file_bytes(file_name: str, data: bytes, user_id: str, out_dir: str = "uploaded_files") -> Path:
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    file_path = out_path / file_name
    file_path.write_bytes(data)
    # index: filename \t user_id \t timestamp
    idx = out_path / "index.txt"
    ts = _now_ts()
    with idx.open("a", encoding="utf-8") as f:
        f.write(f"{file_name}\t{user_id}\t{ts}\n")
    return file_path

def extract_text_from_path(path: Path) -> str:
    suffix = path.suffix.lower()
    try:
        if suffix in [".txt", ".md"]:
            return path.read_text(encoding="utf-8", errors="ignore")
        if suffix == ".pdf":
            text_parts = []
            with path.open("rb") as f:
                reader = PyPDF2.PdfReader(f)
                for page in reader.pages:
                    try:
                        text_parts.append(page.extract_text() or "")
                    except Exception:
                        continue
            return "\n".join(text_parts).strip()
        if suffix in [".docx"]:
            doc = Document(str(path))
            return "\n".join(p.text for p in doc.paragraphs)
        # Fallback: binary read decode
        return path.read_text(encoding="utf-8", errors="ignore")
    except Exception as e:
        return f"Failed to read file: {e}"

def process_uploaded_file(file_path: Path, user_id: str, prompt: str | None = None) -> tuple[Path, Path | None]:
    # Use a pseudo-URL key so history UI can list it: prefix with file://
    url_key = f"file://{file_path.name}"
    text = extract_text_from_path(file_path)
    saved_raw = save_extraction(url_key, text, user_id=user_id, uploaded_flag=True, replace=True)
    # Summarize
    try:
        summary = summarize_with_gemini(text, prompt=prompt)
        saved_sum = save_processed_summary(url_key, summary, user_id=user_id, replace=True)
        # Derive title from summary and persist
        try:
            rep_name = extract_report_name(summary)
            if rep_name:
                set_extracted_title(url_key, rep_name, user_id=user_id)
        except Exception:
            pass
    except Exception:
        saved_sum = None
    return saved_raw, saved_sum

def get_default_reporting_prompt() -> str:
    return (
        "Create a comprehensive, executive-ready report that synthesizes the selected processed summaries. "
        "Identify overlaps/contradictions, group by themes, list key risks/mitigations, notable figures/dates, and action items."
    )

def generate_comprehensive_report(url_to_text: list[tuple[str, str]], prompt: str | None = None) -> str:
    # Build a combined document with clear section boundaries
    parts: list[str] = []
    for url, text in url_to_text:
        if not text.strip():
            continue
        parts.append(f"## Source: {url}\n\n{text.strip()}\n")
    combined = "\n\n---\n\n".join(parts)
    if not combined:
        return ""
    # Default report-building prompt (used if UI didn't provide one)
    base_prompt = (
        "Create a comprehensive, executive-ready report that synthesizes the selected processed summaries. "
        "Identify overlaps/contradictions, group by themes, list key risks/mitigations, notable figures/dates, and action items."
    )
    docs_text = "The report must identify and use proper, reliable sources of data and information. Crucially, the report must include in-text citations using numerical format [1], [2], [3], etc., for every piece of information that is not common knowledge. Conclude the report with a **References** section listing all sources in full detail (e.g., using a simplified APA or MLA style, including author, title, publication/website, and date).\n\nDocuments (each section is one source):\n\n" + combined
    # Use UI prompt (if provided) as the model prompt, and pass documents as text
    return summarize_with_gemini(docs_text, prompt=(prompt or base_prompt))

def _safe_report_filename(sources: list[str]) -> str:
    # Build a meaningful slug from up to two sources
    def _slug_from_source(src: str) -> str:
        try:
            if src.startswith("file://"):
                nm = src[len("file://"):]
                nm = Path(nm).stem
            else:
                p = urlparse(src)
                nm = p.netloc or p.path.strip("/").split("/")[-1] or "report"
            # slugify: keep alnum, dash, underscore, dot
            out = []
            for ch in nm:
                out.append(ch if (ch.isalnum() or ch in "-_.") else "_")
            s = "".join(out).strip("._-")
            while "__" in s:
                s = s.replace("__", "_")
            return s or "report"
        except Exception:
            return "report"

    labels = []
    for s in sources[:2]:
        labels.append(_slug_from_source(s))
    base = "+".join([l for l in labels if l]) or "report"
    seed = ("|".join(sorted(sources)) if sources else "").encode("utf-8")
    digest = hashlib.sha1(seed).hexdigest()[:8]
    date_prefix = datetime.now().strftime("%Y%m%d")
    name = f"{date_prefix}_{base}_{digest}.txt"
    return name[:64]

def save_generated_report(report_text: str, user_id: str, sources: list[str], out_dir: str = "generated_reports") -> Path:
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    index_path = out_path / "index.txt"
    filename = _safe_report_filename(sources)
    file_path = out_path / filename
    file_path.write_text(report_text or "", encoding="utf-8")
    ts = _now_ts()
    sources_csv = ",".join(sources or [])
    # Append TSV: report_filename \t user_id \t sources_csv \t timestamp
    with index_path.open("a", encoding="utf-8") as f:
        f.write(f"{filename}\t{user_id}\t{sources_csv}\t{ts}\n")
    return file_path

def summarize_with_gemini(text: str, prompt: str | None = None) -> str:
    api_key = os.getenv("GOOGLE_API_KEY", "AIzaSyB-6eyznxRAO0tlXR-fzlj7tfRPzqdfm2Y").strip()
    if not api_key:
        raise RuntimeError("GOOGLE_API_KEY not set")
    genai.configure(api_key=api_key)
    choices = [
        "gemini-2.5-flash",
        "gemini-2.0-flash",
        "gemini-2.5-flash-lite",
        "gemini-1.5-flash",
        "gemini-1.5-pro",
    ]
    base_prompt = (
        "Act as a financial data extraction engine. Analyze the following text and generate a structured list of key data points for use by financial analysts and advisors. The output must be in concise bullet-point format. Specifically extract, categorize, and label the following:"
        "Report Name: logical name for the set of data."
        "Financial Figures: Key metrics, including Revenue, Net Income, EPS (reported and consensus), operating margins, CAPEX, cash on hand, and debt levels."
        "Strategic Decisions: Mergers, Acquisitions, Divestitures, Share Repurchases, changes in Dividend policy, or significant R&D initiatives."
        "Guidance & Outlook: Future projections, forecasts, and revisions to previous guidance."
        "Key Names/Dates/Events: Executive appointments/departures, crucial dates (e.g., product launch, earnings call), and significant regulatory events."
        "Market Sentiment: Any direct quotes or language indicating market outlook or operational risk factors."
    )
    full_prompt = (prompt or base_prompt) + "\n\nContent:\n" + text
    last_err: Exception | None = None
    for name in choices:
        try:
            model = genai.GenerativeModel(name)
            resp = model.generate_content(full_prompt)
            if hasattr(resp, "text") and resp.text:
                return resp.text
            if hasattr(resp, "candidates") and resp.candidates:
                parts = []
                for c in resp.candidates:
                    ct = getattr(c, "content", None)
                    if ct and getattr(ct, "parts", None):
                        for p in ct.parts:
                            val = getattr(p, "text", None) or str(p)
                            parts.append(val)
                if parts:
                    return "\n".join(parts)
        except Exception as e:
            last_err = e
            continue
    if last_err:
        raise last_err
    return ""

def get_default_summary_prompt() -> str:
    return (
        "Act as a financial data extraction engine. Analyze the following text and generate a structured list of key data points for use by financial analysts and advisors. The output must be in concise bullet-point format. Specifically extract, categorize, and label the following:"
        "Report Name: logical name for the set of data."
        "Financial Figures: Key metrics, including Revenue, Net Income, EPS (reported and consensus), operating margins, CAPEX, cash on hand, and debt levels."
        "Strategic Decisions: Mergers, Acquisitions, Divestitures, Share Repurchases, changes in Dividend policy, or significant R&D initiatives."
        "Guidance & Outlook: Future projections, forecasts, and revisions to previous guidance."
        "Key Names/Dates/Events: Executive appointments/departures, crucial dates (e.g., product launch, earnings call), and significant regulatory events."
        "Market Sentiment: Any direct quotes or language indicating market outlook or operational risk factors."
    )

# Prompt files and helpers
PROMPT_SUM_FILE = Path("summarization_prompt.txt")
PROMPT_REP_FILE = Path("reporting_prompt.txt")

def _ensure_prompt_files() -> None:
    try:
        if not PROMPT_SUM_FILE.exists():
            PROMPT_SUM_FILE.write_text(get_default_summary_prompt(), encoding="utf-8")
        if not PROMPT_REP_FILE.exists():
            PROMPT_REP_FILE.write_text(
                "Create a comprehensive, executive-ready report that synthesizes the selected processed summaries. "
                "Identify overlaps/contradictions, group by themes, list key risks/mitigations, notable figures/dates, and action items.",
                encoding="utf-8",
            )
    except Exception:
        pass

def get_summarization_prompt() -> str:
    _ensure_prompt_files()
    try:
        return PROMPT_SUM_FILE.read_text(encoding="utf-8")
    except Exception:
        return get_default_summary_prompt()

def set_summarization_prompt(text: str) -> None:
    try:
        PROMPT_SUM_FILE.write_text(text or "", encoding="utf-8")
    except Exception:
        pass

def get_default_reporting_prompt() -> str:
    return (
        "Create a comprehensive, executive-ready report that synthesizes the selected processed summaries. "
        "Identify overlaps/contradictions, group by themes, list key risks/mitigations, notable figures/dates, and action items."
    )

def get_reporting_prompt() -> str:
    _ensure_prompt_files()
    try:
        return PROMPT_REP_FILE.read_text(encoding="utf-8")
    except Exception:
        return get_default_reporting_prompt()

def set_reporting_prompt(text: str) -> None:
    try:
        PROMPT_REP_FILE.write_text(text or "", encoding="utf-8")
    except Exception:
        pass

def save_processed_summary(url: str, summary: str, out_dir: str = "processed_data", replace: bool = False, user_id: str = "") -> Path:
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    index_path = out_path / "index.txt"
    if replace:
        _remove_existing(url, out_dir, user_id=user_id)
    filename = _safe_filename_from_url(url)
    file_path = out_path / filename
    file_path.write_text(summary or "", encoding="utf-8")
    ts = _now_ts()
    entries = _read_index(index_path)
    # processed_data index now written via 6-column writer; leave title blank
    entries.append((url, filename, ts, user_id, "", ""))
    _write_index(index_path, entries)
    return file_path

async def main():
    url = "https://www.google.com"
    md = await scrape(url)
    print(md[:1000])  # Print first 1000 chars
    saved = save_extraction(url, md)
    print(f"Saved to: {saved}")
    try:
        summary = summarize_with_gemini(md)
        saved_sum = save_processed_summary(url, summary)
        print(f"Summary saved to: {saved_sum}")
    except Exception as e:
        print(f"Summarization failed: {e}")

if __name__ == "__main__":
    asyncio.run(main())