#!/usr/bin/env python3
"""
RaDUO, the Radio ASR Dataset Builder (radio_dataset.py).

Records live radio, your own voice or audio files, has one or several
speech-to-text models transcribe every clip, repairs empty and cut-off
transcripts, and keeps an Excel workbook and training files up to date. The
dataset can then be used to fine-tune or build a speech model.

Each row carries the transcript plus the station's region, country, language
and programme category, and per-clip audio features.

A verified 36-station roster is built in, so this file runs on its own. The
`training` folder next to it is only needed by `prepare` and `train`.

Quick start
-----------
  python radio_dataset.py                  # open the window
  python radio_dataset.py guide            # full usage guide
  python radio_dataset.py probe            # are the streams alive?
  python radio_dataset.py collect --hours 10
  python radio_dataset.py record           # your own voice
  python radio_dataset.py stats

Commands
--------
  gui probe collect record import multi retry cleanup purge adopt keys
  crosscheck export stats prepare train use-model discover merge init-config
  guide about

Layout
------
  source/stations.json    station roster (optional, edit to taste)
  source/models.json      speech-to-text models and language routes
  source/key_usage.json   per-key allowance and usage, by digest (no secrets)
  dataset/                the single output folder
    audio/<station>/*.wav 16 kHz mono clips
    metadata.jsonl        SOURCE OF TRUTH, one JSON object per clip
    dataset.xlsx          Excel workbook (incl. a class-balance sheet)
    dataset_readable.csv  human-readable CSV
    manifest.csv          full flat CSV
    metadata.csv          HuggingFace `audiofolder` training file
    word_timings/*.json   normalized word/start/end timing sidecars
    transcripts.csv       every model's answer, when several were asked
    training/<stt|tts>/   training folders made by `prepare`
    removed_rows.jsonl    rows dropped by `purge`, kept for review

Supported speech-to-text services: OpenAI-compatible Qwen/Whisper-style
gateways, OpenRouter, Telnyx, ElevenLabs Scribe, RevoLab Aisyah, Deepgram and
Inworld. Word timings are retained whenever a provider returns them. For
OpenAI-compatible endpoints, `--word-timestamps auto` requests verbose word
timestamps and safely retries without the optional fields when unsupported.
Qwen3-ASR itself transcribes; standard Qwen word alignment uses the separate
Qwen3-ForcedAligner model, so the serving gateway must expose that capability.

Note: complying with each broadcaster's terms of use and with local copyright
law when storing recordings is your responsibility. See DISCLAIMER.md, TERMS.md
and PRIVACY.md.
"""

from __future__ import annotations

import argparse
import array
import base64
import codecs
import csv
import hashlib
import importlib.util
import json
import math
import os
import platform
import queue
import random
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import textwrap
import threading
import time
import types
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import wave
import zipfile
import copy
from collections import deque
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    import requests
except ImportError:  # pragma: no cover
    sys.exit("Missing dependency: pip install requests")

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    openpyxl = None


# --------------------------------------------------------------------------
# audio / capture constants
# --------------------------------------------------------------------------
SAMPLE_RATE = 16_000
SAMPLE_WIDTH = 2                       # s16le
CHANNELS = 1
BYTES_PER_SEC = SAMPLE_RATE * SAMPLE_WIDTH * CHANNELS
READ_SLICE = BYTES_PER_SEC             # ~1 s per read, so Ctrl+C stays snappy

# Without this, a windowed build (RaDUO.exe, pythonw) flashes one console
# window per ffmpeg process, and hands ffmpeg an invalid stdin handle.
HIDDEN = {"stdin": subprocess.DEVNULL}
if sys.platform.startswith("win"):
    HIDDEN["creationflags"] = subprocess.CREATE_NO_WINDOW

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

# Configure an OpenAI-compatible gateway with RADUO_STT_API or --api.
# Keeping this unset avoids embedding a project-specific endpoint in the code.
DEFAULT_API = os.environ.get("RADUO_STT_API", "").strip()
DEFAULT_MODEL = "qwen3-asr"
LOCAL_ENDPOINT = "this computer"          # the address of the free local model

# (weight, min_seconds, max_seconds) -- random segment-length distribution
DEFAULT_LENGTH_BUCKETS = [
    (0.40, 18, 24),      # "around 20 s"
    (0.35, 27, 34),      # "around 30 s"
    (0.25, 35, 180),     # long tail, up to 3 min
]

APP_SHORT_NAME = "RaDUO"
APP_NAME = "Radio ASR Dataset Builder"
APP_VERSION = "V6.8"
APP_AUTHOR = "KHOO LAY YANG"
APP_WEBSITE = "www.dkly.net"
APP_CREDIT = (
    f"{APP_NAME} {APP_VERSION} - made by {APP_AUTHOR} - {APP_WEBSITE}"
)

LEGAL_FILES = {"Disclaimer": "DISCLAIMER.md", "Terms of use": "TERMS.md",
               "Privacy": "PRIVACY.md"}


def resource_path(name: str) -> Path:
    """A file that ships with RaDUO, also inside the packaged program."""
    return Path(getattr(sys, "_MEIPASS",
                        Path(__file__).resolve().parent)) / name


def legal_text(name: str) -> str:
    """One of the legal documents, with each paragraph on a single line."""
    try:
        raw = resource_path(LEGAL_FILES[name]).read_text(encoding="utf-8")
    except OSError:
        return DISCLAIMER             # only the .py file was copied
    lines = []
    for line in raw.splitlines():
        joins = (lines and lines[-1] and not lines[-1].startswith("#")
                 and line.strip() and not re.match(r"\s*([-*#|>]|\d+\.) ?", line))
        if joins:
            lines[-1] += " " + line.strip()
        else:
            lines.append(line.rstrip())
    return "\n".join(lines)


def user_data_dir() -> Path:
    """Where downloads are kept, so that they survive a new RaDUO version."""
    if os.environ.get("RADUO_HOME"):
        return Path(os.environ["RADUO_HOME"])
    if sys.platform.startswith("win"):
        return Path(os.environ.get("LOCALAPPDATA")
                    or Path.home() / "AppData/Local") / "RaDUO"
    if sys.platform == "darwin":
        return Path.home() / "Library/Application Support/RaDUO"
    return Path(os.environ.get("XDG_DATA_HOME")
                or Path.home() / ".local/share") / "raduo"


def find_ffmpeg(name: str = "ffmpeg") -> str:
    """Path of ffmpeg, or ''. Looks next to the program before giving up."""
    found = shutil.which(name)
    if found:
        return found
    if Path(name).is_file():
        return str(name)
    if name not in ("ffmpeg", "ffmpeg.exe"):
        return ""                     # an explicit --ffmpeg that is not there
    exe = "ffmpeg.exe" if sys.platform.startswith("win") else "ffmpeg"
    home = Path(sys.executable if getattr(sys, "frozen", False)
                else __file__).resolve().parent
    places = [home / exe, home / "ffmpeg" / exe, home / "ffmpeg" / "bin" / exe,
              user_data_dir() / "ffmpeg" / exe]
    if sys.platform.startswith("win"):
        # winget changes PATH only for programs started afterwards
        winget = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/WinGet"
        places.append(winget / "Links" / exe)
        places.extend(winget.glob(f"Packages/Gyan.FFmpeg*/*/bin/{exe}"))
    else:
        places += [Path("/opt/homebrew/bin") / exe, Path("/usr/local/bin") / exe]
    return next((str(p) for p in places if p.is_file()), "")


DISCLAIMER = f"""\
{APP_NAME} {APP_VERSION}, made by {APP_AUTHOR}, {APP_WEBSITE}

For learning and research. Provided as is, without warranty.

- Radio programmes and their transcripts usually belong to someone else. You
  need the right to record, keep, share and train on the audio you use.
- Stations come from public addresses and radio-browser.info. They are not
  partners of this project. Use a reasonable number of connections.
- Transcripts contain mistakes. Check them before you rely on them.
- Tell people before you record them. Only build a synthetic voice of
  yourself, or of an adult who has clearly agreed to it.
- Audio is sent only to the speech-to-text services you choose. This program
  has no analytics and no server of its own.

The full Disclaimer, Terms of Use and Privacy Policy are in DISCLAIMER.md,
TERMS.md and PRIVACY.md, and on the "About and terms" page of the program.
"""

DEFAULT_SOURCE_DIR = "source"                    # station lists live here
DEFAULT_CONFIG = "source/stations.json"
DEFAULT_OUTDIR = "dataset"                       # the dataset lives here

_print_lock = threading.Lock()

# --- console verbosity ----------------------------------------------------
LOG_LEVELS = {"quiet": 0, "normal": 1, "verbose": 2, "debug": 3}
_log_level = 1
_log_sinks = []          # extra consumers, e.g. the GUI log pane


def set_log_level(name: str) -> None:
    global _log_level
    _log_level = LOG_LEVELS.get(name, 1)


def add_log_sink(fn) -> None:
    _log_sinks.append(fn)


def log(msg: str, level: int = 1) -> None:
    """level 0 always prints, 1 = normal, 2 = verbose, 3 = debug."""
    if level > _log_level:
        return
    stamp = datetime.now().strftime("%H:%M:%S")
    line = f"[{stamp}] {msg}"
    with _print_lock:
        try:
            print(line, flush=True)
        except (OSError, ValueError):
            pass                      # no console (pythonw / detached GUI)
    for sink in list(_log_sinks):
        try:
            sink(line)
        except Exception:                                  # noqa: BLE001
            pass


def parse_seconds_spec(spec) -> tuple:
    """'6' -> (6,6);  '4-10' or '4:10' or '4,10' -> (4,10). Random per use."""
    if isinstance(spec, (int, float)):
        return float(spec), float(spec)
    text = str(spec).strip()
    m = re.match(r"^\s*([0-9.]+)\s*(?:-|:|,|\.\.|to)\s*([0-9.]+)\s*$", text)
    if m:
        lo, hi = float(m.group(1)), float(m.group(2))
        return (lo, hi) if lo <= hi else (hi, lo)
    try:
        v = float(text)
    except ValueError:
        raise argparse.ArgumentTypeError(
            f"expected a number or MIN-MAX range, got '{spec}'")
    return v, v


def pick_seconds(bounds: tuple) -> float:
    lo, hi = bounds
    return round(random.uniform(lo, hi), 2) if hi > lo else float(lo)


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


def slugify(text: str, fallback: str = "station") -> str:
    """ASCII-safe id usable as a folder name."""
    text = unicodedata.normalize("NFKD", text)
    text = text.encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^A-Za-z0-9]+", "_", text).strip("_").lower()
    return text or fallback


def fmt_hms(seconds: float) -> str:
    seconds = int(seconds)
    return f"{seconds // 3600:d}h{(seconds % 3600) // 60:02d}m{seconds % 60:02d}s"


def fmt_time(seconds: float) -> str:
    """A length of time the way people say it: 12 s, 5 min, 3 h 20 min."""
    seconds = int(seconds)
    if seconds < 60:
        return f"{seconds} s"
    if seconds < 600 and seconds % 60:
        return f"{seconds // 60} min {seconds % 60} s"
    if seconds < 3600:
        return f"{seconds // 60} min"
    minutes = seconds % 3600 // 60
    return f"{seconds // 3600:,} h" + (f" {minutes} min" if minutes else "")


# --------------------------------------------------------------------------
# audio feature extraction (audioop was removed in Python 3.13)
# --------------------------------------------------------------------------
def analyze_pcm(pcm: bytes) -> dict:
    """Cheap per-clip audio features used for filtering the dataset."""
    usable = len(pcm) // SAMPLE_WIDTH * SAMPLE_WIDTH
    if usable < SAMPLE_WIDTH:
        return {"rms": 0, "peak": 0, "dbfs": -120.0,
                "voiced_ratio": 0.0, "clipping_ratio": 0.0}
    samples = array.array("h")
    samples.frombytes(pcm[:usable])
    if sys.byteorder != "little":
        samples.byteswap()

    # global level: subsample long clips, we only need an estimate
    stride = max(1, len(samples) // 240_000)
    view = samples[::stride] if stride > 1 else samples
    total = 0
    for s in view:
        total += s * s
    rms = int((total / len(view)) ** 0.5)
    peak = max(max(view), -min(view))
    dbfs = round(20 * math.log10(rms / 32768.0), 2) if rms > 0 else -120.0

    # frame-level activity: fraction of 25 ms frames above an adaptive floor
    frame = int(SAMPLE_RATE * 0.025)
    n_frames = len(samples) // frame
    voiced = 0
    if n_frames:
        floor = max(90, rms * 0.30)
        fstride = 4                        # subsample inside each frame
        for i in range(n_frames):
            seg = samples[i * frame:(i + 1) * frame:fstride]
            acc = 0
            for s in seg:
                acc += s * s
            if (acc / len(seg)) ** 0.5 > floor:
                voiced += 1

    clipped = sum(1 for s in view if s > 32000 or s < -32000)
    return {
        "rms": rms,
        "peak": peak,
        "dbfs": dbfs,
        "voiced_ratio": round(voiced / n_frames, 4) if n_frames else 0.0,
        "clipping_ratio": round(clipped / len(view), 5),
    }


# --------------------------------------------------------------------------
# config
# --------------------------------------------------------------------------
@dataclass
class Station:
    id: str
    name: str
    url: str
    language: str = "unknown"
    expected_langs: list = field(default_factory=list)
    region: str = "unknown"            # e.g. "Southeast Asia"
    country: str = "unknown"           # e.g. "Singapore"
    country_code: str = ""             # e.g. "SG"
    city: str = ""
    category: str = "unknown"          # news / talk / music / mixed / religious
    enabled: bool = True
    notes: str = ""

    @classmethod
    def from_dict(cls, d: dict, index: int) -> "Station":
        name = d.get("name") or d.get("id") or f"station{index}"
        sid = d.get("id") or slugify(name, f"station{index}")
        url = d.get("url") or d.get("url_resolved") or ""
        if not url:
            raise ValueError(f"station '{name}' has no 'url'")
        return cls(
            id=slugify(sid, f"station{index}"),
            name=name,
            url=url,
            language=(d.get("language") or "unknown").lower(),
            expected_langs=[s.lower() for s in d.get("expected_langs", [])],
            region=d.get("region") or "unknown",
            country=d.get("country") or "unknown",
            country_code=(d.get("country_code") or "").upper(),
            city=d.get("city") or "",
            category=(d.get("category") or "unknown").lower(),
            enabled=bool(d.get("enabled", True)),
            notes=d.get("notes", ""),
        )

    def meta(self) -> dict:
        return {
            "station_id": self.id,
            "station_name": self.name,
            "station_url": self.url,
            "region": self.region,
            "country": self.country,
            "country_code": self.country_code,
            "city": self.city,
            "category": self.category,
            "station_language": self.language,
        }


# --------------------------------------------------------------------------
# built-in station roster
#
# Every URL here was verified with `probe` (36/36 reachable). Live stream URLs
# rot over time: re-run `probe` before a long collection and use `discover`
# to find replacements. `init-config` writes this list to stations.json so you
# can edit it; if that file exists it takes precedence over this table.
# --------------------------------------------------------------------------
LANG_EXPECT = {
    "english": ["en"],
    "mandarin": ["zh", "cmn", "nan"],
    "cantonese": ["yue", "zh"],
    "malay": ["ms", "id"],
    "indonesian": ["id", "ms"],
    "tamil": ["ta"],
}

# id, name, url, language, region, country, cc, city, category, notes
BUILTIN_STATIONS = [
    ("938now_sg_en", "938NOW",
     "https://22893.live.streamtheworld.com/938NOW_PREM.aac",
     "english", "Southeast Asia", "Singapore", "SG", "Singapore", "news",
     "Mediacorp news/talk, Singapore-accented English"),
    ("class95_sg_en", "CLASS 95",
     "https://22393.live.streamtheworld.com/CLASS95_PREM.aac",
     "english", "Southeast Asia", "Singapore", "SG", "Singapore", "music",
     "Mediacorp adult contemporary; speech mainly in DJ segments"),
    ("gold905_sg_en", "GOLD 90.5",
     "https://playerservices.streamtheworld.com/api/livestream-redirect/GOLD905_PREM.aac",
     "english", "Southeast Asia", "Singapore", "SG", "Singapore", "music",
     "Mediacorp oldies, heavy DJ talk"),
    ("yes933_sg_zh", "YES 93.3",
     "https://playerservices.streamtheworld.com/api/livestream-redirect/YES933_PREM.aac",
     "mandarin", "Southeast Asia", "Singapore", "SG", "Singapore", "music",
     "Mediacorp Mandarin CHR; Singapore Mandarin DJ speech"),
    ("warna942_sg_ms", "WARNA 94.2",
     "https://playerservices.streamtheworld.com/api/livestream-redirect/WARNA942FM_PREM.aac",
     "malay", "Southeast Asia", "Singapore", "SG", "Singapore", "mixed",
     "Mediacorp Malay talk/music"),

    ("traxx_fm_my_en", "TraXX FM",
     "https://28103.live.streamtheworld.com/TRAXX_FMAAC/HLS/playlist.m3u8?id=32959",
     "english", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "RTM English, Malaysian-accented"),
    ("ai_fm_my_zh", "AI FM",
     "https://22283.live.streamtheworld.com/AI_FMAAC/HLS/playlist.m3u8?id=32961",
     "mandarin", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "RTM Chinese; Malaysian Mandarin, some dialect segments"),
    ("988_fm_my_zh", "988 FM",
     "https://22253.live.streamtheworld.com/988_FMAAC.aac",
     "mandarin", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "Mandarin with Cantonese/Hokkien code-switching"),
    ("eightwuxian_my_zh", "Eight WuXian (8FM)",
     "https://n06-us.rcs.revma.com/qp0xrd9mtd3vv/hls.m3u8",
     "mandarin", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "Mandarin/English/Cantonese mix - good code-switching material"),
    ("nasional_fm_my_ms", "Nasional FM",
     "https://22273.live.streamtheworld.com/NASIONAL_FMAAC/HLS/playlist.m3u8?id=32958",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "talk",
     "RTM national Malay talk; high speech ratio"),
    ("klasik_fm_my_ms", "Klasik FM",
     "http://playerservices.streamtheworld.com/api/livestream-redirect/RADIO_KLASIK.mp3",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "music",
     "RTM classic Malay music"),
    ("kelantan_fm_my_ms", "Kelantan FM",
     "https://playerservices.streamtheworld.com/api/livestream-redirect/KELANTAN_FMAAC.aac",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kota Bharu", "mixed",
     "RTM state station; Kelantanese Malay dialect"),
    ("asyik_fm_my_ms", "Asyik FM",
     "http://playerservices.streamtheworld.com/api/livestream-redirect/ASYIK_FM.mp3",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "RTM rural/Orang Asli programming; distinctive dialects"),
    ("kl_fm_my_ms", "KL FM",
     "https://22273.live.streamtheworld.com/KL_FMAAC/HLS/playlist.m3u8?id=32975",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "RTM Kuala Lumpur city station"),
    ("mutiara_fm_my_ms", "Mutiara FM",
     "https://28093.live.streamtheworld.com/MUTIARA_FMAAC/HLS/playlist.m3u8?id=32976",
     "malay", "Southeast Asia", "Malaysia", "MY", "Penang", "mixed",
     "RTM Penang; northern Malay dialect"),
    ("perlis_fm_my_ms", "Perlis FM",
     "https://28093.live.streamtheworld.com/PERLIS_FMAAC/HLS/playlist.m3u8?id=32977",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kangar", "mixed",
     "RTM Perlis; northern Malay dialect"),
    ("sabah_fm_my_ms", "Sabah FM",
     "https://28103.live.streamtheworld.com/SABAH_FMAAC/HLS/playlist.m3u8?id=32990",
     "malay", "Southeast Asia", "Malaysia", "MY", "Kota Kinabalu", "mixed",
     "RTM Sabah; East Malaysian accent"),
    ("minnal_fm_my_ta", "Minnal FM",
     "https://playerservices.streamtheworld.com/api/livestream-redirect/MINNAL_FMAAC.aac",
     "tamil", "Southeast Asia", "Malaysia", "MY", "Kuala Lumpur", "mixed",
     "RTM Tamil service"),

    ("rri_pro3_id", "RRI Pro 3 KBRN",
     "https://stream-node0.rri.co.id/streaming/14/9014/kbrn.mp3",
     "indonesian", "Southeast Asia", "Indonesia", "ID", "Jakarta", "news",
     "RRI national news network; very high speech ratio"),
    ("genfm_jakarta_id", "Gen 98.7 FM Jakarta",
     "http://103.246.184.62:1935/noice_genfm/genfm/chunklist_w279187457.m3u8",
     "indonesian", "Southeast Asia", "Indonesia", "ID", "Jakarta", "mixed",
     "HLS chunklist URL may need refreshing over time"),
    ("jak101_fm_id", "Jak 101 FM",
     "http://103.246.184.62:1935/noice_jakfm/jakfm/chunklist_w1246572933.m3u8",
     "indonesian", "Southeast Asia", "Indonesia", "ID", "Jakarta", "mixed",
     "HLS chunklist URL may need refreshing over time"),
    ("mustang_fm_id", "Mustang 88.0 FM Jakarta",
     "http://103.246.184.62:1935/noice_mustangfm/mustangfm/chunklist.m3u8",
     "indonesian", "Southeast Asia", "Indonesia", "ID", "Jakarta", "mixed",
     "Jakarta talk/music"),

    ("rthk_radio1_hk_yue", "RTHK Radio 1",
     "https://rthkaudio1-lh.akamaihd.net/i/radio1_1@355864/index_56_a-p.m3u8",
     "cantonese", "Greater China", "Hong Kong", "HK", "Hong Kong", "news",
     "News/current affairs; cleanest Cantonese speech source here"),
    ("rthk_radio2_hk_yue", "RTHK Radio 2",
     "https://rthkaudio2-lh.akamaihd.net/i/radio2_1@355865/index_56_a-p.m3u8",
     "cantonese", "Greater China", "Hong Kong", "HK", "Hong Kong", "mixed",
     "Cantonese talk + Cantopop"),
    ("rthk_radio5_hk_yue", "RTHK Radio 5",
     "https://rthkaudio5-lh.akamaihd.net/i/radio5_1@355868/index_56_a-p.m3u8",
     "cantonese", "Greater China", "Hong Kong", "HK", "Hong Kong", "talk",
     "Talk-heavy, clearly enunciated Cantonese"),
    ("rthk_radio3_hk_en", "RTHK Radio 3",
     "https://rthkaudio3-lh.akamaihd.net/i/radio3_1@355866/index_56_a-p.m3u8",
     "english", "Greater China", "Hong Kong", "HK", "Hong Kong", "talk",
     "Hong Kong English talk; mixed native/HK accents"),

    ("taipei_radio_tw_zh", "Taipei Radio",
     "https://stream.ginnet.cloud/live0130lo-yfyo/_definst_/fm/playlist.m3u8",
     "mandarin", "Greater China", "Taiwan", "TW", "Taipei", "talk",
     "Taiwanese Mandarin, some Hokkien segments"),
    ("bcc_news_tw_zh", "BCC News Network",
     "https://n03.rcs.revma.com/78fm9wyy2tzuv",
     "mandarin", "Greater China", "Taiwan", "TW", "Taipei", "news",
     "Rolling news, very high speech ratio"),
    ("pbs_taipei_tw_zh", "Police Broadcasting Service Taipei",
     "http://stream.pbs.gov.tw:1935/live/TPS/playlist.m3u8",
     "mandarin", "Greater China", "Taiwan", "TW", "Taipei", "traffic",
     "Traffic/public service announcements; short scripted utterances"),
    ("chengsheng_fm104_tw_zh", "Cheng Sheng FM104",
     "https://flv.ccdntech.com/live/_definst_/mp4:vod117_Live/live1/chunklist_w872521607.m3u8",
     "mandarin", "Greater China", "Taiwan", "TW", "Taipei", "mixed",
     "HLS chunklist URL may need refreshing over time"),

    ("cnr1_cn_zh", "CNR-1 China National Radio News",
     "https://lhttp.qtfm.cn/live/15318317/64k.mp3",
     "mandarin", "Greater China", "China", "CN", "Beijing", "news",
     "Standard Putonghua newsreading"),
    ("cnr2_cn_zh", "CNR-2 Business Radio",
     "http://ngcdn002.cnr.cn/live/jjzs/index.m3u8",
     "mandarin", "Greater China", "China", "CN", "Beijing", "business",
     "Business/finance talk"),
    ("phoenix_infonews_cn_zh", "Phoenix InfoNews (audio)",
     "http://playtv-live.ifeng.com/live/06OLEEWQKN4_audio.m3u8",
     "mandarin", "Greater China", "China", "CN", "Hong Kong", "news",
     "TV news audio; interview-heavy, varied accents"),
    ("guangzhou_news_cn_yue", "Guangzhou News Radio",
     "http://lhttp.qingting.fm/live/4848/64k.mp3",
     "cantonese", "Greater China", "China", "CN", "Guangzhou", "news",
     "Mainland Cantonese news, mixes in Mandarin"),

    ("bbc_world_service_gb_en", "BBC World Service",
     "http://stream.live.vc.bbcmedia.co.uk/bbc_world_service",
     "english", "Europe", "United Kingdom", "GB", "London", "news",
     "British English news; wide range of interviewee accents"),
    ("npr_program_us_en", "NPR 24 Hour Program Stream",
     "http://npr-ice.streamguys1.com/live.mp3",
     "english", "North America", "United States", "US", "Washington DC", "news",
     "American English news/talk"),
]


def builtin_station_dicts() -> list:
    out = []
    for (sid, name, url, lang, region, country, cc, city, category,
         notes) in BUILTIN_STATIONS:
        out.append({
            "id": sid, "name": name, "url": url, "language": lang,
            "expected_langs": LANG_EXPECT.get(lang,
                                              [norm_lang(lang) or lang[:2]]),
            "region": region, "country": country, "country_code": cc,
            "city": city, "category": category, "enabled": True,
            "notes": notes,
        })
    return out


def filter_stations(stations: list, only=None, exclude=None) -> list:
    """Substring match against id / language / region / country / category."""
    def haystack(st: Station) -> str:
        return " ".join((st.id, st.name, st.language, st.region, st.country,
                         st.country_code, st.category)).lower()

    out = stations
    if only:
        wanted = [w.lower() for w in only]
        out = [s for s in out if any(w in haystack(s) for w in wanted)]
    if exclude:
        unwanted = [w.lower() for w in exclude]
        out = [s for s in out if not any(w in haystack(s) for w in unwanted)]
    if not out:
        sys.exit("No stations left after --only/--exclude filtering.")
    return out


# --------------------------------------------------------------------------
# speech-to-text profiles (endpoint + model + token), stored in source/
# --------------------------------------------------------------------------
DEFAULT_MODELS_FILE = f"{DEFAULT_SOURCE_DIR}/models.json"


def local_profile(model: str = "small") -> dict:
    """The free model that runs on this computer."""
    return {
        "id": "local-whisper",
        "label": "Whisper on this computer (free)",
        "kind": "local",
        "endpoint": LOCAL_ENDPOINT,
        "model": model,
        "token": "",
        "token_env": "",
        "fallbacks": [],
        "notes": "Free. No API key, and the audio stays on this computer.",
    }


def builtin_profiles() -> list:
    return [
        local_profile(),
        {
            "id": "qwen-local",
            "label": "Qwen3-ASR (self-hosted)",
            "kind": "openai",
            "endpoint": DEFAULT_API,
            "model": DEFAULT_MODEL,
            "token": "",
            "token_env": "",
            "fallbacks": [],
            "notes": "OpenAI-compatible /v1/audio/transcriptions. Unmetered.",
        },
        {
            "id": "elevenlabs-scribe",
            "label": "ElevenLabs Scribe",
            "kind": "elevenlabs",
            "endpoint": ELEVEN_STT_URL,
            "model": "scribe_v1",
            "token": "",
            "token_env": "ELEVENLABS_API_KEY",
            "fallbacks": [],
            "notes": "Metered. Adds word-level timings. STT models are "
                     "scribe_v1 / scribe_v1_experimental / scribe_v2.",
        },
        {
            "id": "revolab-aisyah-pro",
            "label": "RevoLab Aisyah 1.0 Pro",
            "kind": "revolab",
            "endpoint": REVOLAB_STT_URL,
            "model": REVOLAB_DEFAULT_MODEL,
            "token": "",
            "token_env": REVOLAB_KEY_ENV,
            "fallbacks": [],
            "notes": "Metered. Native /v1/stt with a bearer key. Records "
                     "transcript confidence plus provider duration/latency. "
                     "STT models are aisyah-1.0-pro / aisyah-1.0-flash.",
        },
        {
            "id": "deepgram-nova-3",
            "label": "Deepgram Nova-3",
            "kind": "deepgram",
            "endpoint": DEEPGRAM_STT_URL,
            "model": DEEPGRAM_DEFAULT_MODEL,
            "token": "",
            "tokens": [],
            "token_env": DEEPGRAM_KEY_ENV,
            "fallbacks": [],
            "notes": "Metered. Returns word timings, transcript confidence and "
                     "a detected language. Any Deepgram model id is accepted; "
                     "nova-3 is the current general model.",
        },
        {
            "id": "inworld-stt-1",
            "label": "Inworld STT 1",
            "kind": "inworld",
            "endpoint": INWORLD_STT_URL,
            "model": INWORLD_DEFAULT_MODEL,
            "token": "",
            "tokens": [],
            "token_env": INWORLD_KEY_ENV,
            "fallbacks": [],
            "notes": "Metered. Sends base64 audio as JSON with a Basic key. "
                     "Reports the transcribed duration but no detected "
                     "language, so lang_match stays unknown.",
        },
        {
            "id": "openrouter-whisper",
            "label": "OpenRouter (Whisper large v3)",
            "kind": "openai",
            "endpoint": OPENROUTER_STT_URL,
            "model": OPENROUTER_DEFAULT_MODEL,
            "token": "",
            "tokens": [],
            "token_env": OPENROUTER_KEY_ENV,
            "fallbacks": [],
            "notes": "Metered. OpenAI-compatible upload; one key reaches many "
                     "STT models. Reports audio seconds and token usage.",
        },
        {
            "id": "telnyx-whisper",
            "label": "Telnyx (Whisper large v3 turbo)",
            "kind": "openai",
            "endpoint": TELNYX_STT_URL,
            "model": TELNYX_DEFAULT_MODEL,
            "token": "",
            "tokens": [],
            "token_env": TELNYX_KEY_ENV,
            "fallbacks": [],
            "notes": "Metered. OpenAI-compatible upload. Models: "
                     "openai/whisper-large-v3-turbo (multilingual), "
                     "distil-whisper/distil-large-v2 (English), deepgram/nova-3. "
                     "Only segment-level timestamps.",
        },
    ]


def _profile_text(value) -> str:
    """Safe text coercion for hand-edited profile files."""
    if value is None:
        return ""
    if isinstance(value, (str, int, float, bool)):
        return str(value).strip()
    return ""


def normalize_profiles(entries, source: str = "profiles") -> list:
    """Return well-formed profiles with unique identities and valid fallbacks."""
    if not isinstance(entries, (list, tuple)):
        log(f"{source}: expected a profile list; ignoring malformed content")
        return []

    records, aliases = [], {}
    used_ids, used_labels = set(), set()
    for i, entry in enumerate(entries):
        if not isinstance(entry, dict):
            log(f"{source}: profile #{i + 1} is not an object; ignoring")
            continue
        endpoint = _profile_text(entry.get("endpoint"))
        if not endpoint:
            log(f"{source}: profile #{i + 1} has no endpoint; ignoring")
            continue

        old_id = _profile_text(entry.get("id"))
        old_label = _profile_text(entry.get("label"))
        base_id = old_id or slugify(old_label, f"stt{i + 1}")
        pid, suffix = base_id, 2
        while pid.casefold() in used_ids:
            pid = f"{base_id}_{suffix}"
            suffix += 1
        if pid != base_id:
            log(f"{source}: duplicate profile id '{base_id}' renamed '{pid}'")
        used_ids.add(pid.casefold())

        base_label = old_label or old_id or f"profile {i + 1}"
        label, suffix = base_label, 2
        while label.casefold() in used_labels:
            label = f"{base_label} ({suffix})"
            suffix += 1
        if label != base_label:
            log(f"{source}: duplicate profile name '{base_label}' renamed "
                f"'{label}'")
        used_labels.add(label.casefold())

        kind = _profile_text(entry.get("kind")).lower()
        if kind not in ("openai", "elevenlabs", "revolab", "deepgram",
                        "inworld", "local"):
            if kind:
                log(f"{source}: '{label}' has unknown protocol '{kind}'; "
                    "using openai")
            kind = "openai"

        # A RevoLab endpoint or an Aisyah model only works over the native
        # protocol, and only against the real API host. Repair both instead of
        # posting OpenAI fields at a documentation page.
        model = _profile_text(entry.get("model"))
        token_env = _profile_text(entry.get("token_env"))
        if kind != "revolab" and (is_revolab_url(endpoint)
                                  or model in REVOLAB_STT_MODELS):
            log(f"{source}: '{label}' is a RevoLab model; switching its "
                f"protocol from '{kind}' to 'revolab'", level=0)
            kind = "revolab"
        if kind == "revolab":
            fixed = revolab_api_endpoint(endpoint)
            if fixed != endpoint:
                log(f"{source}: '{label}' endpoint '{endpoint}' is not the "
                    f"RevoLab speech-to-text API; using {fixed}", level=0)
                endpoint = fixed
            if model not in REVOLAB_STT_MODELS:
                log(f"{source}: '{label}' model '{model or '(none)'}' is not a "
                    f"RevoLab speech-to-text model; using "
                    f"{REVOLAB_DEFAULT_MODEL}", level=0)
                model = REVOLAB_DEFAULT_MODEL
            if not token_env and not (_profile_text(entry.get("token"))
                                      or _split_keys(entry.get("tokens"))):
                token_env = REVOLAB_KEY_ENV
        elif kind in PROTOCOL_DEFAULTS:
            # a native protocol always knows its own endpoint, model and key
            default_url, default_model, default_env = PROTOCOL_DEFAULTS[kind]
            if not endpoint or endpoint == DEFAULT_API:
                endpoint = default_url
            if not model:
                model = default_model
            if not token_env and not (_profile_text(entry.get("token"))
                                      or _split_keys(entry.get("tokens"))):
                token_env = default_env
        raw_fallbacks = entry.get("fallbacks") or []
        if isinstance(raw_fallbacks, str):
            raw_fallbacks = [raw_fallbacks]
        elif not isinstance(raw_fallbacks, (list, tuple)):
            log(f"{source}: '{label}' has malformed fallbacks; ignoring them")
            raw_fallbacks = []
        profile = {
            "id": pid,
            "label": label,
            "kind": kind,
            "endpoint": endpoint,
            "model": model,
            "token": _profile_text(entry.get("token")),
            # extra keys for the same provider, tried in order after 'token'
            "tokens": [key for key in _split_keys(entry.get("tokens"))],
            "token_env": token_env,
            "fallbacks": [],
            "notes": _profile_text(entry.get("notes")),
        }
        records.append((profile, list(raw_fallbacks)))
        for alias in (old_id, old_label, pid, label):
            if alias:
                aliases.setdefault(alias.casefold(), profile)

    for profile, raw_fallbacks in records:
        seen = set()
        for value in raw_fallbacks:
            ref = _profile_text(value)
            target = aliases.get(ref.casefold()) if ref else None
            if target is None:
                log(f"{source}: '{profile['label']}' fallback '{ref or value}' "
                    "is unknown; ignoring")
                continue
            tid = target["id"]
            if tid == profile["id"]:
                log(f"{source}: '{profile['label']}' cannot fall back to "
                    "itself; ignoring")
                continue
            if tid in seen:
                log(f"{source}: '{profile['label']}' repeats fallback "
                    f"'{target['label']}'; ignoring")
                continue
            seen.add(tid)
            profile["fallbacks"].append(tid)
    return [profile for profile, _ in records]


def is_placeholder_profile(entry) -> bool:
    """A template row nobody has filled in yet: no address, or example.invalid."""
    if not isinstance(entry, dict):
        return False
    endpoint = _profile_text(entry.get("endpoint"))
    return not endpoint or _url_host(endpoint).endswith(".invalid")


def default_profiles() -> list:
    """The built-in models, minus a self-hosted one that has no address."""
    return normalize_profiles([profile for profile in builtin_profiles()
                               if profile["endpoint"]], "built-in profiles")


def load_profiles(path) -> list:
    p = Path(path)
    if not p.exists():
        return default_profiles()
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError) as exc:
        log(f"could not read {p} ({exc}); using built-in profiles")
        return default_profiles()
    raw = data.get("profiles", data) if isinstance(data, dict) else data
    if isinstance(raw, (list, tuple)):
        filled = [entry for entry in raw if not is_placeholder_profile(entry)]
        if len(filled) < len(raw):
            log(f"{p}: skipping {len(raw) - len(filled)} example model(s) "
                f"with no real endpoint", level=2)
        if raw and not filled:
            return default_profiles()
        raw = filled
    out = normalize_profiles(raw, str(p))
    if out:
        return out
    log(f"{p}: no usable profiles; using built-in profiles")
    return default_profiles()


def normalize_routes(profiles: list, routes, source: str = "routes") -> dict:
    """Resolve route targets to current profile ids, dropping bad entries."""
    if routes is None:
        return {}
    if not isinstance(routes, dict):
        log(f"{source}: expected an object; ignoring malformed routes")
        return {}
    out = {}
    for raw_lang, raw_target in routes.items():
        lang = _profile_text(raw_lang).lower()
        target = _profile_text(raw_target)
        if not lang or not target:
            log(f"{source}: empty language/profile route; ignoring")
            continue
        profile = profile_by_ref(profiles, target)
        if profile is None:
            log(f"{source}: route '{lang}' -> '{target}' is unknown; ignoring")
            continue
        out[lang] = profile["id"]
    return out


def save_profiles(path, profiles: list, include_tokens: bool = False,
                  routes: dict = None) -> None:
    """Tokens are omitted unless explicitly requested: this file is plaintext."""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    clean_profiles = normalize_profiles(profiles, f"saving {p}")
    clean_routes = normalize_routes(clean_profiles, routes, f"saving {p}")
    payload = {
        "_comment": [
            "Speech-to-text profiles for radio_dataset.py.",
            "kind      'openai' for /v1/audio/transcriptions style endpoints,",
            "          'elevenlabs' for /v1/speech-to-text (xi-api-key),",
            "          'revolab' for RevoLab's native /v1/stt (bearer key).",
            "endpoint  full URL to POST the audio file to.",
            "model     model id sent with the request.",
            "token_env name of an environment variable holding the API key",
            "          -- preferred, keeps the secret out of this file. List",
            "          several names to rotate keys: 'KEY_A, KEY_B'. A key",
            "          that answers 401/402/403/429 is parked and the next",
            "          one is used automatically.",
            "token     inline key. Only present if you chose to save it;",
            "          this file is plain text, so treat it as a secret.",
            "tokens    extra inline keys for the same provider, tried in",
            "          order after 'token'. Same secrecy warning.",
            "fallbacks ordered list of other profile ids to try when this one",
            "          errors out or is overloaded -- use it to list extra",
            "          gateways that serve the same or an equivalent model.",
            "routes    language -> profile id. A station whose language is",
            "          listed here is transcribed by that model; anything",
            "          not listed uses the model selected on the Radio page.",
        ],
        "profiles": [
            {k: v for k, v in prof.items()
             if k not in ("token", "tokens") or (include_tokens and v)}
            for prof in clean_profiles
        ],
        "routes": dict(sorted(clean_routes.items())),
    }
    p.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                 encoding="utf-8")


def load_routes(path, profiles: list = None) -> dict:
    """language -> current profile id, from the models file."""
    p = Path(path)
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError) as exc:
        log(f"could not read routes from {p} ({exc}); ignoring")
        return {}
    routes = data.get("routes", {}) if isinstance(data, dict) else {}
    raw = data.get("profiles") if isinstance(data, dict) else None
    examples = {_profile_text(entry.get("id")) for entry in raw or []
                if is_placeholder_profile(entry) and isinstance(entry, dict)}
    if examples and isinstance(routes, dict):
        routes = {lang: target for lang, target in routes.items()
                  if _profile_text(target) not in examples}
    if profiles is None:
        profiles = load_profiles(p)
    return normalize_routes(profiles, routes, str(p))


def apply_profile(args, profile: dict):
    """Point an args namespace at a profile's endpoint / model / token."""
    kind = profile.get("kind", "openai")
    args.backend = kind if kind in PROTOCOL_DEFAULTS else "custom"
    args.api = profile.get("endpoint") or DEFAULT_API
    model = profile.get("model") or ""
    args.model = model or DEFAULT_MODEL
    if kind == "elevenlabs":
        args.eleven_model = model or "scribe_v1"
    elif kind == "revolab":
        args.revolab_model = model or REVOLAB_DEFAULT_MODEL
    elif kind == "deepgram":
        args.deepgram_model = model or DEEPGRAM_DEFAULT_MODEL
    elif kind == "inworld":
        args.inworld_model = model or INWORLD_DEFAULT_MODEL
    args.token = profile.get("token", "") or ""
    args.tokens = list(profile.get("tokens") or [])
    args.token_env = profile.get("token_env", "") or ""
    args._profile_id = profile.get("id", "")
    args._profile_label = profile.get("label", "")
    return args


def resolve_config(path) -> Path:
    """source/stations.json, then legacy ./stations.json, else the given path."""
    p = Path(path)
    if p.exists():
        return p
    for alt in (Path(DEFAULT_SOURCE_DIR) / "stations.json", Path("stations.json")):
        if alt.exists():
            return alt
    return p


def load_stations(path: Path) -> list:
    """The station list file if present, otherwise the built-in roster."""
    path = resolve_config(path)
    if path.exists():
        data = json.loads(path.read_text(encoding="utf-8"))
        raw = data["stations"] if isinstance(data, dict) else data
        log(f"stations: {path}", level=2)
    else:
        raw = builtin_station_dicts()
        log(f"using the built-in roster of {len(raw)} stations "
            f"(no '{path}' found; run `init-config` to write an editable copy)",
            level=2)
    stations, seen = [], set()
    for i, item in enumerate(raw):
        st = Station.from_dict(item, i)
        if not st.enabled:
            continue
        base, n = st.id, 2
        while st.id in seen:
            st.id = f"{base}_{n}"
            n += 1
        seen.add(st.id)
        stations.append(st)
    if not stations:
        sys.exit(f"No enabled stations in '{path}'.")
    return stations


# --------------------------------------------------------------------------
# segment length sampling
# --------------------------------------------------------------------------
class LengthSampler:
    def __init__(self, min_sec=None, max_sec=None):
        buckets = list(DEFAULT_LENGTH_BUCKETS)
        if min_sec is not None or max_sec is not None:
            lo = min_sec if min_sec is not None else 20
            hi = max_sec if max_sec is not None else 180
            buckets = [(1.0, lo, max(lo, hi))]
        self.weights = [b[0] for b in buckets]
        self.ranges = [(b[1], b[2]) for b in buckets]

    def sample(self) -> float:
        lo, hi = random.choices(self.ranges, weights=self.weights, k=1)[0]
        return round(random.uniform(lo, hi), 2)


@dataclass
class Segment:
    station: Station
    path: Path
    seq: int
    duration: float
    started_at: str
    features: dict


# --------------------------------------------------------------------------
# shared run state
# --------------------------------------------------------------------------
class RunState:
    def __init__(self, target_seconds: float, outdir: Path):
        self.lock = threading.Lock()
        self.stop = threading.Event()
        self.target_seconds = target_seconds
        self.outdir = outdir
        self.manifest = outdir / "metadata.jsonl"
        self.recorded_seconds = 0.0
        self.labelled_seconds = 0.0
        self.n_recorded = 0
        self.n_labelled = 0
        self.n_empty = 0
        self.n_failed = 0
        self.n_silent_skipped = 0
        self.n_backpressure_dropped = 0
        self.per_station = {}
        self.per_language = {}
        self.per_region = {}
        self._seq = {}
        self.started_at = time.monotonic()
        self.bytes_written = 0
        # finished clips waiting to be shown in the GUI; capped so the CLI,
        # which never drains it, cannot grow without bound
        self.recent_rows = deque(maxlen=2000)
        # live view: what each station and each ASR worker is doing right now
        self.station_status = {}
        self.asr_inflight = {}

    # -- live status -------------------------------------------------------
    def set_status(self, station_id: str, phase: str, detail: str = "") -> None:
        with self.lock:
            slot = self.station_status.setdefault(
                station_id, {"clips": 0, "labelled": 0, "last_lang": "",
                             "last_chars": 0})
            slot["phase"] = phase
            slot["detail"] = detail
            slot["since"] = time.monotonic()

    def note_label(self, station_id: str, lang: str, n_chars: int) -> None:
        with self.lock:
            slot = self.station_status.setdefault(
                station_id, {"clips": 0, "labelled": 0, "last_lang": "",
                             "last_chars": 0})
            slot["labelled"] = slot.get("labelled", 0) + 1
            slot["last_lang"] = lang
            slot["last_chars"] = n_chars

    def set_asr_inflight(self, worker: str, value) -> None:
        with self.lock:
            if value is None:
                self.asr_inflight.pop(worker, None)
            else:
                self.asr_inflight[worker] = value

    # -- sequence numbering ------------------------------------------------
    def next_seq(self, station_id: str) -> int:
        with self.lock:
            n = self._seq.get(station_id, 0) + 1
            self._seq[station_id] = n
            return n

    def prime_seq(self, station_id: str, n: int) -> None:
        with self.lock:
            self._seq[station_id] = max(self._seq.get(station_id, 0), n)

    # -- counters ----------------------------------------------------------
    @staticmethod
    def _slot(d: dict, key: str) -> dict:
        return d.setdefault(key, {"seconds": 0.0, "segments": 0,
                                  "labelled": 0, "empty": 0})

    def add_recorded(self, st: Station, seconds: float, nbytes: int = 0) -> None:
        with self.lock:
            self.recorded_seconds += seconds
            self.n_recorded += 1
            self.bytes_written += nbytes
            slot = self.station_status.setdefault(
                st.id, {"clips": 0, "labelled": 0, "last_lang": "",
                        "last_chars": 0})
            slot["clips"] = slot.get("clips", 0) + 1
            for d, k in ((self.per_station, st.id),
                         (self.per_language, st.language),
                         (self.per_region, st.region)):
                slot = self._slot(d, k)
                slot["seconds"] += seconds
                slot["segments"] += 1
            reached = self.recorded_seconds >= self.target_seconds
        if reached:
            self.stop.set()

    def persist_pending(self, row: dict) -> None:
        """Durably register a saved clip before it enters the ASR queue.

        The final ASR row is appended later with the same id; manifest readers
        use last-write-wins de-duplication. If the process is terminated in
        between, `retry --retry-pending` can still recover the audio.
        """
        line = json.dumps(row, ensure_ascii=False)
        with self.lock:
            with self.manifest.open("a", encoding="utf-8") as fh:
                fh.write(line + "\n")
                fh.flush()
                os.fsync(fh.fileno())

    def append_row(self, row: dict) -> None:
        line = json.dumps(row, ensure_ascii=False)
        with self.lock:
            with self.manifest.open("a", encoding="utf-8") as fh:
                fh.write(line + "\n")
            self.recent_rows.append(dict(row))
            keys = ((self.per_station, row.get("station_id", "?")),
                    (self.per_language, row.get("station_language", "?")),
                    (self.per_region, row.get("region", "?")))
            if row["status"] == "ok" and row["text"]:
                self.n_labelled += 1
                self.labelled_seconds += row["duration_sec"]
                for d, k in keys:
                    self._slot(d, k)["labelled"] += 1
            elif row["status"] == "ok":
                self.n_empty += 1
                for d, k in keys:
                    self._slot(d, k)["empty"] += 1
            else:
                self.n_failed += 1

    def snapshot(self) -> dict:
        with self.lock:
            return json.loads(json.dumps({
                "recorded_seconds": self.recorded_seconds,
                "labelled_seconds": self.labelled_seconds,
                "n_recorded": self.n_recorded,
                "n_labelled": self.n_labelled,
                "n_empty": self.n_empty,
                "n_failed": self.n_failed,
                "n_silent_skipped": self.n_silent_skipped,
                "n_backpressure_dropped": self.n_backpressure_dropped,
                "per_station": self.per_station,
                "per_language": self.per_language,
                "per_region": self.per_region,
            }))


# --------------------------------------------------------------------------
# recorder: one ffmpeg per station, PCM sliced into random-length segments
# --------------------------------------------------------------------------
class Recorder(threading.Thread):
    def __init__(self, station: Station, args, state: RunState,
                 sampler: LengthSampler, out_q: "queue.Queue"):
        super().__init__(name=f"rec-{station.id}", daemon=True)
        self.st = station
        self.args = args
        self.state = state
        self.sampler = sampler
        self.q = out_q
        self.audio_dir = state.outdir / "audio" / station.id
        self.audio_dir.mkdir(parents=True, exist_ok=True)
        self.consecutive_failures = 0

    def _spawn(self) -> subprocess.Popen:
        cmd = [
            self.args.ffmpeg, "-nostdin", "-hide_banner", "-loglevel", "error",
            "-user_agent", USER_AGENT,
            "-reconnect", "1",
            "-reconnect_streamed", "1",
            "-reconnect_delay_max", "5",
            "-rw_timeout", "20000000",        # 20 s I/O timeout (microseconds)
            "-i", self.st.url,
            "-vn", "-sn", "-dn",
            "-ac", str(CHANNELS),
            "-ar", str(SAMPLE_RATE),
            "-f", "s16le", "-",
        ]
        return subprocess.Popen(cmd, stdout=subprocess.PIPE,
                                stderr=subprocess.PIPE, bufsize=READ_SLICE * 4,
                                **HIDDEN)

    def run(self) -> None:
        while not self.state.stop.is_set():
            proc = None
            try:
                self.state.set_status(self.st.id, "connecting", self.st.url[:60])
                log(f"[NET ] {self.st.id:<26} connecting to {self.st.url[:70]}",
                    level=2)
                proc = self._spawn()
                err_tail = _drain_stderr(proc)
                if self._pump(proc):
                    self.consecutive_failures = 0
                else:
                    tail = " | ".join(err_tail[-2:]) if err_tail else "stream ended"
                    log(f"[NET ] {self.st.id:<26} stream dropped: {tail[:100]}")
                    self.consecutive_failures += 1
            except Exception as exc:                       # noqa: BLE001
                log(f"[ERR ] {self.st.id:<26} recorder error: {exc!r}")
                self.consecutive_failures += 1
            finally:
                _kill(proc)

            if self.state.stop.is_set():
                break
            if self.consecutive_failures >= self.args.max_stream_failures:
                log(f"[STOP] {self.st.id:<26} giving up after "
                    f"{self.consecutive_failures} failed connections")
                self.state.set_status(self.st.id, "gave-up", "too many failures")
                return
            backoff = min(60, 3 * max(1, self.consecutive_failures))
            self.state.set_status(self.st.id, "reconnecting", f"in {backoff}s")
            log(f"[NET ] {self.st.id:<26} reconnecting in {backoff}s "
                f"(failure {self.consecutive_failures})", level=2)
            if self.state.stop.wait(backoff):
                break
        self.state.set_status(self.st.id, "stopped", "")

    def _pump(self, proc: subprocess.Popen) -> bool:
        """Slice the PCM stream into segments. True if the stream gave data."""
        self.state.set_status(self.st.id, "warmup",
                              f"discarding {self.args.warmup:.0f}s")
        if self._read_exact(proc, int(BYTES_PER_SEC * self.args.warmup)) is None:
            return False
        log(f"[NET ] {self.st.id:<26} connected ({self.st.country}, "
            f"{self.st.language}, {self.st.category})", level=2)
        while not self.state.stop.is_set():
            target = self.sampler.sample()
            need = int(target * BYTES_PER_SEC) // SAMPLE_WIDTH * SAMPLE_WIDTH
            started = utcnow()
            log(f"[REC ] {self.st.id:<26} capturing {target:.1f}s clip", level=2)
            pcm = self._read_exact(proc, need, target)
            if pcm is None:
                return True                    # had data, stream then died
            pcm, at_pause = self._finish_at_pause(proc, pcm, target)
            actual = len(pcm) / BYTES_PER_SEC
            # a clip that was meant to be short is not a truncated one
            shortest = min(self.args.min_sec_keep, target * 0.9)
            if actual < shortest:
                log(f"[SKIP] {self.st.id:<26} truncated at {actual:.1f}s "
                    f"(< {shortest:.0f}s)", level=2)
                return True
            self._emit(pcm, actual, started, at_pause)
            if self.args.gap > 0:
                self.state.set_status(self.st.id, "waiting",
                                      f"gap {self.args.gap:.0f}s")
                if self.state.stop.wait(self.args.gap):
                    break
        return True

    def _finish_at_pause(self, proc: subprocess.Popen, pcm: bytes,
                         target: float) -> tuple:
        """Run on until the speaker pauses, so a clip rarely ends mid-sentence.

        Returns (pcm, ended_at_pause). Never runs past --pause-wait seconds, or
        past --max-sec when that was given.
        """
        limit = float(getattr(self.args, "pause_wait", 0) or 0)
        if self.args.max_sec is not None:
            limit = min(limit, self.args.max_sec - target)
        need = 12                              # 300 ms below the floor
        levels = frame_levels(pcm)
        flags = voiced_flags(levels)
        if limit <= 0 or self.state.stop.is_set() or not levels:
            return pcm, not any(flags[-need:])
        rms = (sum(v * v for v in levels) / len(levels)) ** 0.5
        floor = max(90.0, rms * 0.30)
        tail = levels[-need:]
        buf = bytearray(pcm)
        end = len(pcm) + int(limit * BYTES_PER_SEC)
        while any(v > floor for v in tail):
            if len(buf) >= end:
                return bytes(buf), False
            piece = self._read_exact(proc, BYTES_PER_SEC // 10)
            if not piece:
                return bytes(buf), False
            buf += piece
            tail = (tail + frame_levels(piece))[-need:]
        return bytes(buf), True

    def _read_exact(self, proc: subprocess.Popen, nbytes: int, target=None):
        """Exactly nbytes, or None on EOF/stall. Updates the live status."""
        buf = bytearray()
        deadline = time.monotonic() + (nbytes / BYTES_PER_SEC) + self.args.stall_grace
        while len(buf) < nbytes:
            if self.state.stop.is_set():
                return bytes(buf) if buf else None
            if time.monotonic() > deadline:
                log(f"[STAL] {self.st.id:<26} no data for "
                    f"{self.args.stall_grace:.0f}s, restarting stream")
                self.state.set_status(self.st.id, "stalled", "")
                return None
            try:
                piece = proc.stdout.read(min(READ_SLICE, nbytes - len(buf)))
            except Exception:                              # noqa: BLE001
                return None
            if not piece:
                return None
            buf += piece
            if target:
                got = len(buf) / BYTES_PER_SEC
                self.state.set_status(
                    self.st.id, "recording",
                    f"{got:5.1f}s / {target:5.1f}s "
                    f"({100 * len(buf) / nbytes:3.0f}%)")
        return bytes(buf)

    def _emit(self, pcm: bytes, duration: float, started: datetime,
              ended_at_pause: bool = False) -> None:
        # backpressure: if ASR is far behind, drop the clip instead of letting
        # the queue (and the disk) grow without bound
        backlog = self.q.qsize()
        if self.args.max_backlog and backlog >= self.args.max_backlog:
            with self.state.lock:
                self.state.n_backpressure_dropped += 1
            log(f"[DROP] {self.st.id:<26} {duration:5.1f}s discarded, ASR "
                f"backlog {backlog} >= --max-backlog {self.args.max_backlog}")
            return

        self.state.set_status(self.st.id, "analysing", f"{duration:.1f}s clip")
        feats = analyze_pcm(pcm)
        feats["ended_at_pause"] = ended_at_pause
        if feats["rms"] < self.args.silence_rms:
            with self.state.lock:
                self.state.n_silent_skipped += 1
            log(f"[QUIET] {self.st.id:<25} {duration:5.1f}s dropped, "
                f"rms={feats['rms']} < --silence-rms {self.args.silence_rms}",
                level=2)
            return

        seq = self.state.next_seq(self.st.id)
        stamp = started.strftime("%Y%m%dT%H%M%SZ")
        path = self.audio_dir / f"{self.st.id}__{stamp}__{seq:05d}.wav"
        self.state.set_status(self.st.id, "saving", path.name)
        write_wav(path, pcm)

        seg = Segment(
            station=self.st, path=path, seq=seq, duration=duration,
            started_at=started.isoformat(timespec="seconds").replace("+00:00", "Z"),
            features=feats,
        )
        try:
            # Persist pending before enqueueing. This closes the crash window
            # where a complete WAV existed but no manifest row referred to it.
            self.state.persist_pending(build_pending_row(seg, self.args))
        except Exception:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
            raise

        # The queue is unbounded, so this does not block. Enqueue before
        # add_recorded can set the target-stop event; consumers stop only on
        # sentinels and will therefore always drain this final clip.
        self.q.put(seg)
        self.state.add_recorded(self.st, duration, len(pcm) + 44)
        log(f"[REC ] {self.st.id:<26} #{seq:05d} {duration:6.1f}s  "
            f"{self.st.country_code or '--':<2} {self.st.language:<10} "
            f"voiced={feats['voiced_ratio']:.2f} {feats['dbfs']:6.1f}dBFS  "
            f"-> {path.name}  [asr queue {backlog + 1}]")


def _drain_stderr(proc: subprocess.Popen) -> list:
    """Keep ffmpeg's stderr pipe empty; retain the last lines for logging."""
    tail: list = []

    def worker():
        try:
            for raw in iter(proc.stderr.readline, b""):
                line = raw.decode("utf-8", "replace").strip()
                if line:
                    tail.append(line)
                    del tail[:-5]
        except Exception:                                  # noqa: BLE001
            pass

    threading.Thread(target=worker, daemon=True).start()
    return tail


def _kill(proc) -> None:
    if proc is None:
        return
    try:
        proc.kill()
    except Exception:                                      # noqa: BLE001
        pass
    for stream in (proc.stdout, proc.stderr):
        try:
            if stream:
                stream.close()
        except Exception:                                  # noqa: BLE001
            pass


# --------------------------------------------------------------------------
# ASR labelling
# --------------------------------------------------------------------------
ELEVEN_STT_URL = "https://api.elevenlabs.io/v1/speech-to-text"
ELEVEN_STT_MODELS = ("scribe_v1", "scribe_v1_experimental", "scribe_v2")

# RevoLab's native speech-to-text API. Documented contract: multipart POST with
# a `file` part plus optional `model` / `language`, authenticated with a bearer
# key, answering with text / language / duration_s / confidence / latency_ms.
#   https://docs.revolab.ai/api/stt        https://docs.revolab.ai/models
#   https://docs.revolab.ai/authentication https://docs.revolab.ai/quickstart
REVOLAB_STT_URL = "https://api.revolab.ai/v1/stt"
REVOLAB_STT_MODELS = ("aisyah-1.0-flash", "aisyah-1.0-pro")
REVOLAB_DEFAULT_MODEL = "aisyah-1.0-pro"
REVOLAB_KEY_ENV = "REVOLAB_API_KEY"
# Inworld's native speech-to-text: a JSON body carrying base64 audio, and a
# key sent as HTTP Basic. Answers with transcription.transcript plus optional
# wordTimestamps and usage.transcribedAudioMs. No detected language is returned.
#   https://docs.inworld.ai/api-reference/sttAPI/speechtotext/transcribe
INWORLD_STT_URL = "https://api.inworld.ai/stt/v1/transcribe"
INWORLD_STT_MODELS = ("inworld/inworld-stt-1",)
INWORLD_DEFAULT_MODEL = "inworld/inworld-stt-1"
INWORLD_KEY_ENV = "INWORLD_API_KEY"

# Deepgram: the audio is the request body, options ride in the query string and
# the key is sent as "Authorization: Token ...". The transcript, its confidence,
# word timings, the detected language and the audio duration all come back.
#   https://developers.deepgram.com/docs/models
#   https://developers.deepgram.com/docs/language-detection
DEEPGRAM_STT_URL = "https://api.deepgram.com/v1/listen"
DEEPGRAM_DEFAULT_MODEL = "nova-3"
DEEPGRAM_KEY_ENV = "DEEPGRAM_API_KEY"

# Two gateways that speak the OpenAI transcription shape, so they need no
# protocol of their own -- only their own endpoint, model and key.
#   https://openrouter.ai/docs/api/api-reference/stt/create-transcription
#   https://developers.telnyx.com/api-reference/audio/transcribe-speech-to-text
OPENROUTER_STT_URL = "https://openrouter.ai/api/v1/audio/transcriptions"
OPENROUTER_DEFAULT_MODEL = "openai/whisper-large-v3"
OPENROUTER_KEY_ENV = "OPENROUTER_API_KEY"
TELNYX_STT_URL = "https://api.telnyx.com/v2/ai/audio/transcriptions"
TELNYX_DEFAULT_MODEL = "openai/whisper-large-v3-turbo"
TELNYX_KEY_ENV = "TELNYX_API_KEY"

REVOLAB_API_HOST = "api.revolab.ai"
# every native endpoint, so switching protocol in the UI never leaves a URL
# belonging to a different provider behind
_NATIVE_STT_URLS = (ELEVEN_STT_URL, REVOLAB_STT_URL, DEEPGRAM_STT_URL,
                    INWORLD_STT_URL, DEFAULT_API)
# Pasting a documentation link into the endpoint box is an easy mistake and the
# doc site answers a multipart POST with nginx "405 Not Allowed", which looks
# like an API failure. These hosts are never transcription endpoints.
REVOLAB_NON_API_HOSTS = ("docs.revolab.ai", "revolab.ai", "www.revolab.ai")


def _url_host(url: str) -> str:
    try:
        return (urllib.parse.urlsplit((url or "").strip()).hostname or "").lower()
    except ValueError:
        return ""


def is_revolab_url(url: str) -> bool:
    """True for any revolab.ai URL, API or documentation."""
    host = _url_host(url)
    return host == "revolab.ai" or host.endswith(".revolab.ai")


def revolab_api_endpoint(url: str) -> str:
    """Coerce a RevoLab URL onto the documented native /v1/stt endpoint."""
    text = (url or "").strip()
    if not text:
        return REVOLAB_STT_URL
    host = _url_host(text)
    if not host or host in REVOLAB_NON_API_HOSTS:
        return REVOLAB_STT_URL
    if host == REVOLAB_API_HOST:
        # only /v1/stt accepts audio; normalise every other shape, and drop
        # trailing slashes / stray query strings so one canonical URL is used
        return REVOLAB_STT_URL
    return text

# Backends report languages differently: the Qwen endpoint returns names
# ("english", "chinese"), ElevenLabs Scribe returns ISO 639-3 ("eng", "zho").
# Normalise both so lang_match means the same thing either way.
#
# One table drives everything: the canonical code, the display name, and every
# spelling a provider might answer with. Entries are (code, name, *aliases):
# every ISO 639-1 language, plus the ISO 639-3 codes ASR services actually
# return -- Chinese varieties, the regional languages of Indonesia and the
# Philippines, Arabic varieties, South Asian languages, and major African ones.
# Canonical codes never change, so transcripts labelled by earlier runs keep
# normalising the same way.
LANGUAGE_TABLE = (
    # --- the languages this roster records most ---
    ("en", "English", "eng"),
    ("zh", "Chinese (Mandarin)", "zho", "chi", "cmn", "chinese", "mandarin",
     "putonghua", "guoyu", "huayu"),
    ("yue", "Chinese (Cantonese)", "cantonese", "can", "zh-yue"),
    # "min" is deliberately absent: it is the ISO 639-3 code for Minangkabau
    ("nan", "Chinese (Hokkien)", "hokkien", "minnan", "min-nan", "taiwanese",
     "hokkein", "banlam"),
    ("hak", "Chinese (Hakka)", "hakka"),
    ("wuu", "Chinese (Wu)", "wu", "shanghainese"),
    ("hsn", "Chinese (Xiang)", "xiang"),
    ("gan", "Chinese (Gan)"),
    ("ms", "Malay", "msa", "may", "zsm", "malay", "bahasa melayu", "melayu"),
    ("id", "Indonesian", "ind", "in", "indonesian", "bahasa indonesia"),
    ("ta", "Tamil", "tam"),
    # --- ISO 639-1, alphabetical by code ---
    ("aa", "Afar", "aar"),
    ("ab", "Abkhazian", "abk"),
    ("ae", "Avestan", "ave"),
    ("af", "Afrikaans", "afr"),
    ("ak", "Akan", "aka"),
    ("am", "Amharic", "amh"),
    ("an", "Aragonese", "arg"),
    ("ar", "Arabic", "ara"),
    ("as", "Assamese", "asm"),
    ("av", "Avaric", "ava"),
    ("ay", "Aymara", "aym"),
    ("az", "Azerbaijani", "aze", "azj", "azeri"),
    ("ba", "Bashkir", "bak"),
    ("be", "Belarusian", "bel"),
    ("bg", "Bulgarian", "bul"),
    ("bh", "Bihari", "bih"),
    ("bi", "Bislama", "bis"),
    ("bm", "Bambara", "bam"),
    ("bn", "Bengali", "ben", "bangla"),
    ("bo", "Tibetan", "tib", "bod"),
    ("br", "Breton", "bre"),
    ("bs", "Bosnian", "bos"),
    ("ca", "Catalan", "cat", "valencian"),
    ("ce", "Chechen", "che"),
    ("ch", "Chamorro", "cha"),
    ("co", "Corsican", "cos"),
    ("cr", "Cree", "cre"),
    ("cs", "Czech", "cze", "ces"),
    ("cu", "Church Slavic", "chu"),
    ("cv", "Chuvash", "chv"),
    ("cy", "Welsh", "wel", "cym"),
    ("da", "Danish", "dan"),
    ("de", "German", "ger", "deu"),
    ("dv", "Divehi", "div", "dhivehi", "maldivian"),
    ("dz", "Dzongkha", "dzo"),
    ("ee", "Ewe", "ewe"),
    ("el", "Greek", "gre", "ell"),
    ("eo", "Esperanto", "epo"),
    ("es", "Spanish", "spa", "castilian"),
    ("et", "Estonian", "est"),
    ("eu", "Basque", "baq", "eus"),
    ("fa", "Persian", "per", "fas", "farsi", "pes"),
    ("ff", "Fulah", "ful", "fulani"),
    ("fi", "Finnish", "fin"),
    ("fj", "Fijian", "fij"),
    ("fo", "Faroese", "fao"),
    ("fr", "French", "fre", "fra"),
    ("fy", "Western Frisian", "fry"),
    ("ga", "Irish", "gle", "gaelic"),
    ("gd", "Scottish Gaelic", "gla"),
    ("gl", "Galician", "glg"),
    ("gn", "Guarani", "grn"),
    ("gu", "Gujarati", "guj"),
    ("gv", "Manx", "glv"),
    ("ha", "Hausa", "hau"),
    ("he", "Hebrew", "heb", "iw"),
    ("hi", "Hindi", "hin"),
    ("ho", "Hiri Motu", "hmo"),
    ("hr", "Croatian", "hrv"),
    ("ht", "Haitian Creole", "hat"),
    ("hu", "Hungarian", "hun"),
    ("hy", "Armenian", "arm", "hye"),
    ("hz", "Herero", "her"),
    ("ia", "Interlingua", "ina"),
    ("ie", "Interlingue", "ile"),
    ("ig", "Igbo", "ibo"),
    ("ii", "Sichuan Yi", "iii"),
    ("ik", "Inupiaq", "ipk"),
    ("io", "Ido", "ido"),
    ("is", "Icelandic", "ice", "isl"),
    ("it", "Italian", "ita"),
    ("iu", "Inuktitut", "iku"),
    ("ja", "Japanese", "jpn"),
    ("jv", "Javanese", "jav", "jw"),
    ("ka", "Georgian", "geo", "kat"),
    ("kg", "Kongo", "kon"),
    ("ki", "Kikuyu", "kik", "gikuyu"),
    ("kj", "Kuanyama", "kua"),
    ("kk", "Kazakh", "kaz"),
    ("kl", "Greenlandic", "kal", "kalaallisut"),
    ("km", "Khmer", "khm", "cambodian"),
    ("kn", "Kannada", "kan"),
    ("ko", "Korean", "kor"),
    ("kr", "Kanuri", "kau"),
    ("ks", "Kashmiri", "kas"),
    ("ku", "Kurdish", "kur"),
    ("kv", "Komi", "kom"),
    ("kw", "Cornish", "cor"),
    ("ky", "Kyrgyz", "kir", "kirghiz"),
    ("la", "Latin", "lat"),
    ("lb", "Luxembourgish", "ltz"),
    ("lg", "Ganda", "lug", "luganda"),
    ("li", "Limburgish", "lim"),
    ("ln", "Lingala", "lin"),
    ("lo", "Lao", "lao"),
    ("lt", "Lithuanian", "lit"),
    ("lu", "Luba-Katanga", "lub"),
    ("lv", "Latvian", "lav"),
    ("mg", "Malagasy", "mlg"),
    ("mh", "Marshallese", "mah"),
    ("mi", "Maori", "mao", "mri"),
    ("mk", "Macedonian", "mac", "mkd"),
    ("ml", "Malayalam", "mal"),
    ("mn", "Mongolian", "mon"),
    ("mr", "Marathi", "mar"),
    ("mt", "Maltese", "mlt"),
    ("my", "Burmese", "bur", "mya", "myanmar"),
    ("na", "Nauru", "nau"),
    ("nb", "Norwegian Bokmal", "nob"),
    ("nd", "North Ndebele", "nde"),
    ("ne", "Nepali", "nep"),
    ("ng", "Ndonga", "ndo"),
    ("nl", "Dutch", "dut", "nld", "flemish"),
    ("nn", "Norwegian Nynorsk", "nno"),
    ("no", "Norwegian", "nor"),
    ("nr", "South Ndebele", "nbl"),
    ("nv", "Navajo", "nav"),
    ("ny", "Chichewa", "nya", "chewa", "nyanja"),
    ("oc", "Occitan", "oci"),
    ("oj", "Ojibwa", "oji"),
    ("om", "Oromo", "orm"),
    ("or", "Odia", "ori", "oriya"),
    ("os", "Ossetian", "oss"),
    ("pa", "Punjabi", "pan", "panjabi"),
    ("pi", "Pali", "pli"),
    ("pl", "Polish", "pol"),
    ("ps", "Pashto", "pus", "pushto"),
    ("pt", "Portuguese", "por"),
    ("qu", "Quechua", "que"),
    ("rm", "Romansh", "roh"),
    ("rn", "Rundi", "run", "kirundi"),
    ("ro", "Romanian", "rum", "ron", "moldovan"),
    ("ru", "Russian", "rus"),
    ("rw", "Kinyarwanda", "kin"),
    ("sa", "Sanskrit", "san"),
    ("sc", "Sardinian", "srd"),
    ("sd", "Sindhi", "snd"),
    ("se", "Northern Sami", "sme"),
    ("sg", "Sango", "sag"),
    ("si", "Sinhala", "sin", "sinhalese"),
    ("sk", "Slovak", "slo", "slk"),
    ("sl", "Slovenian", "slv"),
    ("sm", "Samoan", "smo"),
    ("sn", "Shona", "sna"),
    ("so", "Somali", "som"),
    ("sq", "Albanian", "alb", "sqi"),
    ("sr", "Serbian", "srp"),
    ("ss", "Swati", "ssw"),
    ("st", "Southern Sotho", "sot", "sesotho"),
    ("su", "Sundanese", "sun"),
    ("sv", "Swedish", "swe"),
    ("sw", "Swahili", "swa", "kiswahili"),
    ("te", "Telugu", "tel"),
    ("tg", "Tajik", "tgk"),
    ("th", "Thai", "tha"),
    ("ti", "Tigrinya", "tir"),
    ("tk", "Turkmen", "tuk"),
    ("tl", "Tagalog", "tgl"),
    ("tn", "Tswana", "tsn", "setswana"),
    ("to", "Tongan", "ton"),
    ("tr", "Turkish", "tur"),
    ("ts", "Tsonga", "tso"),
    ("tt", "Tatar", "tat"),
    ("tw", "Twi", "twi"),
    ("ty", "Tahitian", "tah"),
    ("ug", "Uyghur", "uig", "uighur"),
    ("uk", "Ukrainian", "ukr"),
    ("ur", "Urdu", "urd"),
    ("uz", "Uzbek", "uzb"),
    ("ve", "Venda", "ven"),
    ("vi", "Vietnamese", "vie"),
    ("vo", "Volapuk", "vol"),
    ("wa", "Walloon", "wln"),
    ("wo", "Wolof", "wol"),
    ("xh", "Xhosa", "xho"),
    ("yi", "Yiddish", "yid", "ji"),
    ("yo", "Yoruba", "yor"),
    ("za", "Zhuang", "zha"),
    ("zu", "Zulu", "zul"),
    # --- Philippines ---
    ("fil", "Filipino", "filipino"),
    ("ceb", "Cebuano", "bisaya", "binisaya"),
    ("ilo", "Ilocano", "iloko"),
    ("hil", "Hiligaynon", "ilonggo"),
    ("war", "Waray"),
    ("pam", "Kapampangan", "pampanga"),
    ("bcl", "Bikol", "bikolano"),
    ("pag", "Pangasinan"),
    # --- Indonesia / Malaysia regional ---
    ("min", "Minangkabau", "minang"),
    ("bug", "Buginese", "bugis"),
    ("ban", "Balinese", "bali"),
    ("ace", "Acehnese", "aceh"),
    ("bjn", "Banjar", "banjarese"),
    ("mad", "Madurese", "madura"),
    ("sas", "Sasak"),
    ("gor", "Gorontalo"),
    ("nij", "Ngaju"),
    ("bbc", "Batak Toba", "batak"),
    ("mak", "Makassarese", "makassar"),
    ("rej", "Rejang"),
    # --- mainland Southeast Asia ---
    ("shn", "Shan"),
    ("mnw", "Mon"),
    # --- South Asia ---
    ("kok", "Konkani", "gom"),
    ("bho", "Bhojpuri"),
    ("mai", "Maithili"),
    ("mag", "Magahi"),
    ("awa", "Awadhi"),
    ("hne", "Chhattisgarhi"),
    ("raj", "Rajasthani"),
    ("sat", "Santali"),
    ("mni", "Manipuri", "meitei"),
    ("lus", "Mizo", "lushai"),
    ("brx", "Bodo"),
    ("doi", "Dogri"),
    ("new", "Newari", "nepal bhasa"),
    ("syl", "Sylheti"),
    ("kha", "Khasi"),
    ("pnb", "Western Punjabi", "lahnda"),
    ("skr", "Saraiki"),
    ("bal", "Balochi", "balochi"),
    ("ckb", "Central Kurdish", "sorani"),
    ("prs", "Dari"),
    # --- Arabic varieties ---
    ("arz", "Arabic (Egyptian)"),
    ("ary", "Arabic (Moroccan)", "darija"),
    ("apc", "Arabic (Levantine)"),
    ("acm", "Arabic (Iraqi)"),
    ("afb", "Arabic (Gulf)"),
    ("aeb", "Arabic (Tunisian)"),
    # --- Africa ---
    ("nso", "Northern Sotho", "sepedi", "pedi"),
    ("bem", "Bemba"),
    ("luo", "Dholuo"),
    ("kam", "Kamba"),
    ("mer", "Meru"),
    ("tiv", "Tiv"),
    ("efi", "Efik"),
    ("ibb", "Ibibio"),
    ("kri", "Krio"),
    ("mos", "Mooré", "moore", "mossi"),
    ("dyu", "Dyula", "jula"),
    ("sus", "Susu"),
    ("men", "Mende"),
    ("tem", "Temne"),
    ("vai", "Vai"),
    ("kbp", "Kabiye"),
    ("gaa", "Ga"),
    ("fat", "Fante"),
    ("lua", "Luba-Lulua"),
    ("kmb", "Kimbundu"),
    ("umb", "Umbundu"),
    ("tum", "Tumbuka"),
    ("loz", "Lozi"),
    ("toi", "Tonga (Zambia)"),
)

LANG_DISPLAY = {code: name for code, name, *_ in LANGUAGE_TABLE}


def _build_lang_aliases() -> dict:
    """code/name/alias -> canonical code, first definition winning."""
    out = {}
    for code, name, *aliases in LANGUAGE_TABLE:
        for key in (code, name.lower(), *aliases):
            out.setdefault(str(key).strip().lower(), code)
    return out


LANG_ALIASES = _build_lang_aliases()


def norm_lang(value: str) -> str:
    """Map whatever a backend said onto a canonical short code."""
    if not value:
        return ""
    v = str(value).strip().lower().replace("_", "-")
    # try the whole tag first so 'zh-yue' means Cantonese, then the base
    # subtag so script/region tags like 'zh-Hant' and 'ms-MY' still resolve
    if v in LANG_ALIASES:
        return LANG_ALIASES[v]
    base = v.split("-")[0]
    return LANG_ALIASES.get(base, base)


def langs_agree(detected: str, expected: list) -> bool:
    d = norm_lang(detected)
    if not d:
        return False
    for e in expected:
        n = norm_lang(e)
        if not n:
            continue
        if d == n:
            return True
        # Cantonese and Mandarin both surface as generic "zh" from some models
        if {d, n} <= {"zh", "yue", "nan"}:
            return True
    return False


# Any backend is described by three things: a wire protocol ("kind"), an
# endpoint URL and a model id -- plus an optional token. "qwen"/"openai"/
# "custom" all speak the OpenAI /v1/audio/transcriptions shape.
BACKEND_KINDS = {
    "qwen": "openai",
    "openai": "openai",
    "custom": "openai",
    "elevenlabs": "elevenlabs",
    "revolab": "revolab",
    "deepgram": "deepgram",
    "inworld": "inworld",
    "local": "local",
}

# Providers that bill per request, so a run says so before it starts
METERED_PROTOCOLS = {"elevenlabs": "ElevenLabs", "revolab": "RevoLab",
                     "deepgram": "Deepgram", "inworld": "Inworld"}

# protocol -> (default endpoint, default model, default key variable)
PROTOCOL_DEFAULTS = {
    "elevenlabs": (ELEVEN_STT_URL, "scribe_v1", "ELEVENLABS_API_KEY"),
    "revolab": (REVOLAB_STT_URL, REVOLAB_DEFAULT_MODEL, REVOLAB_KEY_ENV),
    "deepgram": (DEEPGRAM_STT_URL, DEEPGRAM_DEFAULT_MODEL, DEEPGRAM_KEY_ENV),
    "inworld": (INWORLD_STT_URL, INWORLD_DEFAULT_MODEL, INWORLD_KEY_ENV),
    "local": (LOCAL_ENDPOINT, "small", ""),
}


def backend_kind(args) -> str:
    return BACKEND_KINDS.get(getattr(args, "backend", "qwen"), "openai")


def backend_model(args) -> str:
    """The model id actually sent, whichever backend is selected."""
    kind = backend_kind(args)
    if kind == "elevenlabs":
        model = getattr(args, "eleven_model", "") or getattr(args, "model", "")
        return model if model in ELEVEN_STT_MODELS else (
            getattr(args, "eleven_model", "") or "scribe_v1")
    if kind == "revolab":
        model = getattr(args, "revolab_model", "") or getattr(args, "model", "")
        return model if model in REVOLAB_STT_MODELS else (
            getattr(args, "revolab_model", "") or REVOLAB_DEFAULT_MODEL)
    if kind == "deepgram":
        # Deepgram's catalogue is large and moves, so any id is passed through
        return (getattr(args, "deepgram_model", "") or getattr(args, "model", "")
                or DEEPGRAM_DEFAULT_MODEL)
    if kind == "inworld":
        model = getattr(args, "inworld_model", "") or getattr(args, "model", "")
        return model if model.startswith("inworld/") else INWORLD_DEFAULT_MODEL
    if kind == "local":
        model = getattr(args, "model", "")
        return model if model in LOCAL_MODELS else "small"
    return getattr(args, "model", "") or DEFAULT_MODEL


def resolve_endpoint(args) -> str:
    """Explicit --api wins; otherwise the default for the chosen backend."""
    api = (getattr(args, "api", "") or "").strip()
    kind = backend_kind(args)
    # don't post audio to the Qwen URL just because it is the global default
    if kind in PROTOCOL_DEFAULTS and (not api or api == DEFAULT_API):
        return PROTOCOL_DEFAULTS[kind][0]
    return api or DEFAULT_API


# --------------------------------------------------------------------------
# API keys: one gateway may hold several, and a dead key rotates to the next
#
# Providers hand out per-key quotas, so the useful unit of failover is not only
# "another endpoint" but "another key on the same endpoint". A key that answers
# 401/403/429 is parked for a cooldown and the next key is tried immediately,
# before the chain gives up on this gateway. Keys are only ever identified in
# logs by a short digest, never printed.
# --------------------------------------------------------------------------
KEY_ERROR_HTTP = (401, 402, 403, 429)
DEFAULT_KEY_COOLDOWN = 900.0
_KEY_LOCK = threading.Lock()
_PARKED_KEYS: dict = {}          # digest -> monotonic deadline
_KEY_SEPARATORS = re.compile(r"[,;\s]+")


def _split_keys(value) -> list:
    """Accept 'a,b', 'a b', or a list; keys never contain these separators."""
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        items = []
        for entry in value:
            items.extend(_split_keys(entry))
        return items
    return [part for part in _KEY_SEPARATORS.split(str(value).strip()) if part]


def key_digest(token: str) -> str:
    return hashlib.sha256((token or "").encode("utf-8")).hexdigest()[:10]


def token_env_names(args) -> list:
    """Environment variables to read keys from, in order."""
    names = _split_keys(getattr(args, "token_env", ""))
    if names:
        return names
    kind = backend_kind(args)
    per_protocol = {"elevenlabs": "eleven_key_env", "revolab": "revolab_key_env",
                    "deepgram": "deepgram_key_env", "inworld": "inworld_key_env"}
    if kind in per_protocol:
        return _split_keys(getattr(args, per_protocol[kind], "")
                           or PROTOCOL_DEFAULTS[kind][2])
    return []


def token_sources(args) -> list:
    """Every configured key as (source label, key), de-duplicated, in order."""
    out, seen = [], set()

    def add(label: str, value: str) -> None:
        value = (value or "").strip()
        if not value or value in seen:
            return
        seen.add(value)
        out.append((label, value))

    inline = _split_keys(getattr(args, "token", ""))
    for index, value in enumerate(inline, 1):
        add("typed" if index == 1 else f"typed #{index}", value)
    for index, value in enumerate(_split_keys(getattr(args, "tokens", None)),
                                  len(inline) + 1):
        add(f"typed #{index}", value)
    for name in token_env_names(args):
        for index, value in enumerate(_split_keys(os.environ.get(name, "")), 1):
            add(f"${name}" if index == 1 else f"${name} #{index}", value)
    return out


# Per-key bookkeeping. Providers meter differently, so a key carries its own
# allowance and unit, and usage is accumulated from raw counters (requests,
# audio seconds, transcript characters) so changing the unit later still makes
# sense. The file is keyed by digest and therefore holds no secrets.
KEY_UNITS = ("minutes", "seconds", "hours", "requests", "characters", "tokens")
KEY_UNIT_HELP = {
    "minutes": "audio minutes sent",
    "seconds": "audio seconds sent",
    "hours": "audio hours sent",
    "requests": "number of clips sent",
    "characters": "transcript characters returned",
    "tokens": "estimated tokens (transcript characters / 4)",
}
KEY_STATE_FILE = "key_usage.json"
KEY_INVALID_HTTP = (401, 403)        # wrong or revoked: do not retry it
KEY_QUOTA_HTTP = (402, 429)          # out of allowance: retry after a cooldown
_KEY_STATES: dict = {}
_KEY_INFLIGHT: dict = {}             # digest -> what this key is doing now
_KEY_STATE_PATH: Path | None = None
_KEY_STATE_LOADED = False
_KEY_STATE_STAMP = None              # signature of the file we last read/wrote
_KEY_STATUS_RANK = {"active": 0, "quota": 1, "invalid": 2}


def key_state_path() -> Path:
    return _KEY_STATE_PATH or Path(DEFAULT_SOURCE_DIR) / KEY_STATE_FILE


def set_key_state_path(models_file) -> None:
    """Keep key bookkeeping beside the models file it belongs to."""
    global _KEY_STATE_PATH, _KEY_STATE_LOADED
    parent = Path(models_file).parent if models_file else Path(DEFAULT_SOURCE_DIR)
    new_path = parent / KEY_STATE_FILE
    with _KEY_LOCK:
        if new_path != _KEY_STATE_PATH:
            _KEY_STATE_PATH = new_path
            _KEY_STATE_LOADED = False


def _blank_key_state() -> dict:
    return {"label": "", "unit": "minutes", "limit": 0.0, "requests": 0,
            "seconds": 0.0, "chars": 0, "tokens": 0, "status": "active",
            "last_error": "", "parked_until_utc": "", "first_used_utc": "",
            "last_used_utc": ""}


def _key_file_signature(path: Path):
    try:
        stat = path.stat()
        return (stat.st_mtime_ns, stat.st_size)
    except OSError:
        return None


def load_key_states(force: bool = False) -> dict:
    """Current key bookkeeping, re-read whenever the file changed underneath.

    Another window or a command-line run writes the same file, so usage stays
    live across processes. Counters only ever grow, so a reload reconciles by
    taking the larger value; configuration comes from the file and the more
    restrictive status wins. Simultaneous writers can still undercount, which
    is why the file is a guard rail rather than a bill.
    """
    global _KEY_STATE_LOADED, _KEY_STATE_STAMP
    path = key_state_path()
    signature = _key_file_signature(path)
    with _KEY_LOCK:
        if _KEY_STATE_LOADED and not force and signature == _KEY_STATE_STAMP:
            return _KEY_STATES
    data = {}
    if path.exists():
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
            data = raw.get("keys", raw) if isinstance(raw, dict) else {}
        except (json.JSONDecodeError, OSError) as exc:
            log(f"could not read {path} ({exc}); keeping the usage in memory")
            data = {}
    with _KEY_LOCK:
        for digest, entry in (data or {}).items():
            if not isinstance(entry, dict):
                continue
            incoming = _blank_key_state()
            incoming.update({k: v for k, v in entry.items() if k in incoming})
            if incoming["unit"] not in KEY_UNITS:
                incoming["unit"] = "minutes"
            current = _KEY_STATES.get(str(digest))
            if current is None:
                _KEY_STATES[str(digest)] = incoming
                continue
            for counter in ("requests", "seconds", "chars", "tokens"):
                current[counter] = max(current.get(counter) or 0,
                                       incoming.get(counter) or 0)
            for field in ("label", "limit", "unit"):
                current[field] = incoming[field]
            if (_KEY_STATUS_RANK.get(incoming["status"], 0)
                    > _KEY_STATUS_RANK.get(current["status"], 0)):
                current["status"] = incoming["status"]
                current["last_error"] = incoming["last_error"]
                current["parked_until_utc"] = incoming["parked_until_utc"]
            for stamp in ("first_used_utc", "last_used_utc"):
                current[stamp] = max(str(current.get(stamp) or ""),
                                     str(incoming.get(stamp) or ""))
        _KEY_STATE_LOADED = True
        _KEY_STATE_STAMP = signature
        return _KEY_STATES


def save_key_states() -> None:
    global _KEY_STATE_STAMP
    path = key_state_path()
    with _KEY_LOCK:
        payload = {
            "_comment": [
                "Per-API-key allowance and usage for radio_dataset.py.",
                "Keys are identified by a short digest only: this file holds",
                "no secrets and is safe to keep or share.",
                "limit/unit  the allowance you bought (0 = unmetered).",
                "requests/seconds/chars  raw counters usage is derived from.",
                "status      active, quota (cooling), or invalid (rejected).",
            ],
            "keys": copy.deepcopy(_KEY_STATES),
        }
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(f".{os.getpid()}.json.tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                       encoding="utf-8")
        shutil.move(str(tmp), str(path))
        # remember our own write, so it is not mistaken for someone else's
        with _KEY_LOCK:
            _KEY_STATE_STAMP = _key_file_signature(path)
    except OSError as exc:
        log(f"could not save key usage to {path} ({exc})")


def key_state(token: str, create: bool = True) -> dict:
    """The bookkeeping record for one key, created on first sight."""
    load_key_states()
    digest = key_digest(token)
    with _KEY_LOCK:
        state = _KEY_STATES.get(digest)
        if state is None and create:
            state = _blank_key_state()
            _KEY_STATES[digest] = state
        return state if state is not None else _blank_key_state()


def key_usage(state: dict) -> float:
    """Usage so far, expressed in the key's own unit."""
    unit = state.get("unit", "minutes")
    seconds = float(state.get("seconds") or 0)
    if unit == "seconds":
        return seconds
    if unit == "minutes":
        return seconds / 60.0
    if unit == "hours":
        return seconds / 3600.0
    if unit == "requests":
        return float(state.get("requests") or 0)
    if unit == "characters":
        return float(state.get("chars") or 0)
    if unit == "tokens":
        # a provider that reports real token counts beats the estimate
        reported = float(state.get("tokens") or 0)
        return reported if reported > 0 else float(state.get("chars") or 0) / 4.0
    return seconds / 60.0


def key_remaining(state: dict):
    """Allowance left, or None when the key is unmetered."""
    limit = float(state.get("limit") or 0)
    if limit <= 0:
        return None
    return limit - key_usage(state)


def _parked_seconds_left(state: dict) -> float:
    stamp = str(state.get("parked_until_utc") or "")
    if not stamp:
        return 0.0
    try:
        until = datetime.fromisoformat(stamp)
    except ValueError:
        return 0.0
    if until.tzinfo is None:
        until = until.replace(tzinfo=timezone.utc)
    return max(0.0, (until - utcnow()).total_seconds())


def key_status(token: str) -> tuple:
    """(status, detail) for one key: active / quota / invalid / exhausted."""
    state = key_state(token, create=False)
    if state.get("status") == "invalid":
        return "invalid", str(state.get("last_error") or "rejected")
    remaining = key_remaining(state)
    if remaining is not None and remaining <= 0:
        return "exhausted", f"allowance of {state['limit']:g} {state['unit']} used up"
    left = _parked_seconds_left(state)
    if left > 0:
        return "quota", f"cooling for {left:.0f}s"
    return "active", ""


def key_available(token: str) -> bool:
    return key_status(token)[0] == "active"


def key_parked_for(token: str) -> float:
    """Seconds until an unavailable key may be retried, 0 when it is usable."""
    if not token:
        return 0.0
    status, _ = key_status(token)
    if status == "active":
        return 0.0
    if status == "quota":
        return _parked_seconds_left(key_state(token, create=False))
    return float("inf")          # invalid or exhausted: not a waiting game


def park_key(token: str, cooldown: float, why: str = "") -> None:
    """Mark a key out of allowance for a while."""
    if not token:
        return
    state = key_state(token)
    with _KEY_LOCK:
        state["status"] = "quota"
        state["last_error"] = why
        state["parked_until_utc"] = (
            utcnow() + timedelta(seconds=max(1.0, float(cooldown)))
        ).isoformat(timespec="seconds")
    save_key_states()
    log(f"[KEY ] key {key_digest(token)} out of allowance, resting "
        f"{max(1.0, cooldown):.0f}s" + (f" ({why})" if why else ""), level=0)


def disable_key(token: str, why: str = "") -> None:
    """Mark a key as rejected so nothing tries it again until re-enabled."""
    if not token:
        return
    state = key_state(token)
    with _KEY_LOCK:
        state["status"] = "invalid"
        state["last_error"] = why
        state["parked_until_utc"] = ""
    save_key_states()
    log(f"[KEY ] key {key_digest(token)} disabled and skipped from now on"
        + (f" ({why})" if why else ""), level=0)


def enable_key_digest(digest: str) -> bool:
    """Undo disable/quota for one key, after the user fixed or renewed it."""
    load_key_states()
    with _KEY_LOCK:
        state = _KEY_STATES.get(digest)
        if state is None:
            return False
        state["status"] = "active"
        state["last_error"] = ""
        state["parked_until_utc"] = ""
    save_key_states()
    return True


def reset_key_usage(digest: str) -> bool:
    """Zero the counters, e.g. when the provider's billing period rolls over."""
    load_key_states()
    with _KEY_LOCK:
        state = _KEY_STATES.get(digest)
        if state is None:
            return False
        state.update({"requests": 0, "seconds": 0.0, "chars": 0, "tokens": 0,
                      "status": "active", "parked_until_utc": "",
                      "last_error": ""})
    save_key_states()
    return True


def set_key_allowance(digest: str, limit: float, unit: str,
                      label: str = None) -> bool:
    """Record what this key is allowed to spend, and in which unit."""
    load_key_states()
    if unit not in KEY_UNITS:
        raise ValueError(f"unit must be one of: {', '.join(KEY_UNITS)}")
    with _KEY_LOCK:
        state = _KEY_STATES.setdefault(digest, _blank_key_state())
        state["limit"] = max(0.0, float(limit))
        state["unit"] = unit
        if label is not None:
            state["label"] = str(label)
    save_key_states()
    return True


def record_key_success(token: str, seconds: float, chars: int,
                       tokens: float = None) -> None:
    """Add one successful request to a key's counters.

    tokens is the provider's own count when it reports one, which replaces the
    characters/4 estimate for keys metered in tokens.
    """
    if not token:
        return
    state = key_state(token)
    stamp = utcnow().isoformat(timespec="seconds")
    with _KEY_LOCK:
        state["requests"] = int(state.get("requests") or 0) + 1
        state["seconds"] = float(state.get("seconds") or 0) + max(
            0.0, float(seconds or 0))
        state["chars"] = int(state.get("chars") or 0) + max(0, int(chars))
        if tokens:
            state["tokens"] = int(state.get("tokens") or 0) + max(0, int(tokens))
        state["last_used_utc"] = stamp
        if not state.get("first_used_utc"):
            state["first_used_utc"] = stamp
        if state.get("status") == "quota" and not _parked_seconds_left(state):
            state["status"] = "active"
            state["parked_until_utc"] = ""
    remaining = key_remaining(state)
    if remaining is not None and remaining <= 0:
        log(f"[KEY ] key {key_digest(token)} has used its "
            f"{state['limit']:g} {state['unit']} allowance", level=0)
    save_key_states()


def set_key_inflight(token: str, task: str) -> None:
    """Remember what a key is working on, for the live status view."""
    digest = key_digest(token) if token else ""
    if not digest:
        return
    with _KEY_LOCK:
        if task:
            _KEY_INFLIGHT[digest] = (task, time.monotonic())
        else:
            _KEY_INFLIGHT.pop(digest, None)


def key_inflight(token: str) -> str:
    with _KEY_LOCK:
        entry = _KEY_INFLIGHT.get(key_digest(token) if token else "")
    if not entry:
        return ""
    task, started = entry
    return f"{task} ({time.monotonic() - started:.0f}s)"


def usable_token_sources(args) -> list:
    """Configured keys that are usable right now, in order."""
    return [(label, token) for label, token in token_sources(args)
            if key_available(token)]


def resolve_token(args) -> str:
    """The key a request should use now: the first configured, usable one."""
    usable = usable_token_sources(args)
    return usable[0][1] if usable else ""


def key_wait_summary(args) -> str:
    """Why every key is unavailable, for an actionable error message."""
    blocked = []
    for label, token in token_sources(args):
        status, detail = key_status(token)
        if status != "active":
            blocked.append((label, status, detail))
    if not blocked:
        return ""
    counts: dict = {}
    for _, status, _ in blocked:
        counts[status] = counts.get(status, 0) + 1
    summary = ", ".join(f"{count} {status}" for status, count
                        in sorted(counts.items()))
    waits = [_parked_seconds_left(key_state(token, create=False))
             for _, token in token_sources(args)
             if key_status(token)[0] == "quota"]
    when = (f"; the first retry is in {min(waits):.0f}s" if waits
            else "; fix or replace them on the API keys page")
    return f"all {len(blocked)} key(s) unavailable ({summary}){when}"


def key_report(profiles: list) -> list:
    """One row per configured key, for the API Keys view and `keys` command."""
    load_key_states()
    rows, seen = [], set()
    for profile in profiles or []:
        args = apply_profile(argparse.Namespace(), dict(profile))
        for position, (label, token) in enumerate(token_sources(args), 1):
            digest = key_digest(token)
            if (profile.get("id"), digest) in seen:
                continue
            seen.add((profile.get("id"), digest))
            state = key_state(token, create=False)
            status, detail = key_status(token)
            remaining = key_remaining(state)
            rows.append({
                "profile_id": profile.get("id", ""),
                "profile_label": profile.get("label", ""),
                "position": position,
                "digest": digest,
                "source": label,
                "name": state.get("label") or "",
                "status": status,
                "detail": detail,
                "doing": key_inflight(token),
                "unit": state.get("unit", "minutes"),
                "limit": float(state.get("limit") or 0),
                "used": key_usage(state),
                "remaining": remaining,
                "requests": int(state.get("requests") or 0),
                "seconds": float(state.get("seconds") or 0),
                "chars": int(state.get("chars") or 0),
                "last_used_utc": state.get("last_used_utc", ""),
                "last_error": state.get("last_error", ""),
            })
    return rows


def _send_with_key_rotation(args, attempt, require_key: bool = True,
                            task: str = ""):
    """Run attempt(key) over the usable keys, retiring the bad ones.

    A rejected key is disabled immediately and a key out of allowance is rested,
    so later clips skip it without waiting. Returns (response, key).
    """
    sources = usable_token_sources(args)
    if not sources:
        if not require_key and not token_sources(args):
            return attempt(""), ""
        detail = key_wait_summary(args)
        names = token_env_names(args)
        hint = (f"add one on the Models page, pass --token, or set "
                f"${' / $'.join(names)}" if names
                else "add one on the Models page or pass --token")
        raise RuntimeError(detail or f"no API key: {hint}")

    cooldown = float(getattr(args, "key_cooldown", DEFAULT_KEY_COOLDOWN)
                     or DEFAULT_KEY_COOLDOWN)
    response = None
    for index, (label, token) in enumerate(sources, 1):
        set_key_inflight(token, task)
        try:
            response = attempt(token)
        finally:
            set_key_inflight(token, "")
        if response.status_code not in KEY_ERROR_HTTP:
            if index > 1:
                log(f"[KEY ] switched to key {index}/{len(sources)} ({label})",
                    level=1)
            return response, token
        why = f"HTTP {response.status_code} from {label}"
        if response.status_code in KEY_INVALID_HTTP:
            disable_key(token, why)
        else:
            park_key(token, cooldown, why)
        if index < len(sources):
            log(f"[KEY ] {label} rejected (HTTP {response.status_code}); "
                f"trying the next key", level=0)
    return response, ""


def _api_error(resp) -> str:
    """Surface the service's own message; far more useful than the status."""
    try:
        payload = resp.json()
        detail = payload.get("detail", payload.get("error", payload))
        return json.dumps(detail, ensure_ascii=False)[:300]
    except ValueError:
        return (resp.text or "")[:300]


WORD_TIMESTAMP_MODES = ("auto", "openai", "off")
_TIMESTAMP_CAPABILITY_LOCK = threading.Lock()
_TIMESTAMP_UNSUPPORTED = set()


def word_timestamp_mode(args) -> str:
    if not getattr(args, "save_word_timings", True):
        return "off"
    mode = str(getattr(args, "word_timestamps", "auto") or "auto").lower()
    return mode if mode in WORD_TIMESTAMP_MODES else "auto"


def _timing_number(item: dict, seconds_keys: tuple, millis_keys: tuple):
    for key in seconds_keys:
        if key in item and item[key] not in (None, ""):
            try:
                value = float(item[key])
                return value if math.isfinite(value) else None
            except (TypeError, ValueError):
                return None
    for key in millis_keys:
        if key in item and item[key] not in (None, ""):
            try:
                value = float(item[key]) / 1000.0
                return value if math.isfinite(value) else None
            except (TypeError, ValueError):
                return None
    return None


def normalize_word_timings(items) -> list:
    """Normalize provider word objects to word/start/end seconds."""
    out = []
    if not isinstance(items, list):
        return out
    for item in items:
        if not isinstance(item, dict):
            continue
        item_type = str(item.get("type") or "word").lower()
        if item_type not in ("word", "token"):
            continue
        # punctuated_word is Deepgram's smart-formatted spelling of the word
        text = str(item.get("punctuated_word") or item.get("word")
                   or item.get("text") or item.get("token") or "").strip()
        start = _timing_number(
            item, ("start", "start_time", "start_sec", "start_seconds"),
            ("start_ms", "start_milliseconds", "startTimeMs", "startMs"))
        end = _timing_number(
            item, ("end", "end_time", "end_sec", "end_seconds"),
            ("end_ms", "end_milliseconds", "endTimeMs", "endMs"))
        if not text or start is None or end is None or start < 0 or end < start:
            continue
        word = {"word": text, "start": round(start, 4), "end": round(end, 4)}
        for source, target in (("speaker_id", "speaker"),
                               ("speaker", "speaker"),
                               ("confidence", "confidence"),
                               ("score", "confidence"),
                               ("probability", "confidence")):
            if source in item and item[source] not in (None, ""):
                word.setdefault(target, item[source])
        out.append(word)
    return out


def extract_word_timings(payload: dict) -> tuple[list, str]:
    """Read common OpenAI/Qwen/aligner response shapes."""
    if not isinstance(payload, dict):
        return [], ""
    sources = [
        ("response.words", payload.get("words")),
        ("response.word_timestamps", payload.get("word_timestamps")),
        ("response.timestamps", payload.get("timestamps")),
    ]
    segment_words = []
    for segment in payload.get("segments") or []:
        if isinstance(segment, dict):
            segment_words.extend(segment.get("words") or [])
    sources.append(("response.segments[].words", segment_words))

    alignment = payload.get("alignment")
    if isinstance(alignment, dict):
        texts = alignment.get("words") or alignment.get("text") or []
        starts = alignment.get("word_start_times") or alignment.get("starts") or []
        ends = alignment.get("word_end_times") or alignment.get("ends") or []
        if isinstance(texts, list) and isinstance(starts, list) and isinstance(ends, list):
            sources.append(("response.alignment", [
                {"word": text, "start": start, "end": end}
                for text, start, end in zip(texts, starts, ends)
            ]))

    for source, raw in sources:
        words = normalize_word_timings(raw)
        if words:
            return words, source
    return [], ""


def _timestamp_fields_rejected(resp) -> bool:
    if resp.status_code not in (400, 422):
        return False
    detail = _api_error(resp).lower()
    field_words = ("timestamp", "granular", "response_format", "verbose_json")
    rejection_words = ("unknown", "unexpected", "unsupported", "extra", "invalid")
    return (any(word in detail for word in field_words)
            and any(word in detail for word in rejection_words))


def _transcribe_openai(path: Path, args, session: requests.Session) -> dict:
    """OpenAI-compatible transcription with optional word timestamps.

    In auto mode an endpoint that explicitly rejects OpenAI's timestamp fields
    is retried once without them and remembered for the rest of this process.
    Explicit `openai` mode does not downgrade silently.
    """
    endpoint = resolve_endpoint(args)
    model = backend_model(args)
    mode = word_timestamp_mode(args)
    capability_key = (endpoint, model)
    with _TIMESTAMP_CAPABILITY_LOCK:
        known_unsupported = capability_key in _TIMESTAMP_UNSUPPORTED
    request_timestamps = mode == "openai" or (mode == "auto" and not known_unsupported)

    base_data = {"model": model}
    if getattr(args, "send_language", "auto") not in ("auto", "", None):
        base_data["language"] = args.send_language

    def post(include_timestamps: bool, token: str):
        data = dict(base_data)
        if include_timestamps:
            data["response_format"] = "verbose_json"
            data["timestamp_granularities[]"] = "word"
        headers = {"Authorization": f"Bearer {token}"} if token else {}
        with path.open("rb") as fh:
            files = {"file": (path.name, fh, "audio/wav")}
            return session.post(endpoint, data=data, files=files, headers=headers,
                                timeout=args.timeout)

    # an unauthenticated self-hosted gateway is normal here, so keys are optional
    resp, used_key = _send_with_key_rotation(
        args, lambda token: post(request_timestamps, token),
        require_key=False, task=path.name)
    downgraded = known_unsupported and mode == "auto"
    if (resp.status_code >= 400 and request_timestamps and mode == "auto"
            and _timestamp_fields_rejected(resp)):
        with _TIMESTAMP_CAPABILITY_LOCK:
            _TIMESTAMP_UNSUPPORTED.add(capability_key)
        downgraded = True
        resp, used_key = _send_with_key_rotation(
            args, lambda token: post(False, token), require_key=False,
            task=path.name)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {_api_error(resp)}")
    try:
        payload = resp.json()
    except ValueError:
        payload = {"text": resp.text}

    words, source = extract_word_timings(payload)
    if words:
        timing_status = "available"
    elif mode == "off":
        timing_status = "not_requested"
    elif downgraded:
        timing_status = "unsupported_parameters"
    else:
        timing_status = "not_returned"

    text = (payload.get("text") or "").strip()
    # OpenRouter and verbose_json responses report the audio they charged for,
    # and OpenRouter also reports real token counts
    usage = payload.get("usage") if isinstance(payload.get("usage"), dict) else {}
    provider_seconds = (_finite(payload.get("duration"))
                        or _finite(usage.get("seconds")))
    reported_tokens = _finite(usage.get("total_tokens"))
    record_key_success(used_key, provider_seconds or _wav_duration(path),
                       len(text), tokens=reported_tokens)
    return {
        "text": text,
        "lang": (payload.get("lang") or payload.get("language") or "").strip().lower(),
        "lang_prob": payload.get("language_probability"),
        "provider_duration_sec": provider_seconds,
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": timing_status,
        "word_timing_mode": mode,
        "word_timing_source": source,
        "timestamp_request_fallback": bool(downgraded),
        "backend": getattr(args, "backend", "qwen"),
        "model": model,
        "endpoint": endpoint,
    }


def _transcribe_elevenlabs(path: Path, args, session: requests.Session) -> dict:
    """ElevenLabs Scribe. Returns word-level timings as a bonus."""
    endpoint = resolve_endpoint(args)
    model = backend_model(args)
    data = {"model_id": model}
    if getattr(args, "send_language", "auto") not in ("auto", "", None):
        data["language_code"] = args.send_language
    if getattr(args, "eleven_diarize", False):
        data["diarize"] = "true"

    def post(token: str):
        with path.open("rb") as fh:
            files = {"file": (path.name, fh, "audio/wav")}
            return session.post(endpoint, headers={"xi-api-key": token},
                                data=data, files=files, timeout=args.timeout)

    resp, used_key = _send_with_key_rotation(args, post, task=path.name)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {_api_error(resp)}")
    payload = resp.json()
    text = (payload.get("text") or "").strip()
    record_key_success(used_key, _wav_duration(path), len(text))
    words = normalize_word_timings(payload.get("words") or [])
    return {
        "text": text,
        "lang": (payload.get("language_code") or "").strip().lower(),
        "lang_prob": payload.get("language_probability"),
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": "available" if words else "not_returned",
        "word_timing_mode": "provider",
        "word_timing_source": "elevenlabs.words" if words else "",
        "timestamp_request_fallback": False,
        "backend": getattr(args, "backend", "elevenlabs"),
        "model": model,
        "endpoint": endpoint,
    }


def _finite(value):
    """float(value) when it is a real finite number, else None."""
    if isinstance(value, bool) or value in (None, ""):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _transcribe_revolab(path: Path, args, session: requests.Session) -> dict:
    """RevoLab Aisyah speech-to-text over the native /v1/stt endpoint.

    The documented request is a multipart POST carrying `file`, an optional
    `model` (aisyah-1.0-pro / aisyah-1.0-flash) and an optional `language`
    hint, authorised with `Authorization: Bearer <key>`. The default JSON
    answer carries text, language, duration_s, confidence and latency_ms.

    `confidence` is documented as transcript confidence, so it is stored
    separately from asr_lang_prob (language-detection confidence). Word-level
    timestamps are not part of the documented native response and OpenAI's
    timestamp request fields do not apply here, so none are requested; any
    timings a response does carry are still normalised and kept.
    Reference: https://docs.revolab.ai/api/stt and https://docs.revolab.ai/models
    """
    endpoint = resolve_endpoint(args)
    model = backend_model(args)
    data = {"model": model}
    if getattr(args, "send_language", "auto") not in ("auto", "", None):
        data["language"] = args.send_language

    def post(token: str):
        with path.open("rb") as fh:
            files = {"file": (path.name, fh, "audio/wav")}
            return session.post(endpoint,
                                headers={"Authorization": f"Bearer {token}"},
                                data=data, files=files, timeout=args.timeout)

    resp, used_key = _send_with_key_rotation(args, post, task=path.name)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {_api_error(resp)}")
    try:
        payload = resp.json()
    except ValueError:
        payload = {"text": resp.text}

    text = (payload.get("text") or "").strip()
    record_key_success(used_key, _finite(payload.get("duration_s"))
                       or _wav_duration(path), len(text))
    words, source = extract_word_timings(payload)
    if words:
        timing_status = "available"
    elif word_timestamp_mode(args) == "off":
        timing_status = "not_requested"
    else:
        # native /v1/stt documents no word-level timing fields
        timing_status = "unsupported_provider"
    return {
        "text": text,
        "lang": (payload.get("language") or "").strip().lower(),
        "lang_prob": None,
        "confidence": _finite(payload.get("confidence")),
        "provider_duration_sec": _finite(payload.get("duration_s")),
        "provider_latency_ms": _finite(payload.get("latency_ms")),
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": timing_status,
        "word_timing_mode": "provider",
        "word_timing_source": source,
        "timestamp_request_fallback": False,
        "backend": getattr(args, "backend", "revolab"),
        "model": model,
        "endpoint": endpoint,
    }


def _transcribe_deepgram(path: Path, args, session: requests.Session) -> dict:
    """Deepgram pre-recorded audio: the clip is the body, options are query.

    Documented contract: POST the raw audio with its own content type and a
    key sent as `Authorization: Token ...`; features such as the model,
    smart formatting and language detection ride in the query string. The
    answer carries the transcript, its confidence, word timings, the detected
    language and the audio duration.
      https://developers.deepgram.com/docs/models
      https://developers.deepgram.com/docs/language-detection
    """
    endpoint = resolve_endpoint(args)
    model = backend_model(args)
    params = {"model": model}
    if getattr(args, "deepgram_smart_format", True):
        params["smart_format"] = "true"
    hint = getattr(args, "send_language", "auto")
    if hint not in ("auto", "", None):
        params["language"] = hint
    else:
        # no hint: ask Deepgram which language it heard
        params["detect_language"] = "true"
    if getattr(args, "deepgram_diarize", False):
        params["diarize"] = "true"

    def post(token: str):
        with path.open("rb") as fh:
            return session.post(endpoint, params=params, data=fh.read(),
                                headers={"Authorization": f"Token {token}",
                                         "Content-Type": "audio/wav"},
                                timeout=args.timeout)

    resp, used_key = _send_with_key_rotation(args, post, task=path.name)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {_api_error(resp)}")
    payload = resp.json()

    results = payload.get("results") if isinstance(payload, dict) else {}
    channels = (results or {}).get("channels") or []
    channel = channels[0] if isinstance(channels, list) and channels else {}
    alternatives = channel.get("alternatives") or []
    best = alternatives[0] if isinstance(alternatives, list) and alternatives else {}
    metadata = payload.get("metadata") if isinstance(payload, dict) else {}

    text = str(best.get("transcript") or "").strip()
    words = normalize_word_timings(best.get("words") or [])
    duration = _finite((metadata or {}).get("duration"))
    record_key_success(used_key, duration or _wav_duration(path), len(text))
    mode = word_timestamp_mode(args)
    return {
        "text": text,
        "lang": str(channel.get("detected_language") or "").strip().lower(),
        "lang_prob": _finite(channel.get("language_confidence")),
        "confidence": _finite(best.get("confidence")),
        "provider_duration_sec": duration,
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": ("available" if words else
                               "not_requested" if mode == "off"
                               else "not_returned"),
        "word_timing_mode": "provider",
        "word_timing_source": "deepgram.words" if words else "",
        "timestamp_request_fallback": False,
        "backend": getattr(args, "backend", "deepgram"),
        "model": model,
        "endpoint": endpoint,
    }


def _transcribe_inworld(path: Path, args, session: requests.Session) -> dict:
    """Inworld STT: base64 audio inside a JSON body, key sent as HTTP Basic.

    Mirrors the documented request: a `transcribeConfig` naming the model and
    the audio format, plus `audioData.content` holding the base64 clip. The
    answer carries `transcription.transcript`, optional `wordTimestamps`, and
    `usage.transcribedAudioMs`. No detected language is returned, so asr_lang
    stays empty rather than being invented.
      https://docs.inworld.ai/api-reference/sttAPI/speechtotext/transcribe
    """
    endpoint = resolve_endpoint(args)
    model = backend_model(args)
    config = {
        "modelId": model,
        "audioEncoding": "LINEAR16",
        "sampleRateHertz": SAMPLE_RATE,
        "numberOfChannels": CHANNELS,
    }
    hint = getattr(args, "send_language", "auto")
    if hint not in ("auto", "", None):
        config["language"] = hint
    if word_timestamp_mode(args) != "off":
        config["includeWordTimestamps"] = True
    body = {"transcribeConfig": config,
            "audioData": {"content": base64.b64encode(
                path.read_bytes()).decode("ascii")}}

    def post(token: str):
        return session.post(endpoint, json=body,
                            headers={"Authorization": f"Basic {token}",
                                     "Content-Type": "application/json"},
                            timeout=args.timeout)

    resp, used_key = _send_with_key_rotation(args, post, task=path.name)
    if resp.status_code >= 400:
        raise RuntimeError(f"HTTP {resp.status_code}: {_api_error(resp)}")
    payload = resp.json()

    transcription = payload.get("transcription") or {}
    usage = payload.get("usage") or {}
    text = str(transcription.get("transcript") or "").strip()
    words = normalize_word_timings(transcription.get("wordTimestamps") or [])
    millis = _finite(usage.get("transcribedAudioMs"))
    duration = millis / 1000.0 if millis is not None else None
    record_key_success(used_key, duration or _wav_duration(path), len(text))
    mode = word_timestamp_mode(args)
    return {
        "text": text,
        # the documented response carries no language field
        "lang": "",
        "lang_prob": None,
        "provider_duration_sec": duration,
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": ("available" if words else
                               "not_requested" if mode == "off"
                               else "not_returned"),
        "word_timing_mode": "provider",
        "word_timing_source": "inworld.wordTimestamps" if words else "",
        "timestamp_request_fallback": False,
        "backend": getattr(args, "backend", "inworld"),
        "model": str(usage.get("modelId") or model),
        "endpoint": endpoint,
    }


# --------------------------------------------------------------------------
# free downloads: a speech model for this computer, and FFmpeg
#
# Every file is pinned to one version and checked against its SHA-256 before
# it is used, so a changed or damaged download is never opened.
# --------------------------------------------------------------------------
class Cancelled(RuntimeError):
    """The user pressed Cancel."""


def fetch_file(url: str, dest: Path, size: int, sha256: str,
               progress=None, stop=None) -> None:
    """Download one file; a second try continues where the first one ended."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    part = dest.with_name(dest.name + ".part")
    have = part.stat().st_size if part.is_file() else 0
    if have > size:
        have = 0
    if shutil.disk_usage(dest.parent).free < size - have + 50_000_000:
        raise RuntimeError(f"not enough free disk space for {size / 1e6:,.0f} MB")
    if have < size:
        headers = {"Accept-Encoding": "identity"}
        if have:
            headers["Range"] = f"bytes={have}-"
        with requests.get(url, stream=True, timeout=(15, 60),
                          headers=headers) as reply:
            if reply.status_code >= 400:
                raise RuntimeError(f"HTTP {reply.status_code} from "
                                   f"{urllib.parse.urlparse(url).hostname}")
            if reply.status_code != 206:
                have = 0                      # the server starts from the top
            with part.open("ab" if have else "wb") as fh:
                for block in reply.iter_content(1 << 18):
                    if stop is not None and stop.is_set():
                        raise Cancelled("cancelled")
                    fh.write(block)
                    have += len(block)
                    if progress:
                        progress(have)
    digest = hashlib.sha256()
    with part.open("rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            digest.update(block)
    if digest.hexdigest() != sha256:
        if have >= size:
            part.unlink(missing_ok=True)
        raise RuntimeError(f"{dest.name} did not arrive complete; try again")
    os.replace(part, dest)


_WHISPER_WORDS = {
    "tokenizer.json": (2203239, "fb7b63191e9bb045082c79fd742a3106"
                                "a12c99513ab30df4a0d47fa6cb6fd0ab"),
    "vocabulary.txt": (459861, "34ce3fe1c5041027b3f8d42912270993"
                               "f986dbc4bb34cf27f951e34a1e453913"),
}
LOCAL_MODELS = {
    "base": {
        "title": "Quick", "note": "Fast on any computer, but makes more "
                                  "mistakes. Good for a first try.",
        "repo": "Systran/faster-whisper-base",
        "revision": "ebe41f70d5b6dfa9166e2c581c45c9c0cfc57b66",
        "files": {
            "config.json": (2309, "56a6d8110d311f19c8f0471e562832c7"
                                  "527f146b567275bfca59fcf7c184da9a"),
            "model.bin": (145217532, "d01c3014881c9c6f3133c182f3d2887e"
                                     "b6ca1c789a7538c5c007196857a0a6a9"),
            **_WHISPER_WORDS},
    },
    "small": {
        "title": "Balanced", "note": "The best choice for most computers.",
        "repo": "Systran/faster-whisper-small",
        "revision": "536b0662742c02347bc0e980a01041f333bce120",
        "files": {
            "config.json": (2370, "b55496ac7940a7ae47d2c01eab40edfd"
                                  "8701feec1229d9cce3b40014383fb828"),
            "model.bin": (483546902, "3e305921506d8872816023e4c273e75d"
                                     "2419fb89b24da97b4fe7bce14170d671"),
            **_WHISPER_WORDS},
    },
    "large-v3-turbo": {
        "title": "Accurate", "note": "The most accurate, and the only one that "
                                     "knows Cantonese. Needs a fast "
                                     "processor.",
        "repo": "dropbox-dash/faster-whisper-large-v3-turbo",
        "revision": "0a363e9161cbc7ed1431c9597a8ceaf0c4f78fcf",
        "files": {
            "config.json": (2263, "b0253ea6c0d3bea6b1e19e91a02acfd3"
                                  "b53f4467362efcb5a3e6b16c9b3a9b7e"),
            "preprocessor_config.json": (
                340, "7ccc62c6f2765af1f3b46c00c9b58944"
                     "26835a05021c8b9c01eecb6dfb542711"),
            "tokenizer.json": (2710337, "297b13372ac43916285644fb9687add3"
                                        "cc62ee2a1adb60da3dc25cc94c1871fd"),
            "vocabulary.json": (1068114, "c69260f2ab26d659b7c398f9a2b2b48e"
                                         "d0df16c3b47d7326782fd9cba71690c1"),
            "model.bin": (1617884929, "e76620f83d5f5b69efd3d87e3dc180c1"
                                      "bd21df9fbebacfd4335e5e1efcc018da")},
    },
}
LOCAL_PACKAGE = "faster-whisper"          # what runs these models


def local_model_dir(name: str) -> Path:
    return user_data_dir() / "models" / f"whisper-{name}"


def local_model_size(name: str) -> int:
    return sum(size for size, _ in LOCAL_MODELS[name]["files"].values())


def local_model_downloaded(name: str) -> bool:
    folder = local_model_dir(name)
    return all((folder / file).is_file()
               and (folder / file).stat().st_size == size
               for file, (size, _) in LOCAL_MODELS[name]["files"].items())


def local_engine_installed() -> bool:
    return importlib.util.find_spec("faster_whisper") is not None


def local_model_problem(name: str) -> str:
    """Why the local model cannot be used yet, or ''."""
    if not local_model_downloaded(name):
        return "the free model has not been downloaded yet"
    if not local_engine_installed():
        return f"the package {LOCAL_PACKAGE} is not installed"
    return ""


def install_local_engine() -> None:
    """Add the package that runs the model; the Windows program has it."""
    if local_engine_installed():
        return
    if getattr(sys, "frozen", False):
        raise RuntimeError("this copy of RaDUO was built without the free model")
    log(f"installing {LOCAL_PACKAGE}...")
    done = subprocess.run(
        [sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
         "-q", LOCAL_PACKAGE], capture_output=True, text=True, errors="replace",
        **HIDDEN)
    importlib.invalidate_caches()
    if done.returncode or not local_engine_installed():
        log(f"pip: {done.stderr.strip()[-600:]}")
        raise RuntimeError(f"{LOCAL_PACKAGE} could not be installed. Run "
                           f"\"pip install {LOCAL_PACKAGE}\" yourself; the "
                           "Activity log has the details")


def get_local_model(name: str, progress=None, stop=None) -> None:
    """Download one of LOCAL_MODELS. progress(bytes done, bytes in total)."""
    info, folder = LOCAL_MODELS[name], local_model_dir(name)
    total, before = local_model_size(name), 0
    for file, (size, sha256) in info["files"].items():
        dest = folder / file
        if not (dest.is_file() and dest.stat().st_size == size):
            fetch_file(f"https://huggingface.co/{info['repo']}/resolve/"
                       f"{info['revision']}/{file}", dest, size, sha256,
                       progress and (lambda n, b=before: progress(b + n, total)),
                       stop)
        before += size
        if progress:
            progress(before, total)


_LOCAL_LOCK = threading.Lock()            # one clip at a time uses every core
_LOCAL_LOADED: dict = {}                  # the model kept in memory


def _load_local_model(name: str):
    if name not in _LOCAL_LOADED:
        # PyAV only reads audio files, which FFmpeg does here, so the Windows
        # program leaves it out
        if "av" not in sys.modules and importlib.util.find_spec("av") is None:
            sys.modules["av"] = types.ModuleType("av")
        from faster_whisper import WhisperModel
        _LOCAL_LOADED.clear()             # the old one would keep its memory
        _LOCAL_LOADED[name] = WhisperModel(
            str(local_model_dir(name)), device=os.environ.get(
                "RADUO_DEVICE", "cpu"), compute_type="int8",
            cpu_threads=max(1, min(8, os.cpu_count() or 4)))
    return _LOCAL_LOADED[name]


def _transcribe_local(path: Path, args) -> dict:
    """Whisper on this computer: no key, no cost, nothing is uploaded."""
    name = backend_model(args)
    problem = local_model_problem(name)
    if problem:
        raise RuntimeError(problem)
    import numpy
    with wave.open(str(path), "rb") as wf:
        pcm = wf.readframes(wf.getnframes())
    audio = numpy.frombuffer(pcm, numpy.int16).astype(numpy.float32) / 32768
    wants_words = word_timestamp_mode(args) != "off"
    with _LOCAL_LOCK:
        model = _load_local_model(name)
        language = norm_lang(getattr(args, "send_language", "auto") or "auto")
        parts, info = model.transcribe(
            audio, beam_size=2, word_timestamps=wants_words,
            condition_on_previous_text=False,
            language=language if language in model.supported_languages else None)
        parts = list(parts)               # this is what does the work
    # Whisper writes Chinese without spaces between its parts
    text = "".join(part.text for part in parts).strip()
    words = normalize_word_timings([
        {"word": word.word, "start": word.start, "end": word.end}
        for part in parts for word in part.words or []])
    return {
        "text": text,
        "lang": info.language if text else "",
        "lang_prob": info.language_probability if text else None,
        "provider_duration_sec": len(pcm) / BYTES_PER_SEC,
        "words": words or None,
        "n_words_timed": len(words),
        "word_timing_status": ("available" if words else "not_returned"
                               if wants_words else "not_requested"),
        "word_timing_mode": "provider",
        "word_timing_source": "faster-whisper" if words else "",
        "timestamp_request_fallback": False,
        "backend": "local",
        "model": f"whisper-{name}",
        "endpoint": LOCAL_ENDPOINT,
    }


# FFmpeg as packaged by the imageio-ffmpeg project on PyPI
_FFMPEG_FILES = "https://files.pythonhosted.org/packages/"
FFMPEG_BUILDS = {
    ("win", "amd64"): (
        "d9/07/73b19acba7237928a8199c5526d9370b842bf51db457c4cbe835d7d2b9cd/"
        "imageio_ffmpeg-0.8.2-py3-none-win_amd64.whl", 38893844,
        "c5d528e1daa9c17c71d7a600c31e1a0983ca739a20dd014159b2b7431b0b1ea7"),
    ("win", "arm64"): (
        "7f/d3/577da0f5ad1f7baec1e7c2052bf6a837de4799b634754a36374348da0184/"
        "imageio_ffmpeg-0.8.2-py3-none-win_arm64.whl", 37500044,
        "bfff5584740caa1e84375f53d3e7dc2dd12051d5c56e3bc3611c76c6e2300c76"),
    ("darwin", "arm64"): (
        "dc/4d/6dd3d55215c69761ffcdd5042ac761cc8b70f2777f363e0e7850336523d0/"
        "imageio_ffmpeg-0.8.2-py3-none-macosx_12_0_arm64.whl", 22625837,
        "113f7c0b6ea4bbc67005ddb0d8b63ed27a35b01c13c79ea9c459442f627aa4f3"),
    ("darwin", "amd64"): (
        "9a/ba/3fec33193ac1ac28eb1a096d753955fa1db6cb09affc9eb935f3f6abbb2f/"
        "imageio_ffmpeg-0.8.2-py3-none-macosx_10_13_x86_64.whl", 26974745,
        "f9cbd6416cf0238f0e94167d91b3326b22d4588eeae1fd788c2e7cac9fc0c7c5"),
    ("linux", "amd64"): (
        "5d/14/3b70aad546d18016d41ab45f41046ea0ab857a9b353fdf12f3f07a7a6f15/"
        "imageio_ffmpeg-0.8.2-py3-none-manylinux_2_28_x86_64.whl", 67998765,
        "4749aa8d7c46c0c194373e97d0dba0b8cee66cd1c4fcea84a91ac37d46f79dc1"),
    ("linux", "arm64"): (
        "1f/bb/215ed2738b3bc7ecfd2021d6017fcecfdd596615ff2ee4316e04ddd34868/"
        "imageio_ffmpeg-0.8.2-py3-none-manylinux_2_28_aarch64.whl", 60956994,
        "adc2265a001ea60b92b11898c01e47a4d1f3ff8443d7d5992c8e907dbfe8da92"),
}


def ffmpeg_build():
    """The (address, size, checksum) that fits this computer, or None."""
    system = "win" if sys.platform.startswith("win") else sys.platform
    machine = {"x86_64": "amd64", "aarch64": "arm64"}.get(
        platform.machine().lower(), platform.machine().lower())
    return FFMPEG_BUILDS.get((system, machine))


def get_ffmpeg(progress=None, stop=None) -> str:
    """Download FFmpeg into the user's own folder; no administrator needed."""
    build = ffmpeg_build()
    if not build:
        raise RuntimeError("there is no FFmpeg download for this computer")
    address, size, sha256 = build
    folder = user_data_dir() / "ffmpeg"
    pack = folder / "ffmpeg.zip"
    fetch_file(_FFMPEG_FILES + address, pack, size, sha256,
               progress and (lambda n: progress(n, size)), stop)
    target = folder / ("ffmpeg.exe" if sys.platform.startswith("win")
                       else "ffmpeg")
    fresh = folder / ("new-" + target.name)
    with zipfile.ZipFile(pack) as archive:
        name = next(n for n in archive.namelist() if "/binaries/ffmpeg-" in n)
        with archive.open(name) as src, fresh.open("wb") as out:
            shutil.copyfileobj(src, out)
    pack.unlink()
    fresh.chmod(0o755)
    done = subprocess.run([str(fresh), "-version"], capture_output=True,
                          timeout=60, **HIDDEN)
    if done.returncode:
        raise RuntimeError("the downloaded FFmpeg does not run on this computer")
    os.replace(fresh, target)
    return str(target)


def _console_progress(what: str):
    """progress() for the command line: one line per tenth."""
    seen = [-1]

    def show(done: int, total: int) -> None:
        if done * 10 // total > seen[0]:
            seen[0] = done * 10 // total
            log(f"{what}: {done / 1e6:,.0f} of {total / 1e6:,.0f} MB")
    return show


def cmd_get_model(args) -> int:
    """Download the free speech-to-text model."""
    try:
        install_local_engine()
        get_local_model(args.size, _console_progress(f"whisper-{args.size}"))
    except (OSError, RuntimeError, requests.RequestException) as exc:
        log(f"could not get the model: {exc}")
        return 1
    log(f"ready in {local_model_dir(args.size)}; use it with --backend local "
        f"--model {args.size}")
    return 0


def cmd_get_ffmpeg(args) -> int:
    """Download FFmpeg for this user."""
    found = find_ffmpeg(args.ffmpeg)
    if found:
        log(f"FFmpeg is already there: {found}")
        return 0
    try:
        log(f"FFmpeg is ready: {get_ffmpeg(_console_progress('FFmpeg'))}")
    except (OSError, RuntimeError, zipfile.BadZipFile,
            subprocess.SubprocessError, requests.RequestException) as exc:
        log(f"could not get FFmpeg: {exc}")
        return 1
    return 0


def transcribe(path: Path, args, session: requests.Session) -> dict:
    kind = backend_kind(args)
    if kind == "elevenlabs":
        return _transcribe_elevenlabs(path, args, session)
    if kind == "revolab":
        return _transcribe_revolab(path, args, session)
    if kind == "deepgram":
        return _transcribe_deepgram(path, args, session)
    if kind == "inworld":
        return _transcribe_inworld(path, args, session)
    if kind == "local":
        return _transcribe_local(path, args)
    return _transcribe_openai(path, args, session)


# Errors that mean "this gateway is busy or broken, come back later" versus
# "this request will never work here". Both trigger failover to the next
# gateway, but only the transient kind is worth retrying on the same one.
TRANSIENT_HTTP = (408, 409, 425, 429, 500, 502, 503, 504, 507, 522, 524)
PERMANENT_HTTP = (400, 401, 403, 404, 405, 413, 415, 422)


def classify_error(exc: Exception) -> str:
    """'transient' (retry here, then fail over) or 'permanent' (fail over)."""
    if isinstance(exc, (requests.Timeout, requests.ConnectionError)):
        return "transient"
    text = str(exc)
    m = re.search(r"HTTP (\d{3})", text)
    if m:
        code = int(m.group(1))
        if code in PERMANENT_HTTP:
            return "permanent"
        if code in TRANSIENT_HTTP or code >= 500:
            return "transient"
        return "transient"
    low = text.lower()
    if any(w in low for w in ("timed out", "timeout", "connection",
                              "overload", "capacity", "too many requests",
                              "rate limit", "unavailable", "reset by peer")):
        return "transient"
    if "no api token" in low:
        return "permanent"
    return "transient"


class EndpointHealth:
    """Circuit breaker per gateway.

    After a few consecutive failures a gateway is skipped for a cool-off
    period. That keeps a long run moving when one provider goes down, and
    avoids hammering a server that is already struggling.
    """

    def __init__(self, threshold: int = 3, cooldown: float = 120.0):
        self.threshold = threshold
        self.cooldown = cooldown
        self._lock = threading.Lock()
        self._fails = {}
        self._until = {}

    def skip(self, key: str) -> float:
        """Seconds remaining in the cool-off, or 0 if the gateway is usable."""
        with self._lock:
            until = self._until.get(key, 0.0)
            left = until - time.monotonic()
            if left <= 0 and until:
                self._until.pop(key, None)
                self._fails[key] = 0
                return 0.0
            return max(0.0, left)

    def record_ok(self, key: str) -> None:
        with self._lock:
            self._fails[key] = 0
            self._until.pop(key, None)

    def record_fail(self, key: str, permanent: bool = False) -> bool:
        """True if this failure opened the breaker."""
        with self._lock:
            n = self._fails.get(key, 0) + 1
            self._fails[key] = n
            if n >= (1 if permanent else self.threshold):
                self._until[key] = time.monotonic() + self.cooldown
                return True
            return False

    def snapshot(self) -> dict:
        with self._lock:
            now = time.monotonic()
            return {k: round(v - now, 1) for k, v in self._until.items()
                    if v > now}


ENDPOINT_HEALTH = EndpointHealth()


def profile_by_ref(profiles: list, ref: str):
    if not ref:
        return None
    want = str(ref).strip().casefold()
    for profile in profiles or []:
        if not isinstance(profile, dict):
            continue
        if (_profile_text(profile.get("id")).casefold() == want
                or _profile_text(profile.get("label")).casefold() == want):
            return profile
    return None


def resolve_chain(args, station: Station = None) -> list:
    """Ordered [(name, args_clone), ...] to try for one clip."""
    profiles = getattr(args, "_profiles", None) or []
    primary = None
    if station is not None:
        primary = route_for_station(getattr(args, "_route_table", None) or {},
                                    station)
    if primary is None:
        primary = getattr(args, "_primary_profile", None)

    chain, seen = [], set()

    def add(profile=None, base=None):
        if profile is not None:
            key = (profile.get("id") or profile.get("endpoint") or "").casefold()
            if not key or key in seen:
                return
            seen.add(key)
            clone = apply_profile(copy.copy(args), profile)
            chain.append((profile.get("label") or key, clone))
        elif base is not None:
            clone = copy.copy(base)
            key = (f"raw|{backend_kind(clone)}|{resolve_endpoint(clone)}|"
                   f"{backend_model(clone)}")
            if key in seen:
                return
            seen.add(key)
            chain.append((f"{backend_model(clone)} @ {resolve_endpoint(clone)}",
                          clone))

    if primary is not None:
        add(primary)
        for ref in primary.get("fallbacks") or []:
            add(profile_by_ref(profiles, ref))
    else:
        add(base=args)

    for ref in getattr(args, "fallback", None) or []:
        add(profile_by_ref(profiles, ref))
    return chain


def gateway_unusable_reason(args) -> str:
    """Why a gateway cannot be called, or an empty string when it can."""
    kind = backend_kind(args)
    if kind in GENERIC_BACKENDS and not getattr(args, "api", ""):
        return "no endpoint is set"
    if kind == "local":
        return local_model_problem(backend_model(args))
    provider = METERED_PROTOCOLS.get(kind)
    if provider and not resolve_token(args):
        parked = key_wait_summary(args)
        if parked:
            return f"{provider}: {parked}"
        names = token_env_names(args)
        return (f"missing {provider} key "
                + (f"(${' or $'.join(names)})" if names else "(none configured)"))
    return ""


# protocols whose endpoint has to be given; the others have a public default
GENERIC_BACKENDS = ("qwen", "openai", "custom")


def profile_ready(args, profile: dict) -> bool:
    """True when a profile has an endpoint and, if it names a key, that key."""
    if not profile.get("endpoint"):
        return False
    eff = apply_profile(argparse.Namespace(**vars(args)), profile)
    if gateway_unusable_reason(eff):
        return False
    return not token_env_names(eff) or bool(resolve_token(eff))


def pick_ready_profile(args):
    """The first model that can be called right now, or None."""
    return next((profile for profile in getattr(args, "_profiles", [])
                 if profile_ready(args, profile)), None)


NO_MODEL_HELP = (
    "no speech-to-text model is ready. Run \"get-model\" for the free one that "
    "works on this computer, or set a key, for example OPENROUTER_API_KEY, "
    "DEEPGRAM_API_KEY or ELEVENLABS_API_KEY")


def chain_usability(args, station: Station = None) -> dict:
    """Describe whether at least one gateway in a routed chain is callable."""
    chain = resolve_chain(args, station)
    blocked = [(name, gateway_unusable_reason(eff))
               for name, eff in chain if gateway_unusable_reason(eff)]
    usable = [name for name, eff in chain if not gateway_unusable_reason(eff)]
    return {"usable": bool(usable), "usable_gateways": usable,
            "blocked_gateways": blocked, "chain": chain}


def chain_unusable_reason(args, station: Station = None) -> str:
    state = chain_usability(args, station)
    if state["usable"]:
        return ""
    if not state["chain"]:
        return "no ASR gateway is configured"
    detail = "; ".join(f"{name}: {reason}"
                       for name, reason in state["blocked_gateways"])
    return "no usable ASR gateway" + (f" ({detail})" if detail else "")


def breaker_key(args) -> str:
    """Opaque breaker identity including protocol, profile and auth config."""
    inline = bool(_split_keys(getattr(args, "token", ""))
                  or _split_keys(getattr(args, "tokens", None)))
    env_name = ", ".join(token_env_names(args))
    # digest the whole key set, so rotating to the next key keeps one identity
    keys = [token for _, token in token_sources(args)]
    auth_digest = (hashlib.sha256("\n".join(keys).encode("utf-8")).hexdigest()
                   if keys else "")
    material = json.dumps({
        "protocol": backend_kind(args),
        "profile": getattr(args, "_profile_id", ""),
        "endpoint": resolve_endpoint(args),
        "model": backend_model(args),
        "auth_source": "inline" if inline else (f"env:{env_name}" if env_name else "none"),
        "auth_digest": auth_digest,
    }, sort_keys=True, separators=(",", ":"))
    return "asr:" + hashlib.sha256(material.encode("utf-8")).hexdigest()


class ASRFailoverError(RuntimeError):
    """Terminal chain failure carrying structured retry/failover context."""

    def __init__(self, error, attempts: int, gateway: str, endpoint: str,
                 failover_used: bool, errors: list):
        message = str(error or "no usable gateway")
        super().__init__(f"{message} [attempts={attempts}, "
                         f"failover={'yes' if failover_used else 'no'}, "
                         f"last_gateway={gateway or '-'}]")
        self.attempts = attempts
        self.gateway = gateway
        self.endpoint = endpoint
        self.failover_used = failover_used
        self.errors = tuple(errors)


def failure_provenance(exc: Exception, args, station: Station = None) -> dict:
    """Metadata fields for a terminal ASR error, including actual attempts."""
    chain = resolve_chain(args, station)
    name, eff = chain[0] if chain else ("", args)
    return {
        "stt_endpoint": getattr(exc, "endpoint", "") or resolve_endpoint(eff),
        "stt_gateway": getattr(exc, "gateway", "") or name,
        "asr_attempts": int(getattr(exc, "attempts", 0) or 0),
        "failover_used": bool(getattr(exc, "failover_used", False)),
    }


def transcribe_with_failover(path: Path, args, session: requests.Session,
                             station: Station = None, on_event=None) -> dict:
    """Try each usable gateway, with bounded retries and circuit breaking."""
    chain = resolve_chain(args, station)
    retries = max(1, int(getattr(args, "asr_retries", 3)))
    last_error = None
    last_name = ""
    last_endpoint = ""
    attempts = 0
    errors = []
    reached_fallback = False

    def note(message, level=2):
        if on_event is not None:
            try:
                on_event(message, level)
            except TypeError:
                on_event(message)
            except Exception:                              # noqa: BLE001
                pass
            return
        log(message, level=level)

    if not chain:
        raise ASRFailoverError("no gateway configured", 0, "", "", False, [])

    for index, (name, eff) in enumerate(chain):
        reached_fallback = reached_fallback or index > 0
        last_name, last_endpoint = name, resolve_endpoint(eff)
        has_later = index < len(chain) - 1
        unusable = gateway_unusable_reason(eff)
        if unusable:
            last_error = RuntimeError(unusable)
            errors.append(f"{name}: {unusable}")
            tag = "FOVR" if has_later else "FAIL"
            action = "; trying next gateway" if has_later else "; no gateway left"
            note(f"[{tag}] {name}: {unusable}{action}", level=1)
            continue

        key = breaker_key(eff)
        cooling = ENDPOINT_HEALTH.skip(key)
        if cooling > 0:
            last_error = RuntimeError(f"circuit breaker cooling for {cooling:.0f}s")
            errors.append(f"{name}: cooling {cooling:.0f}s")
            tag = "FOVR" if has_later else "FAIL"
            action = "; trying next gateway" if has_later else "; no gateway left"
            note(f"[{tag}] {name}: circuit breaker cooling for "
                 f"{cooling:.0f}s{action}", level=1)
            continue

        timed_out = False
        for attempt in range(1, retries + 1):
            # Another worker may have opened the breaker during our backoff.
            cooling = ENDPOINT_HEALTH.skip(key)
            if cooling > 0:
                last_error = RuntimeError(
                    f"circuit breaker cooling for {cooling:.0f}s")
                errors.append(f"{name}: cooling {cooling:.0f}s")
                tag = "FOVR" if has_later else "FAIL"
                note(f"[{tag}] {name}: breaker opened before retry "
                     f"{attempt}/{retries}"
                     + ("; trying next gateway" if has_later
                        else "; no gateway left"), level=1)
                break
            attempts += 1
            try:
                result = (transcribe_in_halves(path, eff, session)
                          if timed_out else transcribe(path, eff, session))
                ENDPOINT_HEALTH.record_ok(key)
                result["attempts"] = attempts
                result["failover"] = index > 0
                result["gateway"] = name
                if index > 0:
                    note(f"[FOVR] served by fallback #{index} '{name}' "
                         f"after {attempts} attempt(s)", level=1)
                return result
            except Exception as exc:                       # noqa: BLE001
                last_error = exc
                kind = classify_error(exc)
                timed_out = (isinstance(exc, requests.Timeout)
                             and getattr(args, "recover", "auto") != "off")
                errors.append(f"{name} attempt {attempt}: {kind}: {str(exc)[:160]}")
                opened = ENDPOINT_HEALTH.record_fail(key, kind == "permanent")
                more_here = (kind == "transient" and attempt < retries
                             and not opened)
                if more_here:
                    tag, level, action = "RTY ", 2, "; retrying this gateway"
                elif has_later:
                    tag, level, action = "FOVR", 1, "; trying next gateway"
                else:
                    tag, level, action = "FAIL", 1, "; no gateway left"
                pause = "; breaker opened" if opened else ""
                note(f"[{tag}] {name}: {kind} error, attempt "
                     f"{attempt}/{retries} ({str(exc)[:70]}){pause}{action}",
                     level=level)
                if not more_here:
                    break
                time.sleep(min(20.0, 2 ** attempt))

    failure = ASRFailoverError(last_error, attempts, last_name, last_endpoint,
                               reached_fallback, errors)
    if isinstance(last_error, Exception):
        raise failure from last_error
    raise failure


# --------------------------------------------------------------------------
# clip checks, transcript recovery, and several models on one clip
#
# Three things go wrong between a recording and a usable label:
#   - the file holds no audio at all, so asking a model only costs money
#   - somebody speaks for a few seconds in a long quiet clip and the model
#     answers with nothing
#   - the model stops halfway, or the request times out on a long clip
# Each is detected here from the audio itself, and repaired with at most one
# extra pass over the part that went missing.
# --------------------------------------------------------------------------
SILENCE_RMS = 120             # below this a clip is treated as silence
FRAME_SEC = 0.025             # analysis frame, same as analyze_pcm
CUT_OFF_GAP_SEC = 4.0         # speech after the last timed word that is suspicious
SPLIT_MIN_SEC = 16.0          # shorter clips are never sent in two halves
AGREEMENT_REVIEW = 0.60       # models agreeing less than this need a human
TRANSCRIPT_ISSUES = {
    "no_audio": "no usable audio",
    "no_speech": "no speech found",
    "cut_off": "transcript may be cut off",
}
_SENTENCE_END = ".!?\u2026\u3002\uff01\uff1f\u061f\u0964\"'\u201d\u2019)\u300d\u300f"


def frame_levels(pcm: bytes) -> list:
    """RMS level of every 25 ms frame (each frame is subsampled)."""
    samples = array.array("h")
    samples.frombytes(pcm[:len(pcm) // SAMPLE_WIDTH * SAMPLE_WIDTH])
    if sys.byteorder != "little":
        samples.byteswap()
    frame = int(SAMPLE_RATE * FRAME_SEC)
    levels = []
    for start in range(0, len(samples) - frame + 1, frame):
        part = samples[start:start + frame:4]
        levels.append((sum(s * s for s in part) / len(part)) ** 0.5)
    return levels


def voiced_flags(levels: list) -> list:
    """Which frames rise above the clip's own noise floor."""
    if not levels:
        return []
    rms = (sum(v * v for v in levels) / len(levels)) ** 0.5
    floor = max(90.0, rms * 0.30)
    return [v > floor for v in levels]


def speech_span(flags: list):
    """(start, end) seconds of the active part, ignoring isolated clicks."""
    run = 4                                    # 100 ms of continuous activity
    solid = [i for i in range(len(flags) - run + 1) if all(flags[i:i + run])]
    if not solid:
        return None
    return solid[0] * FRAME_SEC, (solid[-1] + run) * FRAME_SEC


def quietest_point(levels: list, lo_sec: float, hi_sec: float) -> float:
    """Middle of the quietest 200 ms between two times: the safest cut."""
    width = 8
    lo = max(0, int(lo_sec / FRAME_SEC))
    hi = min(len(levels) - width, int(hi_sec / FRAME_SEC))
    if hi <= lo:
        return (lo_sec + hi_sec) / 2
    best = min(range(lo, hi + 1), key=lambda i: sum(levels[i:i + width]))
    return (best + width / 2) * FRAME_SEC


def write_wav(path: Path, pcm: bytes) -> None:
    """Write a 16 kHz mono clip; the .wav name only appears once complete."""
    part_path = path.with_suffix(path.suffix + ".part")
    try:
        with wave.open(str(part_path), "wb") as wf:
            wf.setnchannels(CHANNELS)
            wf.setsampwidth(SAMPLE_WIDTH)
            wf.setframerate(SAMPLE_RATE)
            wf.writeframes(pcm)
        # os.replace is atomic on the same filesystem
        os.replace(part_path, path)
    except Exception:
        try:
            part_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def read_clip(path: Path) -> tuple:
    """(problem, pcm). A problem means there is nothing worth transcribing.

    pcm is None for a readable file in some other format: it is still sent to
    the model, it just cannot be trimmed or split here.
    """
    try:
        if path.stat().st_size <= 44:
            return "the file is empty", None
        with wave.open(str(path), "rb") as wf:
            if wf.getnframes() == 0:
                return "the file is empty", None
            if ((wf.getnchannels(), wf.getsampwidth(), wf.getframerate())
                    != (CHANNELS, SAMPLE_WIDTH, SAMPLE_RATE)):
                return "", None
            pcm = wf.readframes(wf.getnframes())
    except EOFError:
        return "the file is incomplete", None
    except wave.Error:
        return "", None
    if len(pcm) < SAMPLE_WIDTH:
        return "the file is empty", None
    # judged on the loudest 100 ms, so one short sentence in a quiet clip counts
    levels = frame_levels(pcm)
    loudest = max((sum(levels[i:i + 4]) / 4
                   for i in range(max(1, len(levels) - 3))), default=0.0)
    if loudest < SILENCE_RMS:
        return "the recording is silent", None
    return "", pcm


def _is_cjk(char: str) -> bool:
    return "\u2e80" <= char <= "\u9fff" or "\uf900" <= char <= "\ufaff" \
        or "\uff00" <= char <= "\uffef"


def join_text(first: str, second: str) -> str:
    """Join two halves of a transcript; Chinese and Japanese take no space."""
    first, second = first.strip(), second.strip()
    if not first or not second:
        return first or second
    glue = "" if _is_cjk(first[-1]) or _is_cjk(second[0]) else " "
    return first + glue + second


def merge_results(parts: list, how: str) -> dict:
    """One result from [(offset_sec, result), ...] covering parts of a clip."""
    spoken = [result for _, result in parts if result["text"]]
    base = dict(max(spoken or [parts[0][1]], key=lambda r: len(r["text"])))
    text, words = "", []
    for offset, result in parts:
        text = join_text(text, result["text"])
        for word in result.get("words") or []:
            words.append({**word, "start": round(word["start"] + offset, 4),
                          "end": round(word["end"] + offset, 4)})
    confidences = [c for c in (_finite(r.get("confidence")) for r in spoken)
                   if c is not None]
    base.update({
        "text": text,
        "words": words or None,
        "n_words_timed": len(words),
        "attempts": sum(int(r.get("attempts") or 0) for _, r in parts),
        "failover": any(r.get("failover") for _, r in parts),
        "recovered": how,
    })
    if confidences:
        base["confidence"] = min(confidences)
    if how == "split":
        known = [_finite(r.get("provider_duration_sec")) for _, r in parts]
        base["provider_duration_sec"] = (sum(known) if None not in known
                                         else None)
    if words and any(r["text"] and not r.get("words") for _, r in parts):
        base["word_timing_status"] = "partial"
    return base


def send_slices(path: Path, pcm: bytes, spans: list, send) -> list:
    """Transcribe parts of a clip: [(start_sec, result), ...]."""
    import tempfile
    out = []
    with tempfile.TemporaryDirectory(prefix="raduo_") as tmp:
        for index, (start, end) in enumerate(spans, 1):
            lo = int(start * SAMPLE_RATE) * SAMPLE_WIDTH
            hi = int(end * SAMPLE_RATE) * SAMPLE_WIDTH
            piece = Path(tmp) / f"{path.stem}.part{index}.wav"
            write_wav(piece, pcm[lo:hi])
            out.append((start, send(piece)))
    return out


def halves_of(pcm: bytes) -> list:
    """Two spans meeting at the quietest point near the middle."""
    total = len(pcm) / BYTES_PER_SEC
    cut = quietest_point(frame_levels(pcm), total * 0.35, total * 0.65)
    return [(0.0, cut), (cut, total)]


def transcribe_in_halves(path: Path, args, session: requests.Session) -> dict:
    """Retry a clip that timed out as two shorter requests."""
    _, pcm = read_clip(path)
    if pcm is None or len(pcm) < SPLIT_MIN_SEC * BYTES_PER_SEC:
        return transcribe(path, args, session)
    return merge_results(send_slices(
        path, pcm, halves_of(pcm),
        lambda piece: transcribe(piece, args, session)), "split")


def find_cut_off(result: dict, flags: list):
    """Where a transcript stopped early: seconds, 'unknown', or None.

    With word timings this is a measurement: people are still talking well
    after the last timed word. Without them it is a suspicion: far too little
    text for the amount of speech, and no closing punctuation.
    """
    text = result["text"].strip()
    span = speech_span(flags)
    if not text or not span:
        return None
    words = result.get("words")
    if words:
        last = float(words[-1]["end"])
        tail = flags[int(last / FRAME_SEC):int(span[1] / FRAME_SEC)]
        if span[1] - last > CUT_OFF_GAP_SEC and sum(tail) > len(tail) * 0.5:
            return last
        return None
    active = sum(flags) * FRAME_SEC
    if active < 8 or text[-1] in _SENTENCE_END:
        return None
    dense = sum(_is_cjk(c) for c in text) > len(text) * 0.3
    # people speak about 14 letters, or 4 Chinese characters, a second
    if len(text) / active < (1.8 if dense else 6.0):
        return "unknown"
    return None


def recover_transcript(path: Path, pcm: bytes, result: dict, send,
                       note) -> dict:
    """Repair an empty or half-finished transcript with one extra pass."""
    levels = frame_levels(pcm)
    flags = voiced_flags(levels)
    total = len(pcm) / BYTES_PER_SEC
    try:
        if not result["text"]:
            span = speech_span(flags)
            if span is None:
                return result
            start, end = max(0.0, span[0] - 0.3), min(total, span[1] + 0.3)
            if end - start > total * 0.8:
                return result          # already sent as is: music, most likely
            note(f"[FIX ] nothing returned, sending only the "
                 f"{end - start:.1f}s that hold sound", 1)
            parts = send_slices(path, pcm, [(start, end)], send)
            merged = merge_results(parts, "trimmed")
            merged["attempts"] += int(result.get("attempts") or 0)
            if merged["text"]:
                return merged
            return {**result, "attempts": merged["attempts"]}

        cut = find_cut_off(result, flags)
        if cut is None:
            return result
        if cut != "unknown":
            note(f"[FIX ] transcript stops at {cut:.1f}s of {total:.1f}s, "
                 f"transcribing the rest", 1)
            parts = send_slices(path, pcm, [(cut, total)], send)
            if not parts[0][1]["text"]:
                return result                  # the rest was music after all
            return merge_results([(0.0, result)] + parts, "resumed")

        if total < SPLIT_MIN_SEC:
            return result
        note("[FIX ] transcript looks unfinished, trying the clip in two "
             "halves", 1)
        merged = merge_results(send_slices(path, pcm, halves_of(pcm), send),
                               "split")
        merged["attempts"] += int(result.get("attempts") or 0)
        longer = (len(normalise_for_compare(merged["text"]))
                  > 1.25 * len(normalise_for_compare(result["text"])))
        return merged if longer else {**result, "attempts": merged["attempts"]}
    except Exception as exc:                               # noqa: BLE001
        # keep what we have, but say it is incomplete instead of hiding it
        note(f"[FIX ] recovery failed ({str(exc)[:70]})", 1)
        return ({**result, "transcript_issue": "cut_off"} if result["text"]
                else result)


# what is kept of each model's answer, in metadata.jsonl under "transcripts"
TRANSCRIPT_KEYS = ("gateway", "backend", "model", "endpoint", "lang",
                   "lang_prob", "confidence", "text", "attempts", "seconds",
                   "transcript_issue", "recovered", "error")


def transcript_entry(result: dict) -> dict:
    return {key: result[key] for key in TRANSCRIPT_KEYS
            if result.get(key) not in (None, "")} | {
                "text": result.get("text") or ""}


def same_model(a: dict, b: dict) -> bool:
    return (a.get("endpoint"), a.get("model")) == (b.get("endpoint"),
                                                   b.get("model"))


def transcripts_agreement(entries: list):
    """Mean pairwise similarity 0..1 of every model that answered, or None."""
    texts = [e.get("text") or "" for e in entries if not e.get("error")]
    pairs = [text_similarity(a, b) for i, a in enumerate(texts)
             for b in texts[i + 1:]]
    return round(sum(pairs) / len(pairs), 4) if pairs else None


def choose_transcript(entries: list) -> int:
    """Index of the transcript to use as the label.

    Three or more models: the one the others agree with most. Two models: the
    first (your main model), unless it is empty or visibly half of the other.
    """
    usable = [i for i, e in enumerate(entries)
              if not e.get("error") and e.get("text")]
    if not usable:
        return next((i for i, e in enumerate(entries) if not e.get("error")), 0)
    clean = [i for i in usable
             if entries[i].get("transcript_issue") != "cut_off"]

    def is_half_of_another(i: int) -> bool:
        mine = normalise_for_compare(entries[i]["text"])
        for j in clean:
            other = normalise_for_compare(entries[j]["text"])
            if (j != i and len(mine) < 0.7 * len(other)
                    and text_similarity(mine, other[:len(mine)]) > 0.7):
                return True
        return False

    pool = [i for i in clean if not is_half_of_another(i)] or clean or usable
    if len(pool) < 3:
        return pool[0]
    return max(pool, key=lambda i: (
        sum(text_similarity(entries[i]["text"], entries[j]["text"])
            for j in pool if j != i), -i))


def also_args(args, station: Station = None) -> list:
    """One args namespace per extra model, skipping the station's main one."""
    chain = resolve_chain(args, station)
    main_id = getattr(chain[0][1], "_profile_id", "") if chain else ""
    out = []
    for profile in getattr(args, "_also_profiles", None) or []:
        if profile.get("id") == main_id:
            continue
        # exactly this model: no route and no fallback, or two answers could
        # come from the same place and look like agreement
        clone = copy.copy(args)
        clone._route_table = {}
        clone.fallback = []
        clone._primary_profile = {**profile, "fallbacks": []}
        out.append((profile.get("label") or profile.get("id"),
                    apply_profile(clone, clone._primary_profile)))
    return out


def no_audio_result(reason: str) -> dict:
    """What an unusable file gets instead of a paid request."""
    return {"text": "", "lang": "", "lang_prob": None, "words": None,
            "n_words_timed": 0, "word_timing_status": "not_requested",
            "backend": "", "model": "", "endpoint": "", "gateway": "",
            "attempts": 0, "transcript_issue": "no_audio",
            "audio_problem": reason}


def ask_model(path: Path, pcm, args, session: requests.Session,
              station: Station = None, note=None) -> dict:
    """One model (with its fallbacks) on one clip, recovered if needed."""
    def say(message, level=2):
        if note is not None:
            note(message, level)
        else:
            log(message, level=level)

    def send(clip: Path) -> dict:
        return transcribe_with_failover(clip, args, session, station=station,
                                        on_event=say)

    started = time.monotonic()
    result = send(path)
    if pcm is not None and getattr(args, "recover", "auto") != "off":
        result = recover_transcript(path, pcm, result, send, say)
    if not result["text"]:
        result["transcript_issue"] = "no_speech"
    result["seconds"] = round(time.monotonic() - started, 2)
    return result


def ask_extra_models(path: Path, pcm, extras: list, station: Station,
                     note=None) -> list:
    """Every extra model on one clip, side by side. Failures become entries."""
    from concurrent.futures import ThreadPoolExecutor

    def ask(item):
        name, eff = item
        try:
            with requests.Session() as session:
                return ask_model(path, pcm, eff, session, station, note)
        except Exception as exc:                           # noqa: BLE001
            return {"gateway": name, "backend": getattr(eff, "backend", ""),
                    "model": backend_model(eff), "text": "",
                    "endpoint": resolve_endpoint(eff),
                    "error": str(exc)[:300]}

    if not extras:
        return []
    with ThreadPoolExecutor(max_workers=len(extras)) as pool:
        return list(pool.map(ask, extras))


def combine_results(results: list) -> dict:
    """The chosen result, carrying every model's answer and the agreement."""
    entries = [transcript_entry(r) for r in results]
    final = dict(results[choose_transcript(entries)])
    final["transcripts"] = entries
    final["n_models"] = sum(1 for e in entries if not e.get("error"))
    final["model_agreement"] = transcripts_agreement(entries)
    return final


def transcribe_clip(path: Path, args, session: requests.Session,
                    station: Station = None, note=None) -> dict:
    """Check a clip, ask every requested model, and return one label.

    Raises only when no model answered at all.
    """
    problem, pcm = read_clip(path)
    if problem:
        return no_audio_result(problem)
    extras = also_args(args, station)
    if not extras:
        return ask_model(path, pcm, args, session, station, note)

    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=1) as pool:
        waiting = pool.submit(ask_extra_models, path, pcm, extras, station,
                              note)
        main, failure = None, None
        try:
            main = ask_model(path, pcm, args, session, station, note)
        except Exception as exc:                           # noqa: BLE001
            failure = exc
        others = waiting.result()

    if main is None:
        if all(r.get("error") for r in others):
            raise failure
        chain = resolve_chain(args, station)
        name, eff = chain[0] if chain else ("", args)
        main = {"gateway": name, "backend": getattr(eff, "backend", ""),
                "model": backend_model(eff), "endpoint": resolve_endpoint(eff),
                "text": "", "error": str(failure)[:300]}
    # a fallback may have answered with a model that was also asked directly
    others = [r for r in others if not same_model(r, main)]
    return combine_results([main] + others)


def quality_fields(result) -> dict:
    """Manifest fields describing how far one label can be trusted."""
    result = result or {}
    entries = result.get("transcripts") or []
    agreement = result.get("model_agreement")
    return {
        "transcript_issue": result.get("transcript_issue") or "",
        "recovered": result.get("recovered") or "",
        "n_models": int(result.get("n_models") or bool(result.get("model"))),
        "model_agreement": "" if agreement is None else agreement,
        "transcripts": entries if len(entries) > 1 else [],
    }


def label_note(result: dict) -> str:
    issue = result.get("transcript_issue")
    if issue == "no_audio":
        return f"no audio: {result.get('audio_problem') or 'empty file'}"
    if not result["text"]:
        return "empty transcript (music/silence?)"
    return TRANSCRIPT_ISSUES["cut_off"] if issue == "cut_off" else ""


def label_fields(result: dict, row: dict, station: Station,
                 seconds: float) -> dict:
    """Every manifest field a finished transcription sets on an existing row."""
    text, lang = result["text"], result.get("lang") or ""
    duration = float(row.get("duration_sec") or 0)
    expected = [value for value in
                (station.expected_langs or [station.language])
                if value and value != "unknown"]

    def rounded(key, digits):
        value = _finite(result.get(key))
        return round(value, digits) if value is not None else ""

    return {
        "text": text,
        "asr_lang": lang,
        "asr_lang_norm": norm_lang(lang),
        "asr_lang_prob": rounded("lang_prob", 4),
        "asr_confidence": rounded("confidence", 4),
        "provider_duration_sec": rounded("provider_duration_sec", 3),
        "provider_latency_ms": rounded("provider_latency_ms", 1),
        "n_chars": len(text),
        "n_words": len(text.split()),
        "chars_per_sec": round(len(text) / duration, 3) if duration else 0.0,
        "status": "ok",
        "error": "",
        "keep": bool(text),
        "stt_backend": result.get("backend", ""),
        "asr_model": result.get("model", ""),
        "stt_endpoint": result.get("endpoint", ""),
        "stt_gateway": result.get("gateway", ""),
        "asr_attempts": result.get("attempts", 1),
        "failover_used": bool(result.get("failover")),
        "asr_seconds": seconds,
        "lang_match": (langs_agree(lang, expected)
                       if lang and expected else None),
        "note": label_note(result),
        **quality_fields(result),
    }


def needs_check(row: dict) -> str:
    """Why a finished row deserves a human look, or '' when it does not."""
    if row.get("reviewed"):
        return ""
    if row.get("status") != "ok":
        return "" if row.get("status") == "pending" else "failed"
    if row.get("transcript_issue"):
        return TRANSCRIPT_ISSUES.get(row["transcript_issue"], "check")
    if not str(row.get("text") or "").strip():
        return TRANSCRIPT_ISSUES["no_speech"]
    agreement = _finite(row.get("model_agreement"))
    if agreement is not None and agreement < AGREEMENT_REVIEW:
        return "models disagree"
    return "language mismatch" if row.get("lang_match") is False else ""


def build_route_table(profiles: list, routes: dict) -> dict:
    """language -> profile dict, dropping routes whose profile is missing."""
    table = {}
    for lang, target in (routes or {}).items():
        profile = profile_by_ref(profiles, target)
        if profile:
            table[str(lang).strip().lower()] = profile
        else:
            # loud: a dropped route silently sends the language to the default
            log(f"route '{lang}' -> '{target}': no such model, ignoring",
                level=0)
    return table


def route_for_station(table: dict, station: Station):
    """Find a station's routed model, treating 'malay'/'ms'/'msa' as one.

    Station rosters spell languages out ("malay", "mandarin") while --route and
    hand-edited files often use codes, so both sides are canonicalised. Only the
    station's own language counts: expected_langs is for match scoring and lists
    neighbours (Malay stations accept Indonesian), which would cross the wires.
    """
    if not table or station is None:
        return None
    raw = (station.language or "").strip().lower()
    if raw in table:
        return table[raw]
    canon = norm_lang(raw)
    if not canon:
        return None
    if canon in table:
        return table[canon]
    for key, profile in table.items():
        if norm_lang(key) == canon:
            return profile
    return None


def args_for_station(args, station: Station):
    """Per-language model routing: swap in that language's model, if any."""
    table = getattr(args, "_route_table", None)
    if not table:
        return args
    profile = route_for_station(table, station)
    if not profile:
        return args
    clone = copy.copy(args)          # Namespace copy; threads never mutate it
    apply_profile(clone, profile)
    return clone


def station_context_from_row(row: dict, stations_by_id: dict = None) -> Station:
    """Build routing context even when a manifest station is no longer loaded."""
    station = (stations_by_id or {}).get(row.get("station_id"))
    if station is not None:
        return station
    language = str(row.get("station_language") or "unknown").lower()
    expected = row.get("expected_langs") or ([language] if language != "unknown" else [])
    if not isinstance(expected, list):
        expected = [expected]
    return Station(
        id=str(row.get("station_id") or row.get("id") or "manifest"),
        name=str(row.get("station_name") or row.get("station_id") or "manifest"),
        url=str(row.get("station_url") or ""), language=language,
        expected_langs=[str(value).lower() for value in expected if value],
        region=str(row.get("region") or "unknown"),
        country=str(row.get("country") or "unknown"),
        country_code=str(row.get("country_code") or "").upper(),
        city=str(row.get("city") or ""),
        category=str(row.get("category") or "unknown").lower())


def load_station_contexts(path) -> list:
    """Load resolved/configured/built-in stations when possible."""
    try:
        return load_stations(Path(path))
    except (SystemExit, OSError, ValueError, json.JSONDecodeError) as exc:
        log(f"could not load station context for ASR routing: {exc}", level=2)
        return []


def describe_chain(args, station: Station = None) -> list:
    """Secret-free ordered gateway descriptions for run provenance."""
    return [{
        "position": index + 1,
        "profile_id": getattr(eff, "_profile_id", ""),
        "label": name,
        "protocol": backend_kind(eff),
        "endpoint": resolve_endpoint(eff),
        "model": backend_model(eff),
    } for index, (name, eff) in enumerate(resolve_chain(args, station))]


def build_run_config(args, stations: list, launched_from: str) -> dict:
    """One secret-free run snapshot shared by CLI and GUI collection."""
    default_chain = describe_chain(args)
    route_table = getattr(args, "_route_table", None) or {}
    routes = {lang: profile.get("id", "")
              for lang, profile in sorted(route_table.items())}
    route_chains = {}
    for lang in routes:
        context = Station(id=f"route-{lang}", name=lang, url="",
                          language=lang)
        route_chains[lang] = describe_chain(args, context)
    primary = default_chain[0] if default_chain else {}
    return {
        "started_at_utc": utcnow().isoformat(timespec="seconds"),
        "launched_from": launched_from,
        # Flat fields remain for readers of older run_config files.
        "api": primary.get("endpoint", resolve_endpoint(args)),
        "model": primary.get("model", backend_model(args)),
        "stt_endpoint": primary.get("endpoint", resolve_endpoint(args)),
        "stt_protocol": primary.get("protocol", backend_kind(args)),
        "stt_model": primary.get("model", backend_model(args)),
        "stt_profile": primary.get("profile_id", ""),
        "stt": {
            "resolved_primary": primary,
            "ordered_chain": default_chain,
            "routes": routes,
            "route_chains": route_chains,
            "retries_per_gateway": max(1, int(getattr(args, "asr_retries", 3))),
            "also_transcribed_by": [
                {"profile_id": p.get("id", ""), "label": p.get("label", ""),
                 "model": p.get("model", ""), "endpoint": p.get("endpoint", "")}
                for p in getattr(args, "_also_profiles", None) or []],
            "recover_transcripts": getattr(args, "recover", "auto"),
            "word_timestamps": {
                "mode": word_timestamp_mode(args),
                "save_sidecars": bool(getattr(args, "save_word_timings", True)),
                "request_shape": ("response_format=verbose_json + "
                                  "timestamp_granularities[]=word"),
            },
            "circuit_breaker": {
                "failure_threshold": max(1, int(getattr(
                    args, "failover_threshold", 3))),
                "cooldown_seconds": max(0.0, float(getattr(
                    args, "failover_cooldown", 120.0))),
            },
        },
        "target_hours": getattr(args, "hours", None),
        "asr_workers": getattr(args, "workers", 0),
        "segment_length": (
            {"min_sec": getattr(args, "min_sec", None),
             "max_sec": getattr(args, "max_sec", None)}
            if (getattr(args, "min_sec", None) is not None
                or getattr(args, "max_sec", None) is not None)
            else {"buckets": DEFAULT_LENGTH_BUCKETS}),
        "sample_rate": SAMPLE_RATE,
        "channels": CHANNELS,
        "stations": [station.meta() for station in stations],
    }


class Labeller(threading.Thread):
    def __init__(self, idx: int, args, state: RunState, in_q: "queue.Queue"):
        super().__init__(name=f"asr-{idx}", daemon=True)
        self.args = args
        self.state = state
        self.q = in_q
        self.session = requests.Session()

    def run(self) -> None:
        while True:
            try:
                seg = self.q.get(timeout=0.5)
            except queue.Empty:
                # Producers and consumers have different shutdown timing.
                # Only an explicit sentinel ends a worker; state.stop merely
                # tells recorders to stop producing, and the queue is drained
                # before sentinels are inserted.
                continue
            if seg is None:
                self.q.task_done()
                return
            try:
                self.label_segment(seg)
            except Exception as exc:                       # noqa: BLE001
                log(f"{seg.station.id}: labeller error: {exc!r}")
            finally:
                self.q.task_done()

    # not called _handle: Python 3.13 keeps an attribute of that name on threads
    def label_segment(self, seg: Segment) -> None:
        err, result, failure = "", None, None
        t0 = time.monotonic()
        # per-language routing picks the model; failover walks its gateways
        eff = args_for_station(self.args, seg.station)
        self.state.set_asr_inflight(self.name, (seg.station.id, seg.seq, t0))
        log(f"[ASR ] {seg.station.id:<26} #{seg.seq:05d} sending "
            f"{seg.duration:.1f}s to {backend_model(eff)} ({self.name})",
            level=2)
        try:
            result = transcribe_clip(
                seg.path, self.args, self.session, station=seg.station,
                note=lambda message, level=2: log(
                    f"       {seg.station.id} #{seg.seq:05d} {message}",
                    level=level))
        except Exception as exc:                           # noqa: BLE001
            failure = exc
            err = f"{type(exc).__name__}: {exc}"
        finally:
            self.state.set_asr_inflight(self.name, None)

        asr_seconds = round(time.monotonic() - t0, 2)
        row = build_row(seg, result, err, eff, asr_seconds)
        if result:
            row["stt_endpoint"] = result.get("endpoint", "")
            row["stt_gateway"] = result.get("gateway", "")
            row["asr_attempts"] = result.get("attempts", 1)
            row["failover_used"] = bool(result.get("failover"))
        elif failure is not None:
            row.update(failure_provenance(failure, self.args, seg.station))
        apply_word_timing_metadata(
            row, result, self.state.outdir, row["id"],
            bool(getattr(self.args, "save_word_timings", True)))
        if result is not None and not result["text"] and self.args.drop_empty:
            try:
                seg.path.unlink()
                row["audio_path"] = ""
                row["keep"] = False
                row["note"] = "empty transcript, audio deleted (--drop-empty)"
            except OSError:
                pass
        self.state.append_row(row)

        if result is None:
            attempts = row.get("asr_attempts", 0)
            log(f"[FAIL] {seg.station.id:<26} #{seg.seq:05d} ASR gave up after "
                f"{attempts} attempt(s) in {asr_seconds:.1f}s: {err[:70]}")
            return

        self.state.note_label(seg.station.id, result["lang"], len(result["text"]))
        if row["transcript_issue"] == "no_audio":
            log(f"[NULL] {seg.station.id:<26} #{seg.seq:05d} {row['note']}; "
                f"no model was called")
            return
        if not result["text"]:
            log(f"[NULL] {seg.station.id:<26} #{seg.seq:05d} no speech returned "
                f"({seg.duration:.1f}s, voiced={seg.features['voiced_ratio']:.2f}, "
                f"{asr_seconds:.1f}s) - likely music or silence")
            return

        flag = "" if row["lang_match"] is not False else "  <<LANG MISMATCH"
        if row["transcript_issue"] == "cut_off":
            flag += "  <<MAY BE CUT OFF"
        if row["model_agreement"] != "":
            flag += (f"  [{row['n_models']} models, "
                     f"{row['model_agreement'] * 100:.0f}% agree]")
        preview = re.sub(r"\s+", " ", result["text"])[:52]
        log(f"[OK  ] {seg.station.id:<26} #{seg.seq:05d} "
            f"[{(result['lang'] or '?'):<8}] {len(result['text']):>4} chars in "
            f"{asr_seconds:5.1f}s ({seg.duration / max(asr_seconds, .01):4.1f}x rt)"
            f"  {preview}{flag}")


def save_word_timings(outdir: Path, clip_id: str, words: list) -> str:
    """Atomically save normalized word-level timings to a compact sidecar."""
    normalized = normalize_word_timings(words)
    if not normalized:
        return ""
    d = outdir / "word_timings"
    d.mkdir(parents=True, exist_ok=True)
    path = d / f"{clip_id}.json"
    tmp = path.with_suffix(path.suffix + ".tmp")
    try:
        with tmp.open("w", encoding="utf-8") as fh:
            json.dump(normalized, fh, ensure_ascii=False, separators=(",", ":"))
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, path)
    except OSError:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        return ""
    return f"word_timings/{path.name}"


def remove_word_timings(outdir: Path, clip_id: str) -> None:
    """Remove a retry's obsolete sidecar without trusting a manifest path."""
    path = Path(outdir) / "word_timings" / f"{clip_id}.json"
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def apply_word_timing_metadata(row: dict, result, outdir: Path, clip_id: str,
                               save_sidecar: bool) -> None:
    """Copy timing provenance to a row and optionally write its sidecar."""
    row["words_json"] = ""
    row["n_words_timed"] = int((result or {}).get("n_words_timed") or 0)
    row["word_timing_status"] = ((result or {}).get("word_timing_status")
                                 or ("asr_error" if result is None
                                     else "not_returned"))
    row["word_timing_mode"] = (result or {}).get("word_timing_mode", "")
    row["word_timing_source"] = (result or {}).get("word_timing_source", "")
    row["timestamp_request_fallback"] = bool(
        (result or {}).get("timestamp_request_fallback", False))
    words = normalize_word_timings((result or {}).get("words") or [])
    row["n_words_timed"] = len(words)
    if not words:
        return
    if not save_sidecar:
        row["word_timing_status"] = "available_not_saved"
        return
    rel = save_word_timings(Path(outdir), clip_id, words)
    if rel:
        row["words_json"] = rel
    else:
        row["word_timing_status"] = "sidecar_error"


def build_row(seg: Segment, result, err: str, args, asr_seconds: float) -> dict:
    st = seg.station
    text = result["text"] if result else ""
    lang = result["lang"] if result else ""
    expected = [e for e in (st.expected_langs or [st.language]) if e and e != "unknown"]
    lang_match = None
    if lang and expected:
        lang_match = langs_agree(lang, expected)
    f = seg.features
    # provider-reported provenance; only some backends supply these
    confidence = _finite((result or {}).get("confidence"))
    prov_duration = _finite((result or {}).get("provider_duration_sec"))
    prov_latency = _finite((result or {}).get("provider_latency_ms"))
    row = {
        "id": f"{st.id}__{seg.seq:05d}",
        "audio_path": str(seg.path.relative_to(args._outdir)).replace("\\", "/"),
        # ---- station / provenance features ----
        **st.meta(),
        # ---- clip features ----
        "duration_sec": round(seg.duration, 3),
        "sample_rate": SAMPLE_RATE,
        "channels": CHANNELS,
        "recorded_at_utc": seg.started_at,
        "rms": f["rms"],
        "peak": f["peak"],
        "dbfs": f["dbfs"],
        "voiced_ratio": f["voiced_ratio"],
        "clipping_ratio": f["clipping_ratio"],
        # ---- label ----
        "text": text,
        "asr_lang": lang,
        "asr_lang_norm": norm_lang(lang),
        "asr_lang_prob": (round(result["lang_prob"], 4)
                          if result and result.get("lang_prob") is not None else ""),
        # transcript-level confidence, distinct from language confidence above
        "asr_confidence": round(confidence, 4) if confidence is not None else "",
        "provider_duration_sec": (round(prov_duration, 3)
                                  if prov_duration is not None else ""),
        "provider_latency_ms": (round(prov_latency, 1)
                                if prov_latency is not None else ""),
        "lang_match": lang_match,
        "n_chars": len(text),
        "n_words": len(text.split()),
        "chars_per_sec": round(len(text) / seg.duration, 3) if seg.duration else 0.0,
        "stt_backend": (result.get("backend") if result
                        else getattr(args, "backend", "qwen")),
        "asr_model": (result.get("model") if result else backend_model(args)),
        "words_json": "",
        "n_words_timed": int((result or {}).get("n_words_timed") or 0),
        "word_timing_status": ((result or {}).get("word_timing_status")
                               or ("asr_error" if result is None
                                   else "not_returned")),
        "word_timing_mode": (result or {}).get("word_timing_mode", ""),
        "word_timing_source": (result or {}).get("word_timing_source", ""),
        "timestamp_request_fallback": bool(
            (result or {}).get("timestamp_request_fallback", False)),
        "asr_seconds": asr_seconds,
        "status": "ok" if result is not None else "asr_error",
        "error": err if result is None else "",
        "keep": bool(text) if result is not None else False,
        "note": label_note(result) if result is not None else "",
        # ---- where the audio came from, and how far to trust the label ----
        "source": f.get("source", "radio"),
        "original_file": f.get("original_file", ""),
        "ended_at_pause": f.get("ended_at_pause", ""),
        **quality_fields(result),
    }
    return row


def build_pending_row(seg: Segment, args) -> dict:
    """Manifest checkpoint written after WAV commit and before ASR enqueue."""
    row = build_row(seg, None, "", args, 0.0)
    row.update({
        "status": "pending",
        "error": "",
        "keep": False,
        "note": "recorded; transcription pending",
        "word_timing_status": "pending",
    })
    return row


# --------------------------------------------------------------------------
# manifest helpers
# --------------------------------------------------------------------------
def read_manifest(path: Path) -> list:
    rows = []
    if not path.exists():
        return rows
    with path.open("r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                rows.append(json.loads(line))
            except json.JSONDecodeError:
                continue
    return rows


def update_manifest_rows(outdir: Path, updates: dict, lock=None) -> int:
    """Apply {clip_id: {field: value}} to metadata.jsonl and rewrite it.

    Pass the running RunState's lock so a rewrite cannot interleave with the
    appends a live collection is making.
    """
    manifest = Path(outdir) / "metadata.jsonl"
    if not manifest.exists() or not updates:
        return 0

    def do_it() -> int:
        rows = dedupe_rows(read_manifest(manifest))
        touched = 0
        for r in rows:
            patch = updates.get(r.get("id"))
            if patch:
                r.update(patch)
                touched += 1
        if not touched:
            return 0
        tmp = manifest.with_suffix(".jsonl.tmp")
        with tmp.open("w", encoding="utf-8") as fh:
            for r in rows:
                fh.write(json.dumps(r, ensure_ascii=False) + "\n")
        shutil.move(str(tmp), str(manifest))
        return touched

    if lock is not None:
        with lock:
            return do_it()
    return do_it()


def dedupe_rows(rows: list) -> list:
    """Last write wins, keeps original order (retry rewrites in place)."""
    out, index = [], {}
    for r in rows:
        rid = r.get("id")
        if rid in index:
            out[index[rid]] = r
        else:
            index[rid] = len(out)
            out.append(r)
    return out


DATASET_LOCK_NAME = ".radio_dataset.lock"
CLEANUP_CATEGORIES = ("orphan", "partial", "pending", "asr_error", "empty",
                      "excluded")
CLEANUP_LABELS = {
    "orphan": "complete WAVs with no manifest row",
    "partial": "interrupted .part files",
    "pending": "pending, retryable transcripts",
    "asr_error": "failed, retryable ASR clips",
    "empty": "successful transcripts with no speech/text",
    "excluded": "transcribed clips excluded from the dataset by hand",
}
# what the Dataset page's one-click button removes: everything that cannot end up
# in the training export, but never orphans/partials (audited separately) and
# never pending clips (those are still retryable)
CLEANUP_UNUSABLE = ("asr_error", "empty", "excluded")


def _pid_is_running(pid: int) -> bool:
    """Best-effort cross-platform PID liveness check for the dataset lock."""
    if pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if os.name == "nt":
        try:
            import ctypes
            process = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
            if not process:
                return False
            try:
                code = ctypes.c_ulong()
                ok = ctypes.windll.kernel32.GetExitCodeProcess(
                    process, ctypes.byref(code))
                return bool(ok and code.value == 259)  # STILL_ACTIVE
            finally:
                ctypes.windll.kernel32.CloseHandle(process)
        except Exception:                                  # noqa: BLE001
            return True  # refuse destructive work when liveness is uncertain
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False


def _dataset_lock_holder(outdir: Path):
    """Return a live/recent lock payload, or None for absent/stale locks."""
    path = Path(outdir) / DATASET_LOCK_NAME
    if not path.exists():
        return None
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        pid = int(payload.get("pid") or 0)
    except (OSError, ValueError, TypeError, json.JSONDecodeError):
        # Another process may be between exclusive create and writing JSON.
        # Treat a recent malformed lock as live; an old one is crash debris.
        try:
            age = time.time() - path.stat().st_mtime
        except OSError:
            return {"operation": "unknown", "pid": "?"}
        return ({"operation": "starting", "pid": "?"}
                if age < 30 else None)
    return payload if _pid_is_running(pid) else None


def acquire_dataset_lock(outdir: Path, operation: str) -> dict:
    """Exclusively reserve a dataset for collection or cleanup.

    The lock carries a PID, so a force-terminated process leaves only a stale
    marker that a later operation can safely replace.
    """
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    path = outdir / DATASET_LOCK_NAME
    token = f"{os.getpid()}-{time.time_ns()}"
    payload = {
        "pid": os.getpid(),
        "token": token,
        "operation": operation,
        "started_at_utc": utcnow().isoformat(timespec="seconds"),
    }
    for _ in range(3):
        try:
            fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL)
        except FileExistsError:
            holder = _dataset_lock_holder(outdir)
            if holder is not None:
                raise RuntimeError(
                    f"dataset is busy: {holder.get('operation', 'operation')} "
                    f"(PID {holder.get('pid', '?')})")
            try:
                path.unlink()
            except FileNotFoundError:
                pass
            except OSError as exc:
                raise RuntimeError(f"cannot clear stale dataset lock: {exc}") from exc
            continue
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(payload, fh)
                fh.flush()
                os.fsync(fh.fileno())
        except Exception:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
            raise
        payload["path"] = path
        return payload
    raise RuntimeError("could not acquire the dataset lock")


def release_dataset_lock(lock: dict | None) -> None:
    if not lock:
        return
    path = Path(lock.get("path") or "")
    if not path:
        return
    try:
        current = json.loads(path.read_text(encoding="utf-8"))
        if current.get("token") == lock.get("token"):
            path.unlink()
    except FileNotFoundError:
        pass
    except (OSError, json.JSONDecodeError):
        # Never remove a lock we can no longer prove belongs to this caller.
        pass


def _safe_dataset_file(outdir: Path, relative) -> Path | None:
    """Resolve a manifest path only when it remains inside the dataset."""
    if not relative:
        return None
    base = Path(outdir).resolve()
    try:
        target = (base / str(relative)).resolve()
        target.relative_to(base)
    except (OSError, ValueError):
        return None
    return target


def _path_key(path: Path) -> str:
    return os.path.normcase(str(path.resolve()))


def _wav_duration(path: Path) -> float:
    try:
        with wave.open(str(path), "rb") as wf:
            return wf.getnframes() / float(wf.getframerate() or 1)
    except Exception:                                      # noqa: BLE001
        return 0.0


def audit_cleanup_audio(outdir: Path, categories) -> list:
    """Read-only candidate scan. Caller must hold the dataset operation lock.

    outdir is resolved first: manifest paths come back absolute from
    _safe_dataset_file, so a relative './dataset' would fail to compare against
    them and take the whole audit down.
    """
    outdir = Path(outdir).resolve()
    wanted = {str(value) for value in categories}
    unknown = wanted.difference(CLEANUP_CATEGORIES)
    if unknown:
        raise ValueError("unknown cleanup categories: " + ", ".join(sorted(unknown)))

    rows = dedupe_rows(read_manifest(outdir / "metadata.jsonl"))
    linked = set()
    for row in rows:
        path = _safe_dataset_file(outdir, row.get("audio_path"))
        if path is not None:
            linked.add(_path_key(path))

    candidates, seen = [], set()

    def add(category: str, path: Path, row: dict | None = None):
        key = _path_key(path)
        if key in seen or not path.is_file():
            return
        try:
            relative = str(path.resolve().relative_to(outdir))
        except (OSError, ValueError):
            # one unexpected path must not disable cleanup for everything else
            log(f"cleanup: skipping {path}, which is outside {outdir}",
                level=0)
            return
        seen.add(key)
        try:
            stat = path.stat()
            size = stat.st_size
            mtime_ns = stat.st_mtime_ns
        except OSError:
            size = 0
            mtime_ns = 0
        candidates.append({
            "category": category,
            "path": path,
            "relative_path": relative.replace("\\", "/"),
            "row_id": (row or {}).get("id", ""),
            "status": (row or {}).get("status", ""),
            "duration_sec": float((row or {}).get("duration_sec") or 0)
                            or _wav_duration(path),
            "bytes": size,
            "mtime_ns": mtime_ns,
        })

    audio_dir = outdir / "audio"
    if audio_dir.exists():
        for path in sorted(p for p in audio_dir.rglob("*") if p.is_file()):
            low = path.name.lower()
            if low.endswith(".part") and "partial" in wanted:
                add("partial", path)
            elif path.suffix.lower() == ".wav" and "orphan" in wanted:
                if _path_key(path) not in linked:
                    add("orphan", path)

    for row in rows:
        status = str(row.get("status") or "")
        category = None
        if status == "pending":
            category = "pending"
        elif status == "asr_error":
            category = "asr_error"
        elif status == "ok" and not str(row.get("text") or "").strip():
            category = "empty"
        elif status == "ok" and row.get("keep") is False:
            # has a transcript but was taken out of the export by hand
            category = "excluded"
        if category not in wanted:
            continue
        path = _safe_dataset_file(outdir, row.get("audio_path"))
        if path is not None:
            add(category, path, row)
    return candidates


def cleanup_candidate_fingerprint(candidates: list) -> tuple:
    """Stable identity of the exact files shown in a cleanup preview."""
    return tuple(sorted(
        (str(item.get("category") or ""),
         str(item.get("relative_path") or ""),
         str(item.get("row_id") or ""),
         int(item.get("bytes") or 0),
         int(item.get("mtime_ns") or 0))
        for item in candidates
    ))


def cleanup_audio_summary(candidates: list) -> dict:
    counts = {category: 0 for category in CLEANUP_CATEGORIES}
    for item in candidates:
        counts[item["category"]] += 1
    return {
        "count": len(candidates),
        "bytes": sum(int(item.get("bytes") or 0) for item in candidates),
        "duration_sec": sum(float(item.get("duration_sec") or 0)
                            for item in candidates),
        "counts": counts,
    }


def _delete_cleanup_audio(outdir: Path, candidates: list) -> dict:
    """Delete an already-audited set and retain an explicit manifest trail."""
    outdir = Path(outdir)
    deleted, failed, updates = [], [], {}
    deleted_at = utcnow().isoformat(timespec="seconds")
    for item in candidates:
        try:
            item["path"].unlink()
        except FileNotFoundError:
            continue
        except OSError as exc:
            failed.append((item, str(exc)))
            continue
        deleted.append(item)
        if item.get("row_id"):
            original_status = item.get("status") or item["category"]
            updates[item["row_id"]] = {
                "audio_path": "",
                "keep": False,
                "status": f"deleted_{item['category']}",
                "cleanup_original_status": original_status,
                "cleanup_original_audio_path": item["relative_path"],
                "cleanup_deleted_at_utc": deleted_at,
                "note": (f"audio explicitly deleted by cleanup "
                         f"({item['category']})"),
            }
    touched = update_manifest_rows(outdir, updates) if updates else 0
    return {"deleted": deleted, "failed": failed, "updated_rows": touched}


def cleanup_dataset_audio(outdir: Path, categories, delete: bool = False,
                          expected_fingerprint=None) -> dict:
    """Lock, audit, and optionally delete an exactly confirmed candidate set."""
    lock = acquire_dataset_lock(outdir, "audio cleanup")
    try:
        candidates = audit_cleanup_audio(Path(outdir), categories)
        fingerprint = cleanup_candidate_fingerprint(candidates)
        if (expected_fingerprint is not None
                and fingerprint != tuple(expected_fingerprint)):
            raise RuntimeError(
                "cleanup candidates changed after the preview; nothing was "
                "deleted. Preview the dataset again before confirming")
        result = {"candidates": candidates, "fingerprint": fingerprint,
                  **cleanup_audio_summary(candidates),
                  "deleted": [], "failed": [], "updated_rows": 0}
        if delete and candidates:
            result.update(_delete_cleanup_audio(Path(outdir), candidates))
            if result["updated_rows"]:
                try:
                    write_exports(Path(outdir), quiet=True)
                except Exception as exc:                   # noqa: BLE001
                    log(f"cleanup succeeded but export refresh failed: {exc!r}")
        return result
    finally:
        release_dataset_lock(lock)


# --------------------------------------------------------------------------
# purging manifest rows
#
# Audio cleanup deletes files but keeps the row, so failed and pending clips
# still fill the Transcripts list. Purging drops the rows themselves. Removed
# rows are appended to removed_rows.jsonl first, so this stays recoverable.
# --------------------------------------------------------------------------
PURGE_CATEGORIES = ("failed", "pending", "empty", "excluded", "deleted")
PURGE_LABELS = {
    "failed": "failed transcription (retryable)",
    "pending": "recorded but never transcribed (retryable)",
    "empty": "transcribed but no speech/text",
    "excluded": "transcribed, excluded from the dataset by hand",
    "deleted": "audio already deleted by cleanup",
}
REMOVED_ROWS_NAME = "removed_rows.jsonl"


def purge_row_category(row: dict) -> str:
    """Which purge class a manifest row belongs to, '' when it is usable."""
    status = str(row.get("status") or "")
    if status.startswith("deleted_"):
        return "deleted"
    if status == "pending":
        return "pending"
    if status == "ok":
        if not str(row.get("text") or "").strip():
            return "empty"
        return "excluded" if row.get("keep") is False else ""
    return "failed"          # asr_error, missing_audio, anything unexpected


def purge_fingerprint(items: list) -> tuple:
    """Stable identity of the exact rows shown in a purge preview."""
    return tuple(sorted(
        (str(item.get("category") or ""), str(item.get("row_id") or ""),
         str(item.get("relative_path") or ""), str(item.get("status") or ""))
        for item in items))


def audit_purge_rows(outdir: Path, categories) -> list:
    """Read-only scan of manifest rows that match the requested classes."""
    outdir = Path(outdir).resolve()
    wanted = {str(value) for value in categories}
    unknown = wanted.difference(PURGE_CATEGORIES)
    if unknown:
        raise ValueError("unknown purge categories: " + ", ".join(sorted(unknown)))

    items = []
    for row in dedupe_rows(read_manifest(outdir / "metadata.jsonl")):
        category = purge_row_category(row)
        if category not in wanted:
            continue
        path = _safe_dataset_file(outdir, row.get("audio_path"))
        size = 0
        relative = ""
        if path is not None and path.is_file():
            try:
                size = path.stat().st_size
            except OSError:
                size = 0
            try:
                relative = str(path.relative_to(outdir)).replace("\\", "/")
            except ValueError:
                path, relative = None, ""
        else:
            path = None
        items.append({
            "category": category,
            "row_id": row.get("id", ""),
            "status": row.get("status", ""),
            "station_id": row.get("station_id", ""),
            "error": str(row.get("error") or "")[:160],
            "path": path,
            "relative_path": relative,
            "duration_sec": float(row.get("duration_sec") or 0),
            "bytes": size,
            "row": row,
        })
    return items


def purge_summary(items: list) -> dict:
    counts = {category: 0 for category in PURGE_CATEGORIES}
    for item in items:
        counts[item["category"]] += 1
    return {
        "count": len(items),
        "audio_files": sum(1 for item in items if item.get("path")),
        "bytes": sum(int(item.get("bytes") or 0) for item in items),
        "duration_sec": sum(float(item.get("duration_sec") or 0)
                            for item in items),
        "counts": counts,
    }


def _archive_removed_rows(outdir: Path, items: list) -> int:
    """Append the rows about to disappear, so a purge is never a black hole."""
    archive = Path(outdir) / REMOVED_ROWS_NAME
    stamp = utcnow().isoformat(timespec="seconds")
    try:
        with archive.open("a", encoding="utf-8") as fh:
            for item in items:
                record = dict(item["row"])
                record["removed_at_utc"] = stamp
                record["removed_reason"] = item["category"]
                fh.write(json.dumps(record, ensure_ascii=False) + "\n")
    except OSError as exc:
        raise RuntimeError(f"could not write {archive}: {exc}") from exc
    return len(items)


def purge_dataset_rows(outdir: Path, categories, delete: bool = False,
                       expected_fingerprint=None) -> dict:
    """Lock, preview, and optionally drop an exactly confirmed row set."""
    outdir = Path(outdir)
    lock = acquire_dataset_lock(outdir, "manifest purge")
    try:
        items = audit_purge_rows(outdir, categories)
        fingerprint = purge_fingerprint(items)
        if (expected_fingerprint is not None
                and fingerprint != tuple(expected_fingerprint)):
            raise RuntimeError(
                "the rows changed after the preview; nothing was removed. "
                "Preview again before confirming")
        result = {"items": items, "fingerprint": fingerprint,
                  **purge_summary(items),
                  "removed_rows": 0, "deleted_files": 0, "failed": []}
        if not (delete and items):
            return result

        _archive_removed_rows(outdir, items)
        deleted_files = 0
        failed = []
        for item in items:
            path = item.get("path")
            if path is None:
                continue
            try:
                path.unlink()
                deleted_files += 1
            except FileNotFoundError:
                continue
            except OSError as exc:
                failed.append((item["row_id"], str(exc)))

        manifest = outdir / "metadata.jsonl"
        drop = {item["row_id"] for item in items}
        keep = [row for row in dedupe_rows(read_manifest(manifest))
                if row.get("id") not in drop]
        tmp = manifest.with_suffix(".jsonl.tmp")
        with tmp.open("w", encoding="utf-8") as fh:
            for row in keep:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
        shutil.move(str(tmp), str(manifest))

        result.update({"removed_rows": len(drop), "deleted_files": deleted_files,
                       "failed": failed})
        try:
            write_exports(outdir, quiet=True)
        except Exception as exc:                           # noqa: BLE001
            log(f"purge succeeded but export refresh failed: {exc!r}")
        return result
    finally:
        release_dataset_lock(lock)


def prime_from_manifest(state: RunState, args) -> None:
    rows = dedupe_rows(read_manifest(state.manifest))
    if not rows:
        return
    for row in rows:
        m = re.search(r"__(\d+)$", row.get("id", ""))
        if m:
            state.prime_seq(row.get("station_id", ""), int(m.group(1)))
    if args.resume:
        with state.lock:
            for row in rows:
                dur = float(row.get("duration_sec") or 0)
                state.recorded_seconds += dur
                state.n_recorded += 1
                for d, k in ((state.per_station, row.get("station_id", "?")),
                             (state.per_language, row.get("station_language", "?")),
                             (state.per_region, row.get("region", "?"))):
                    slot = state._slot(d, k)
                    slot["seconds"] += dur
                    slot["segments"] += 1
                    if row.get("status") == "ok" and row.get("text"):
                        slot["labelled"] += 1
                if row.get("status") == "ok" and row.get("text"):
                    state.n_labelled += 1
                    state.labelled_seconds += dur
        log(f"resume: carried over {len(rows)} segments "
            f"({fmt_hms(state.recorded_seconds)}) towards the target")
    else:
        log(f"manifest already holds {len(rows)} segments; new clips are appended "
            f"(pass --resume to count them towards --hours)")


# --------------------------------------------------------------------------
# Excel / CSV export  (regenerated from metadata.jsonl on every run)
# --------------------------------------------------------------------------
SEGMENT_COLUMNS = [
    ("id", 26), ("audio_path", 46), ("station_id", 24), ("station_name", 26),
    ("region", 16), ("country", 14), ("country_code", 6), ("city", 12),
    ("category", 11), ("station_language", 12), ("asr_lang", 9),
    ("asr_lang_norm", 9), ("asr_lang_prob", 10), ("asr_confidence", 14),
    ("lang_match", 10),
    ("duration_sec", 11), ("recorded_at_utc", 20),
    ("n_chars", 8), ("n_words", 8), ("chars_per_sec", 12), ("voiced_ratio", 11),
    ("dbfs", 8), ("rms", 7), ("peak", 7), ("clipping_ratio", 12),
    ("sample_rate", 10), ("channels", 8), ("stt_backend", 12),
    ("asr_model", 20), ("stt_gateway", 24), ("stt_endpoint", 40),
    ("asr_attempts", 10), ("failover_used", 12),
    ("asr_seconds", 10), ("provider_duration_sec", 20),
    ("provider_latency_ms", 19), ("word_timing_status", 20),
    ("word_timing_mode", 14), ("word_timing_source", 30),
    ("n_words_timed", 14), ("timestamp_request_fallback", 14),
    ("words_json", 34),
    ("transcript_issue", 16), ("recovered", 11), ("n_models", 9),
    ("model_agreement", 15), ("source", 11), ("original_file", 28),
    ("ended_at_pause", 14),
    ("status", 18), ("keep", 6), ("reviewed", 9), ("edited", 8),
    ("lang_edited", 12), ("asr_lang_original", 18),
    ("cleanup_original_status", 22), ("cleanup_original_audio_path", 46),
    ("cleanup_deleted_at_utc", 22),
    ("note", 32), ("error", 26), ("text_original", 70), ("text", 90),
]

# friendly header -> row key, for the human-readable CSV
READABLE_COLUMNS = [
    ("Clip ID", "id"),
    ("Recorded (UTC)", "_recorded_pretty"),
    ("Station", "station_name"),
    ("Country", "country"),
    ("Region", "region"),
    ("City", "city"),
    ("Category", "category"),
    ("Language", "_language_pretty"),
    ("Detected Language", "_detected_pretty"),
    ("Language Confidence", "_lang_conf_pretty"),
    ("Transcript Confidence", "_asr_conf_pretty"),
    ("Language Matches?", "_lang_match_pretty"),
    ("Duration", "_duration_pretty"),
    ("Words", "n_words"),
    ("Timed Words", "n_words_timed"),
    ("Word Timing Status", "_timing_pretty"),
    ("Word Timings File", "words_json"),
    ("Characters", "n_chars"),
    ("Speech Density", "_density_pretty"),
    ("Voiced Frames", "_voiced_pretty"),
    ("Loudness", "_loudness_pretty"),
    ("RMS Amplitude", "rms"),
    ("Peak Amplitude", "peak"),
    ("Clipping", "_clipping_pretty"),
    ("Transcribed By", "_backend_pretty"),
    ("Models Asked", "n_models"),
    ("Models Agree", "_agreement_pretty"),
    ("Needs Checking", "_check_pretty"),
    ("Audio From", "source"),
    ("Label Status", "_status_pretty"),
    ("Checked By Hand", "_reviewed_pretty"),
    ("Transcript", "text"),
    ("Machine Transcript", "text_original"),
    ("Audio File", "audio_path"),
]

def pretty_lang(value: str) -> str:
    if not value:
        return ""
    code = norm_lang(value)
    return LANG_DISPLAY.get(code, str(value).title())


def language_choices() -> list:
    """(display, code) pairs offered when correcting a detected language."""
    pairs = sorted(((f"{name} ({code})", code)
                    for code, name in LANG_DISPLAY.items()),
                   key=lambda item: item[0].casefold())
    return [("(unknown)", "")] + pairs


def fmt_mmss(seconds) -> str:
    try:
        s = float(seconds)
    except (TypeError, ValueError):
        return ""
    return f"{int(s) // 60:d}:{int(s) % 60:02d}"


def readable_view(r: dict) -> dict:
    """Add the derived, display-formatted fields the readable CSV wants."""
    out = dict(r)
    stamp = str(r.get("recorded_at_utc") or r.get("recorded_at") or "")
    out["_recorded_pretty"] = stamp.replace("T", " ").replace("Z", "")
    out["_language_pretty"] = pretty_lang(r.get("station_language"))
    out["_detected_pretty"] = pretty_lang(r.get("asr_lang"))
    prob = r.get("asr_lang_prob")
    out["_lang_conf_pretty"] = (f"{float(prob) * 100:.0f}%"
                                if prob not in (None, "", "None") else "")
    conf = _finite(r.get("asr_confidence"))
    out["_asr_conf_pretty"] = f"{conf * 100:.1f}%" if conf is not None else ""
    lm = r.get("lang_match")
    out["_lang_match_pretty"] = ("yes" if lm is True else
                                 "NO - review" if lm is False else "n/a")
    out["_duration_pretty"] = fmt_mmss(r.get("duration_sec"))
    cps = r.get("chars_per_sec") or 0
    out["_density_pretty"] = f"{float(cps):.1f} chars/s" if cps else ""
    voiced = r.get("voiced_ratio")
    out["_voiced_pretty"] = (f"{float(voiced) * 100:.1f}%"
                             if voiced not in (None, "") else "")
    dbfs = r.get("dbfs")
    out["_loudness_pretty"] = (f"{float(dbfs):.1f} dBFS"
                               if dbfs not in (None, "") else "")
    clipping = r.get("clipping_ratio")
    out["_clipping_pretty"] = (f"{float(clipping) * 100:.3f}%"
                               if clipping not in (None, "") else "")
    backend = str(r.get("stt_backend") or "")
    model = str(r.get("asr_model") or "")
    out["_backend_pretty"] = f"{backend} ({model})" if backend else model
    agreement = _finite(r.get("model_agreement"))
    out["_agreement_pretty"] = (f"{agreement * 100:.0f}%"
                                if agreement is not None else "")
    out["_check_pretty"] = needs_check(r)
    marks = []
    if r.get("edited"):
        marks.append("text edited by hand")
    if r.get("lang_edited"):
        marks.append("language set by hand")
    if not marks and r.get("reviewed"):
        marks.append("approved")
    out["_reviewed_pretty"] = ", ".join(marks)
    timing_status = str(r.get("word_timing_status") or "")
    timing_mode = str(r.get("word_timing_mode") or "")
    out["_timing_pretty"] = (timing_status.replace("_", " ")
                             + (f" ({timing_mode})" if timing_mode else ""))
    status = str(r.get("status") or "")
    if status == "pending":
        out["_status_pretty"] = "pending transcription"
    elif status.startswith("deleted_"):
        out["_status_pretty"] = status.replace("_", " ")
    elif status != "ok":
        out["_status_pretty"] = f"failed: {str(r.get('error') or '')[:60]}"
    elif r.get("transcript_issue") == "no_audio":
        out["_status_pretty"] = str(r.get("note") or "no audio")
    elif not r.get("text"):
        out["_status_pretty"] = "no speech (music/silence)"
    elif lm is False:
        out["_status_pretty"] = "labelled - language mismatch"
    else:
        out["_status_pretty"] = "labelled"
    return out

_ILLEGAL_XLSX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _xl_safe(value):
    if isinstance(value, str):
        value = _ILLEGAL_XLSX.sub(" ", value)
        if len(value) > 32_000:
            value = value[:32_000] + " ...[truncated]"
        return value
    if isinstance(value, bool) or value is None:
        return value
    return value


def _agg(rows: list, key: str) -> list:
    groups: dict = {}
    for r in rows:
        g = groups.setdefault(str(r.get(key) or "unknown"),
                              {"segments": 0, "seconds": 0.0, "labelled": 0,
                               "empty": 0, "failed": 0, "chars": 0, "langs": {},
                               "usable": 0, "usable_seconds": 0.0})
        g["segments"] += 1
        g["seconds"] += float(r.get("duration_sec") or 0)
        g["chars"] += int(r.get("n_chars") or 0)
        if r.get("status") == "ok" and r.get("text"):
            g["labelled"] += 1
        elif r.get("status") == "ok":
            g["empty"] += 1
        else:
            g["failed"] += 1
        # class balance is judged on what training can actually use
        if r.get("keep") and str(r.get("text") or "").strip():
            g["usable"] += 1
            g["usable_seconds"] += float(r.get("duration_sec") or 0)
        if r.get("asr_lang"):
            g["langs"][r["asr_lang"]] = g["langs"].get(r["asr_lang"], 0) + 1

    total_usable = sum(g["usable_seconds"] for g in groups.values())
    biggest = max((g["usable_seconds"] for g in groups.values()), default=0.0)
    out = []
    for name, g in sorted(groups.items(), key=lambda kv: -kv[1]["seconds"]):
        langs = ", ".join(f"{k}:{v}" for k, v in
                          sorted(g["langs"].items(), key=lambda kv: -kv[1])[:5])
        share = (g["usable_seconds"] / total_usable) if total_usable else 0.0
        out.append({
            key: name,
            "segments": g["segments"],
            "audio_hours": round(g["seconds"] / 3600, 4),
            "audio_hms": fmt_hms(g["seconds"]),
            "labelled": g["labelled"],
            "empty": g["empty"],
            "failed": g["failed"],
            "label_rate": round(g["labelled"] / g["segments"], 3) if g["segments"] else 0,
            "usable_clips": g["usable"],
            "usable_hours": round(g["usable_seconds"] / 3600, 4),
            "usable_hms": fmt_hms(g["usable_seconds"]),
            "share_pct": round(100 * share, 2),
            "parity_need_hms": fmt_hms(max(0.0, biggest - g["usable_seconds"])),
            "total_chars": g["chars"],
            "asr_langs_detected": langs,
        })
    return out


BALANCE_VERDICTS = (
    (1.5, "balanced"),
    (3.0, "mild imbalance"),
    (10.0, "imbalanced"),
)


def balance_report(rows: list, key: str = "station_language") -> dict:
    """How evenly usable audio is spread across the classes of one field.

    Measured on usable audio (kept clips with a transcript), because a class
    full of failed clips looks large in the raw counts yet trains nothing.
    """
    groups = [g for g in _agg(rows, key) if g["usable_hours"] > 0]
    total = sum(g["usable_hours"] for g in groups)
    if not groups or total <= 0:
        return {"key": key, "classes": [], "n_classes": 0, "total_hours": 0.0,
                "total_hms": fmt_hms(0), "ratio": 0.0, "verdict": "no usable audio",
                "largest": "", "smallest": "", "even_share_pct": 0.0,
                "parity_need_hms": fmt_hms(0)}
    ordered = sorted(groups, key=lambda g: -g["usable_hours"])
    top, bottom = ordered[0], ordered[-1]
    ratio = (top["usable_hours"] / bottom["usable_hours"]
             if bottom["usable_hours"] > 0 else float("inf"))
    verdict = "severe imbalance"
    for limit, text in BALANCE_VERDICTS:
        if ratio <= limit:
            verdict = text
            break
    deficit = sum(max(0.0, top["usable_hours"] - g["usable_hours"])
                  for g in ordered)
    return {
        "key": key,
        "classes": ordered,
        "n_classes": len(ordered),
        "total_hours": round(total, 4),
        "total_hms": fmt_hms(total * 3600),
        "ratio": round(ratio, 2) if ratio != float("inf") else ratio,
        "verdict": verdict,
        "largest": str(top[key]),
        "smallest": str(bottom[key]),
        "even_share_pct": round(100 / len(ordered), 2),
        "parity_need_hms": fmt_hms(deficit * 3600),
    }


def balance_line(rows: list, key: str = "station_language") -> str:
    """One-line balance verdict for logs and the GUI header."""
    b = balance_report(rows, key)
    if not b["n_classes"]:
        return "balance: no usable audio yet"
    return (f"balance ({b['n_classes']} classes, even share "
            f"{b['even_share_pct']:.1f}%): {b['verdict']}, "
            f"{b['largest']} {b['classes'][0]['share_pct']:.1f}% vs "
            f"{b['smallest']} {b['classes'][-1]['share_pct']:.1f}% "
            f"(x{b['ratio']:.1f}); +{b['parity_need_hms']} needed for parity")


TRANSCRIPT_COLUMNS = [
    ("id", 26), ("station_id", 24), ("station_language", 12), ("gateway", 26),
    ("model", 26), ("used", 6), ("agreement", 11), ("lang", 9),
    ("confidence", 11), ("transcript_issue", 16), ("recovered", 11),
    ("error", 26), ("text", 90),
]


def transcript_rows(rows: list) -> list:
    """One line per clip and model, for clips several models have heard."""
    out = []
    for r in rows:
        for entry in r.get("transcripts") or []:
            out.append({
                **{k: v for k, v in entry.items() if k != "endpoint"},
                "id": r.get("id"), "station_id": r.get("station_id"),
                "station_language": r.get("station_language"),
                "agreement": r.get("model_agreement", ""),
                "used": (entry.get("model") == r.get("asr_model")
                         and entry.get("gateway") == r.get("stt_gateway")),
            })
    return out


def write_excel(outdir: Path, rows: list, stations: list = None) -> Path | None:
    """Rebuild dataset.xlsx from the manifest. Safe to call repeatedly."""
    if openpyxl is None:
        log("openpyxl not installed -- skipping Excel (pip install openpyxl)")
        return None

    wb = openpyxl.Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="2F5597")

    def sheet(title: str, cols: list, data: list, wrap_last=False):
        ws = wb.create_sheet(title)
        ws.append([c[0] if isinstance(c, tuple) else c for c in cols])
        for i, c in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=i)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = Alignment(vertical="center")
            width = c[1] if isinstance(c, tuple) else max(10, len(str(c)) + 2)
            ws.column_dimensions[get_column_letter(i)].width = width
        keys = [c[0] if isinstance(c, tuple) else c for c in cols]
        for r in data:
            ws.append([_xl_safe(r.get(k)) for k in keys])
        ws.freeze_panes = "A2"
        if data:
            ws.auto_filter.ref = (f"A1:{get_column_letter(len(cols))}"
                                  f"{len(data) + 1}")
        if wrap_last and data:
            col = get_column_letter(len(cols))
            for row_i in range(2, len(data) + 2):
                ws[f"{col}{row_i}"].alignment = Alignment(
                    wrap_text=True, vertical="top")
        return ws

    # 1. overview
    total_sec = sum(float(r.get("duration_sec") or 0) for r in rows)
    kept = [r for r in rows if r.get("keep")]
    kept_sec = sum(float(r.get("duration_sec") or 0) for r in kept)
    durs = sorted(float(r.get("duration_sec") or 0) for r in rows)
    overview = [
        {"metric": "generated_at_utc",
         "value": utcnow().isoformat(timespec="seconds")},
        {"metric": "total_segments", "value": len(rows)},
        {"metric": "total_audio_hours", "value": round(total_sec / 3600, 4)},
        {"metric": "total_audio_hms", "value": fmt_hms(total_sec)},
        {"metric": "labelled_segments", "value": len(kept)},
        {"metric": "labelled_audio_hours", "value": round(kept_sec / 3600, 4)},
        {"metric": "empty_transcripts",
         "value": sum(1 for r in rows if r.get("status") == "ok" and not r.get("text"))},
        {"metric": "asr_errors",
         "value": sum(1 for r in rows if r.get("status") == "asr_error")},
        {"metric": "stations", "value": len({r.get("station_id") for r in rows})},
        {"metric": "countries", "value": len({r.get("country") for r in rows})},
        {"metric": "regions", "value": len({r.get("region") for r in rows})},
        {"metric": "languages_declared",
         "value": ", ".join(sorted({str(r.get("station_language")) for r in rows}))},
        {"metric": "languages_detected",
         "value": ", ".join(sorted({str(r.get("asr_lang")) for r in rows if r.get("asr_lang")}))},
        {"metric": "duration_min_sec", "value": round(durs[0], 2) if durs else 0},
        {"metric": "duration_median_sec",
         "value": round(durs[len(durs) // 2], 2) if durs else 0},
        {"metric": "duration_max_sec", "value": round(durs[-1], 2) if durs else 0},
        {"metric": "total_transcript_chars",
         "value": sum(int(r.get("n_chars") or 0) for r in rows)},
        {"metric": "segments_with_word_timings",
         "value": sum(1 for r in rows if r.get("words_json"))},
        {"metric": "total_timed_words",
         "value": sum(int(r.get("n_words_timed") or 0) for r in rows)},
        {"metric": "pending_transcriptions",
         "value": sum(1 for r in rows if r.get("status") == "pending")},
    ]
    sheet("overview", [("metric", 26), ("value", 60)], overview)

    # 2. every clip
    sheet("segments", SEGMENT_COLUMNS, rows, wrap_last=True)

    # 3-6. breakdowns
    for title, key in (("by_language", "station_language"),
                       ("by_region", "region"),
                       ("by_country", "country"),
                       ("by_category", "category"),
                       ("by_station", "station_id")):
        cols = [(key, 24), ("segments", 10), ("audio_hours", 12), ("audio_hms", 12),
                ("labelled", 10), ("empty", 8), ("failed", 8), ("label_rate", 11),
                ("usable_clips", 12), ("usable_hours", 12), ("usable_hms", 12),
                ("share_pct", 10), ("parity_need_hms", 16),
                ("total_chars", 12), ("asr_langs_detected", 34)]
        sheet(title, cols, _agg(rows, key))

    # 7. class balance, judged on usable audio
    balance_rows = []
    for title, key in (("language", "station_language"), ("region", "region"),
                       ("country", "country"), ("category", "category")):
        b = balance_report(rows, key)
        balance_rows.append({
            "grouping": title, "classes": b["n_classes"],
            "usable_audio": b["total_hms"], "verdict": b["verdict"],
            "max_min_ratio": b["ratio"], "even_share_pct": b["even_share_pct"],
            "largest": b["largest"], "smallest": b["smallest"],
            "need_for_parity": b["parity_need_hms"],
        })
        for g in b["classes"]:
            balance_rows.append({
                "grouping": f"  {title}", "classes": "",
                "usable_audio": g["usable_hms"], "verdict": str(g[key]),
                "max_min_ratio": "", "even_share_pct": g["share_pct"],
                "largest": "", "smallest": "",
                "need_for_parity": g["parity_need_hms"],
            })
    sheet("balance", [("grouping", 14), ("verdict", 30), ("classes", 9),
                      ("usable_audio", 14), ("even_share_pct", 15),
                      ("max_min_ratio", 14), ("need_for_parity", 16),
                      ("largest", 22), ("smallest", 22)], balance_rows)

    # 7. station inventory
    inv_rows: dict = {}
    for r in rows:
        inv_rows.setdefault(r.get("station_id"), dict(r))
    inventory = []
    seen_ids = set()
    for st in (stations or []):
        base = st.meta()
        base["enabled"] = st.enabled
        base["notes"] = st.notes
        inventory.append(base)
        seen_ids.add(st.id)
    for sid, r in inv_rows.items():
        if sid in seen_ids:
            continue
        inventory.append({k: r.get(k) for k in
                          ("station_id", "station_name", "station_url", "region",
                           "country", "country_code", "city", "category",
                           "station_language")})
    counts = {g["station_id"]: g for g in _agg(rows, "station_id")}
    for row in inventory:
        g = counts.get(row.get("station_id"), {})
        row["segments"] = g.get("segments", 0)
        row["audio_hms"] = g.get("audio_hms", "0h00m00s")
        row["labelled"] = g.get("labelled", 0)
    sheet("stations", [("station_id", 26), ("station_name", 28), ("region", 16),
                       ("country", 14), ("country_code", 6), ("city", 12),
                       ("category", 12), ("station_language", 12),
                       ("segments", 10), ("audio_hms", 12), ("labelled", 10),
                       ("enabled", 8), ("notes", 34), ("station_url", 70)],
          inventory)

    # 8. rows needing attention
    problems = [r for r in rows
                if r.get("status") != "ok" or not r.get("text")
                or r.get("lang_match") is False or needs_check(r)]
    sheet("review_queue", SEGMENT_COLUMNS, problems, wrap_last=True)

    # 9. every model's answer, when clips were sent to more than one
    answers = transcript_rows(rows)
    if answers:
        sheet("transcripts", TRANSCRIPT_COLUMNS, answers, wrap_last=True)

    del wb["Sheet"]

    target = outdir / "dataset.xlsx"
    try:
        wb.save(target)
    except PermissionError:
        alt = outdir / f"dataset_{utcnow().strftime('%Y%m%dT%H%M%SZ')}.xlsx"
        wb.save(alt)
        log(f"dataset.xlsx is open in Excel -- wrote {alt.name} instead")
        return alt
    return target


PROVENANCE_KEYS = ("region", "country", "country_code", "city", "category",
                   "station_name", "station_url", "station_language")


def enrich_rows(rows: list, stations: list = None) -> int:
    """Backfill region/country/category onto rows written by older versions.

    Matches on station_id against the current station list. Rows whose station
    is no longer in the config keep 'unknown' rather than being dropped.
    """
    by_id = {st.id: st.meta() for st in (stations or [])}
    # station ids can be renamed between runs; the stream URL usually is not
    by_url = {st.url: st.meta() for st in (stations or [])}
    filled = 0
    for r in rows:
        missing = [k for k in PROVENANCE_KEYS if not r.get(k)]
        if not missing:
            continue
        meta = by_id.get(r.get("station_id")) or by_url.get(r.get("station_url"))
        for k in missing:
            if meta and meta.get(k):
                r[k] = meta[k]
            else:
                r.setdefault(k, "unknown" if k != "city" else "")
                if not r[k]:
                    r[k] = "unknown" if k != "city" else ""
        # keep older field names working
        if not r.get("recorded_at_utc") and r.get("recorded_at"):
            r["recorded_at_utc"] = r["recorded_at"]
        filled += 1
    return filled


def write_exports(outdir: Path, stations: list = None, quiet: bool = False) -> None:
    rows = dedupe_rows(read_manifest(outdir / "metadata.jsonl"))
    if not rows:
        return
    filled = enrich_rows(rows, stations)
    if filled and not quiet:
        log(f"backfilled station metadata (region/country/category) onto "
            f"{filled} older row(s)")
    keys = [c[0] for c in SEGMENT_COLUMNS]

    csv_path = outdir / "manifest.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=keys, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)

    # human-readable CSV: friendly headers, formatted values, sorted sensibly
    read_path = outdir / "dataset_readable.csv"
    ordered = sorted(rows, key=lambda r: (str(r.get("country") or ""),
                                          str(r.get("station_name") or ""),
                                          str(r.get("recorded_at_utc")
                                              or r.get("recorded_at") or "")))
    with read_path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow([label for label, _ in READABLE_COLUMNS])
        for r in ordered:
            view = readable_view(r)
            w.writerow([view.get(key, "") for _, key in READABLE_COLUMNS])

    kept = [r for r in rows if r.get("keep") and r.get("audio_path")]
    hf_path = outdir / "metadata.csv"          # HF audiofolder convention
    with hf_path.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["file_name", "transcription", "language", "asr_lang",
                    "region", "country", "category", "station", "duration",
                    "voiced_ratio", "dbfs", "rms", "peak", "clipping_ratio",
                    "asr_confidence", "word_timings", "n_words_timed",
                    "word_timing_status", "source", "model_agreement",
                    "transcript_issue"])
        for r in kept:
            w.writerow([r.get("audio_path"), r.get("text"),
                        r.get("station_language"), r.get("asr_lang"),
                        r.get("region"), r.get("country"), r.get("category"),
                        r.get("station_id"), r.get("duration_sec"),
                        r.get("voiced_ratio"), r.get("dbfs"), r.get("rms"),
                        r.get("peak"), r.get("clipping_ratio"),
                        r.get("asr_confidence", ""),
                        r.get("words_json"), r.get("n_words_timed", 0),
                        r.get("word_timing_status", ""),
                        r.get("source") or "radio",
                        r.get("model_agreement", ""),
                        r.get("transcript_issue", "")])

    answers = transcript_rows(rows)
    if answers:
        with (outdir / "transcripts.csv").open("w", encoding="utf-8-sig",
                                               newline="") as fh:
            w = csv.DictWriter(fh, extrasaction="ignore",
                               fieldnames=[c[0] for c in TRANSCRIPT_COLUMNS])
            w.writeheader()
            w.writerows(answers)

    xlsx = write_excel(outdir, rows, stations)
    if not quiet:
        total = sum(float(r.get("duration_sec") or 0) for r in rows)
        kept_s = sum(float(r.get("duration_sec") or 0) for r in kept)
        log(f"export: {len(rows)} clips / {fmt_hms(total)} written to")
        log(f"  {xlsx.name if xlsx else '(xlsx skipped)':<22} "
            f"Excel workbook (incl. class balance)")
        log(f"  {read_path.name:<22} human-readable CSV")
        log(f"  {csv_path.name:<22} full flat CSV (all {len(keys)} fields)")
        log(f"  {hf_path.name:<22} training file, {len(kept)} usable clips "
            f"/ {fmt_hms(kept_s)}")


# --------------------------------------------------------------------------
# commands
# --------------------------------------------------------------------------
def probe_stream(url: str, ffmpeg: str, seconds: float) -> dict:
    cmd = [ffmpeg, "-nostdin", "-hide_banner", "-loglevel", "error",
           "-user_agent", USER_AGENT, "-rw_timeout", "15000000",
           "-t", str(seconds), "-i", url,
           "-vn", "-ac", str(CHANNELS), "-ar", str(SAMPLE_RATE), "-f", "s16le", "-"]
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=seconds + 25,
                              **HIDDEN)
    except subprocess.TimeoutExpired:
        return {"ok": False, "error": "timeout", "rms": 0, "seconds": 0.0}
    pcm = proc.stdout
    if len(pcm) < BYTES_PER_SEC // 2:
        err = proc.stderr.decode("utf-8", "replace").strip().splitlines()
        return {"ok": False, "error": (err[-1] if err else "no audio produced"),
                "rms": 0, "seconds": len(pcm) / BYTES_PER_SEC}
    return {"ok": True, "error": "", "rms": analyze_pcm(pcm)["rms"],
            "seconds": len(pcm) / BYTES_PER_SEC}


def probe_all(stations: list, ffmpeg: str, bounds: tuple, workers: int,
              on_begin=None, on_result=None, should_stop=None) -> dict:
    """Probe every station in parallel. Returns {station_id: result}.

    on_begin(station) fires as each probe starts and on_result(station, result)
    as each finishes, so a UI can report progress instead of waiting for the
    whole batch. should_stop() is polled between probes so a long batch can be
    abandoned promptly; already-finished results are still returned.
    """
    results: dict = {}
    lock = threading.Lock()
    work = list(stations)

    def cancelled() -> bool:
        if should_stop is None:
            return False
        try:
            return bool(should_stop())
        except Exception:                                  # noqa: BLE001
            return False

    def worker():
        while True:
            if cancelled():
                return
            with lock:
                if not work:
                    return
                st = work.pop(0)
            if on_begin:
                try:
                    on_begin(st)
                except Exception:                          # noqa: BLE001
                    pass
            secs = pick_seconds(bounds)
            res = probe_stream(st.url, ffmpeg, secs)
            res["asked"] = secs
            with lock:
                results[st.id] = res
            if on_result:
                try:
                    on_result(st, res)
                except Exception:                          # noqa: BLE001
                    pass

    threads = [threading.Thread(target=worker, daemon=True)
               for _ in range(max(1, workers))]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    if cancelled():
        log(f"probe cancelled after {len(results)}/{len(stations)} stream(s)",
            level=2)
    return results


def cmd_probe(args) -> int:
    stations = filter_stations(load_stations(Path(args.config)),
                              args.only, args.exclude)
    lo, hi = args.probe_seconds
    span = f"{lo:.0f}s" if hi <= lo else f"random {lo:.0f}-{hi:.0f}s"
    log(f"probing {len(stations)} station(s), {span} each, "
        f"{args.probe_workers} at a time")
    raw = probe_all(stations, args.ffmpeg, args.probe_seconds,
                    args.probe_workers)
    results = {sid: (None, res) for sid, res in raw.items()}

    ok, bad = 0, []
    for st in stations:
        _, res = results.get(st.id, (st, {"ok": False, "error": "not probed",
                                          "rms": 0, "seconds": 0}))
        if res["ok"]:
            ok += 1
            log(f"  OK    {st.id:<30} {res['seconds']:5.1f}s "
                f"rms={res['rms']:<6} {st.country:<15} {st.language:<11}"
                f"{st.category}")
        else:
            bad.append(st.id)
            log(f"  FAIL  {st.id:<30} {res['error'][:96]}")
    log(f"{ok}/{len(stations)} stations reachable")
    if bad:
        log("unreachable: " + ", ".join(bad))
        log("tip: set \"enabled\": false on dead entries, or run "
            "discover_stations.py --speech-only to find replacements")
    return 0 if ok else 2


def cmd_collect(args) -> int:
    stations = filter_stations(load_stations(Path(args.config)),
                              args.only, args.exclude)
    outdir = Path(args.outdir)
    (outdir / "audio").mkdir(parents=True, exist_ok=True)
    args._outdir = outdir

    if args.workers <= 0:
        args.workers = max(4, min(16, len(stations)))

    if args.preflight:
        log(f"preflight: checking {len(stations)} stream(s)...")
        res = probe_all(stations, args.ffmpeg, (3.0, 6.0), 8)
        dead = [s for s in stations if not res.get(s.id, {}).get("ok")]
        alive = [s for s in stations if res.get(s.id, {}).get("ok")]
        for s in dead:
            log(f"  skipping {s.id:<28} "
                f"{res.get(s.id, {}).get('error', 'unreachable')[:70]}")
        if not alive:
            log("no reachable streams -- nothing to record")
            return 2
        log(f"preflight: {len(alive)}/{len(stations)} reachable"
            + (f", {len(dead)} skipped this run" if dead else ""))
        stations = alive

    target_seconds = args.hours * 3600 if args.hours else float("inf")
    state = RunState(target_seconds, outdir)
    prime_from_manifest(state, args)

    sampler = LengthSampler(args.min_sec, args.max_sec)
    work_q: "queue.Queue" = queue.Queue()      # unbounded: never stall a recorder

    (outdir / "run_config.json").write_text(json.dumps(
        build_run_config(args, stations, "cli"), ensure_ascii=False, indent=2),
        encoding="utf-8")

    def on_sigint(signum, frame):              # noqa: ARG001
        if state.stop.is_set():
            log("second Ctrl+C -- exiting immediately")
            os._exit(1)
        log("Ctrl+C -- closing streams, flushing the ASR queue, then exporting...")
        state.stop.set()

    signal.signal(signal.SIGINT, on_sigint)

    try:
        run_lock = acquire_dataset_lock(outdir, "collection")
    except RuntimeError as exc:
        log(f"cannot start collection: {exc}")
        return 2

    labellers = [Labeller(i, args, state, work_q) for i in range(args.workers)]
    for t in labellers:
        t.start()
    recorders = [Recorder(st, args, state, sampler, work_q) for st in stations]
    for t in recorders:
        t.start()

    langs = sorted({s.language for s in stations})
    regions = sorted({s.region for s in stations})
    log(f"recording {len(stations)} stations -> {outdir}")
    log(f"  languages: {', '.join(langs)}")
    log(f"  regions:   {', '.join(regions)}")
    log(f"  target: {'unbounded' if args.hours is None else fmt_hms(target_seconds)}"
        f" of audio | asr_workers={args.workers} | model={args.model}")
    log(f"  {args.workers} ASR worker(s) label clips as soon as each one is "
        f"written; recording never waits for transcription")

    deadline = time.monotonic() + args.max_runtime * 3600 if args.max_runtime else None
    last_report = last_xlsx = last_board = time.monotonic()
    try:
        while not state.stop.is_set():
            if all(not t.is_alive() for t in recorders):
                log("every recorder stopped -- nothing left to capture")
                break
            if deadline and time.monotonic() > deadline:
                log("wall-clock limit reached")
                break
            now = time.monotonic()
            if args.status_every and now - last_board > args.status_every:
                last_board = now
                status_board(state, stations, work_q.qsize())
            if now - last_report > args.report_every:
                last_report = now
                report(state, target_seconds, backlog=work_q.qsize())
            if args.xlsx_every and now - last_xlsx > args.xlsx_every:
                last_xlsx = now
                write_exports(outdir, stations, quiet=True)
                log(f"[XLSX] refreshed {outdir / 'dataset.xlsx'}", level=2)
            time.sleep(1.0)
    finally:
        state.stop.set()
        for t in recorders:
            t.join()
        pending = work_q.qsize()
        if pending:
            log(f"draining ASR queue: {pending} clip(s) still to label "
                f"(Ctrl+C is safe, `retry` picks up the rest)")
        while pending:
            time.sleep(2.0)
            left = work_q.qsize()
            if left != pending:
                pending = left
                log(f"[DRAIN] {left} clip(s) left to label", level=1)
        work_q.join()
        for _ in labellers:
            work_q.put(None)
        for t in labellers:
            t.join()
        release_dataset_lock(run_lock)

    report(state, target_seconds, final=True)
    write_exports(outdir, stations)
    return 0


PHASE_ORDER = {"recording": 0, "analysing": 1, "saving": 2, "warmup": 3,
               "waiting": 4, "connecting": 5, "reconnecting": 6,
               "stalled": 7, "gave-up": 8, "stopped": 9}


def status_board(state: RunState, stations: list, backlog: int) -> None:
    """Print a live 'what is every station doing right now' table."""
    with state.lock:
        status = {k: dict(v) for k, v in state.station_status.items()}
        inflight = dict(state.asr_inflight)
        recorded = state.recorded_seconds
        labelled_n = state.n_labelled
        target = state.target_seconds
        elapsed = time.monotonic() - state.started_at
        mib = state.bytes_written / (1024 * 1024)

    rate = recorded / elapsed if elapsed > 0 else 0
    eta = ""
    if target != float("inf") and rate > 0 and recorded < target:
        eta = f"  eta {fmt_hms((target - recorded) / rate)}"

    lines = [
        "",
        "=" * 108,
        f" LIVE  elapsed {fmt_hms(elapsed)} | audio {fmt_hms(recorded)}"
        + ("" if target == float("inf") else f" / {fmt_hms(target)}"
           f" ({100 * recorded / target:.1f}%)")
        + f" | {rate:.1f}x realtime{eta}",
        f"       labelled {labelled_n} clips | asr queue {backlog} | "
        f"{len(inflight)} transcribing now | {mib:,.0f} MiB on disk",
        "-" * 108,
        f" {'station':<26} {'lang':<10} {'cc':<3} {'phase':<13} "
        f"{'now':<22} {'clips':>5} {'lbl':>4} {'last':<10}",
    ]
    for st in sorted(stations, key=lambda s: (
            PHASE_ORDER.get(status.get(s.id, {}).get("phase", "connecting"), 5),
            s.id)):
        s = status.get(st.id, {})
        phase = s.get("phase", "starting")
        detail = str(s.get("detail", ""))[:22]
        lines.append(
            f" {st.id:<26} {st.language[:10]:<10} {(st.country_code or '--'):<3} "
            f"{phase:<13} {detail:<22} {s.get('clips', 0):>5} "
            f"{s.get('labelled', 0):>4} {str(s.get('last_lang', ''))[:10]:<10}")
    lines.append("=" * 108)
    with _print_lock:
        print("\n".join(lines), flush=True)


def report(state: RunState, target: float, final: bool = False,
           backlog: int = 0) -> None:
    s = state.snapshot()
    pct = ("" if target == float("inf")
           else f" ({100 * s['recorded_seconds'] / target:5.1f}%)")
    head = "FINAL" if final else "progress"
    log(f"--- {head}: {fmt_hms(s['recorded_seconds'])} recorded{pct} | "
        f"labelled {fmt_hms(s['labelled_seconds'])} | clips={s['n_recorded']} "
        f"ok={s['n_labelled']} empty={s['n_empty']} failed={s['n_failed']} "
        f"skipped-silent={s['n_silent_skipped']} "
        f"dropped-backpressure={s['n_backpressure_dropped']}"
        + (f" | asr-backlog={backlog}" if backlog else ""))

    # Transcription runs alongside recording, so say so plainly: a slow or
    # failing gateway used to look like "ASR only starts at the end".
    if not final:
        with state.lock:
            inflight = dict(state.asr_inflight)
        if inflight or backlog:
            now = time.monotonic()
            oldest = max((now - started for _, _, started in inflight.values()),
                         default=0.0)
            log(f"    ASR runs while recording: {len(inflight)} request(s) "
                f"in flight, {backlog} clip(s) queued"
                + (f", oldest request {oldest:.0f}s old" if oldest else ""))
            if oldest > 90 or (backlog > 25 and not inflight):
                log("    labelling is falling behind the recorders: the ASR "
                    "gateway is slow or failing. Recording continues and "
                    "clips stay queued; check [FOVR]/[FAIL] lines, then "
                    "`retry` afterwards.", level=0)
    if final:
        for title, data in (("language", s["per_language"]),
                            ("region", s["per_region"]),
                            ("station", s["per_station"])):
            log(f"    by {title}:")
            for k, v in sorted(data.items(), key=lambda kv: -kv[1]["seconds"]):
                log(f"      {k:<30} {fmt_hms(v['seconds']):>10} "
                    f"clips={v['segments']:<5} labelled={v['labelled']:<5} "
                    f"empty={v['empty']}")


def cmd_retry(args) -> int:
    outdir = Path(args.outdir)
    args._outdir = outdir
    manifest = outdir / "metadata.jsonl"
    rows = dedupe_rows(read_manifest(manifest))
    if not rows:
        log("nothing in the manifest yet")
        return 1

    def needs_work(row: dict) -> bool:
        status = row.get("status")
        if status == "pending":
            return bool(args.retry_pending)
        if status != "ok":
            return True
        if row.get("transcript_issue") == "cut_off" and not row.get("reviewed"):
            return True
        return bool(args.retry_empty) and not row.get("text")

    todo = [row for row in rows if needs_work(row) and row.get("audio_path")]
    if not todo:
        log("no clips need re-labelling")
        return 0
    log(f"re-labelling {len(todo)} clip(s) through the routed ASR chain")

    stations = load_station_contexts(args.config)
    station_objects = {station.id: station for station in stations}
    session = requests.Session()
    fixed = 0
    for row in todo:
        path = outdir / row["audio_path"]
        if not path.exists():
            row["status"] = "missing_audio"
            row["error"] = "audio file not found"
            continue
        station = station_context_from_row(row, station_objects)
        effective = args_for_station(args, station)
        remove_word_timings(outdir, row["id"])
        row.update({
            "words_json": "",
            "n_words_timed": 0,
            "word_timing_status": "pending",
            "word_timing_mode": "",
            "word_timing_source": "",
            "timestamp_request_fallback": False,
            # stale provider provenance from the previous attempt
            "asr_confidence": "",
            "provider_duration_sec": "",
            "provider_latency_ms": "",
        })
        started = time.monotonic()
        try:
            result = transcribe_clip(path, args, session, station=station)
        except Exception as exc:                           # noqa: BLE001
            elapsed = round(time.monotonic() - started, 2)
            row.update({
                "status": "asr_error",
                "error": f"{type(exc).__name__}: {exc}",
                "asr_seconds": elapsed,
                "stt_backend": getattr(effective, "backend", "qwen"),
                "asr_model": backend_model(effective),
                "word_timing_status": "asr_error",
                **failure_provenance(exc, args, station),
            })
            log(f"  still failing: {row['id']} after "
                f"{row['asr_attempts']} attempt(s) ({row['error'][:80]})")
            continue

        elapsed = round(time.monotonic() - started, 2)
        row.update(label_fields(result, row, station, elapsed))
        apply_word_timing_metadata(
            row, result, outdir, row["id"],
            bool(getattr(args, "save_word_timings", True)))
        fixed += 1
        log(f"  relabelled {row['id']} [{result['lang'] or '?'}] "
            f"{len(result['text'])} chars via {result.get('gateway', '?')} "
            f"({result.get('attempts', 1)} attempt(s), {elapsed:.1f}s)")

    tmp = manifest.with_suffix(".jsonl.tmp")
    with tmp.open("w", encoding="utf-8") as fh:
        for row in rows:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    shutil.move(str(tmp), str(manifest))
    log(f"re-labelled {fixed}/{len(todo)}; manifest rewritten")
    write_exports(outdir, stations or None)
    return 0


_PUNCT = re.compile(r"[\s\.,!?;:'\"()\[\]{}<>\-_/\\|`~@#$%^&*+=" +
                    "\u3000\u3001\u3002\uff0c\uff01\uff1f\uff1b\uff1a"
                    "\u201c\u201d\u2018\u2019\uff08\uff09\u300a\u300b]+")


def normalise_for_compare(text: str) -> str:
    """Strip case, punctuation and spacing so we compare words, not formatting."""
    return _PUNCT.sub("", (text or "").casefold())


def text_similarity(a: str, b: str) -> float:
    """0..1 agreement between two transcripts of the same audio.

    autojunk=False matters: difflib's default heuristic treats characters that
    occur in more than 1% of a sequence longer than 200 chars as junk, which
    collapses the ratio for long transcripts.
    """
    import difflib
    na, nb = normalise_for_compare(a), normalise_for_compare(b)
    if not na and not nb:
        return 1.0
    if not na or not nb:
        return 0.0
    return difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio()


def cmd_crosscheck(args) -> int:
    """Re-transcribe a sample with the other backend and measure agreement.

    Designed for a limited credit budget: instead of paying to label the whole
    dataset, label a stratified sample and use it to judge label quality.
    """
    outdir = Path(args.outdir)
    args._outdir = outdir
    manifest = outdir / "metadata.jsonl"
    rows = dedupe_rows(read_manifest(manifest))
    if not rows:
        log("nothing in the manifest yet")
        return 1

    pool = [r for r in rows
            if r.get("status") == "ok" and r.get("text")
            and r.get("audio_path")
            and (outdir / r["audio_path"]).exists()
            and r.get("stt_backend", "qwen") != args.backend]
    if not pool:
        log(f"no clips to compare (need clips not already labelled by "
            f"{args.backend})")
        return 1

    # stratify by station so the sample spans languages and regions
    by_station: dict = {}
    for r in pool:
        by_station.setdefault(r.get("station_id"), []).append(r)
    rng = random.Random(args.seed)
    for v in by_station.values():
        rng.shuffle(v)
    sample, keys = [], sorted(by_station)
    while len(sample) < args.sample and any(by_station[k] for k in keys):
        for k in keys:
            if by_station[k] and len(sample) < args.sample:
                sample.append(by_station[k].pop())

    budget_sec = sum(float(r.get("duration_sec") or 0) for r in sample)
    log(f"cross-checking {len(sample)} clip(s) ({fmt_hms(budget_sec)} of audio) "
        f"across {len(by_station)} station(s)")
    log(f"  reference : existing labels")
    log(f"  challenger: {args.backend}:{backend_model(args)}")

    session = requests.Session()
    stations = load_station_contexts(args.config)
    station_objects = {station.id: station for station in stations}
    results = []
    for i, row in enumerate(sample, 1):
        path = outdir / row["audio_path"]
        station = station_context_from_row(row, station_objects)
        started = time.monotonic()
        try:
            alt = transcribe_with_failover(path, args, session,
                                           station=station)
        except Exception as exc:                           # noqa: BLE001
            elapsed = round(time.monotonic() - started, 2)
            log(f"  [{i}/{len(sample)}] {row['id']}: FAILED after "
                f"{getattr(exc, 'attempts', 0)} attempt(s) in {elapsed:.1f}s "
                f"{exc}"[:160])
            continue
        elapsed = round(time.monotonic() - started, 2)
        ratio = text_similarity(row.get("text", ""), alt["text"])
        lang_same = norm_lang(row.get("asr_lang")) == norm_lang(alt["lang"])
        rec = {
            "id": row["id"],
            "station_id": row.get("station_id"),
            "country": row.get("country"),
            "station_language": row.get("station_language"),
            "duration_sec": row.get("duration_sec"),
            "ref_backend": row.get("stt_backend", "qwen"),
            "ref_model": row.get("asr_model"),
            "ref_lang": row.get("asr_lang"),
            "ref_chars": len(row.get("text") or ""),
            "alt_backend": alt.get("backend"),
            "alt_model": alt.get("model"),
            "alt_endpoint": alt.get("endpoint", ""),
            "alt_gateway": alt.get("gateway", ""),
            "alt_attempts": alt.get("attempts", 1),
            "alt_failover_used": bool(alt.get("failover")),
            "alt_asr_seconds": elapsed,
            "alt_lang": alt.get("lang"),
            "alt_lang_prob": alt.get("lang_prob"),
            "alt_chars": len(alt["text"]),
            "similarity": round(ratio, 4),
            "languages_agree": lang_same,
            "ref_text": row.get("text", ""),
            "alt_text": alt["text"],
        }
        results.append(rec)
        log(f"  [{i}/{len(sample)}] {row['id']:<30} sim={ratio:.2f} "
            f"lang {norm_lang(row.get('asr_lang')) or '?'}/"
            f"{norm_lang(alt['lang']) or '?'} "
            f"chars {rec['ref_chars']}/{rec['alt_chars']} via "
            f"{alt.get('gateway', '?')}")

    if not results:
        log("no comparisons completed")
        return 2

    out_json = outdir / "crosscheck.jsonl"
    with out_json.open("a", encoding="utf-8") as fh:
        for rec in results:
            fh.write(json.dumps(rec, ensure_ascii=False) + "\n")

    out_csv = outdir / "crosscheck_readable.csv"
    with out_csv.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Clip ID", "Station", "Country", "Language", "Duration",
                    "Reference Model", "Challenger Model", "Challenger Gateway",
                    "Challenger Endpoint", "ASR Attempts", "Failover Used?",
                    "Reference Language", "Challenger Language",
                    "Languages Agree?", "Text Similarity",
                    "Reference Characters", "Challenger Characters",
                    "Reference Transcript", "Challenger Transcript"])
        for r in sorted(results, key=lambda x: x["similarity"]):
            w.writerow([r["id"], r["station_id"], r["country"],
                        pretty_lang(r["station_language"]),
                        fmt_mmss(r["duration_sec"]),
                        f"{r['ref_backend']} ({r['ref_model']})",
                        f"{r['alt_backend']} ({r['alt_model']})",
                        r["alt_gateway"], r["alt_endpoint"], r["alt_attempts"],
                        "yes" if r["alt_failover_used"] else "no",
                        pretty_lang(r["ref_lang"]), pretty_lang(r["alt_lang"]),
                        "yes" if r["languages_agree"] else "NO",
                        f"{r['similarity'] * 100:.0f}%",
                        r["ref_chars"], r["alt_chars"],
                        r["ref_text"], r["alt_text"]])

    sims = sorted(r["similarity"] for r in results)
    agree = sum(1 for r in results if r["languages_agree"])
    print()
    print(f"  clips compared        : {len(results)}")
    print(f"  audio spent           : {fmt_hms(budget_sec)}")
    print(f"  languages agree       : {agree}/{len(results)} "
          f"({100 * agree / len(results):.0f}%)")
    print(f"  text similarity mean  : {sum(sims) / len(sims) * 100:.1f}%")
    print(f"  text similarity median: {sims[len(sims) // 2] * 100:.1f}%")
    print(f"  worst 3               : "
          f"{', '.join(f'{s * 100:.0f}%' for s in sims[:3])}")
    per_lang: dict = {}
    for r in results:
        per_lang.setdefault(r["station_language"], []).append(r["similarity"])
    print("  by language:")
    for lang, vals in sorted(per_lang.items(), key=lambda kv: -len(kv[1])):
        print(f"    {pretty_lang(lang):<22} n={len(vals):<4} "
              f"mean similarity {sum(vals) / len(vals) * 100:.1f}%")
    log(f"wrote {out_csv.name} (sorted worst-first) and {out_json.name}")
    log("low similarity means the two models disagree: check those clips first")
    return 0


def cmd_multi(args) -> int:
    """Send clips you already have to more models and keep every answer."""
    outdir = Path(args.outdir)
    args._outdir = outdir
    if not getattr(args, "_also_profiles", None):
        log("name at least one extra model with --also, for example "
            "--also deepgram-nova-3. Available: "
            + ", ".join(p["id"] for p in getattr(args, "_profiles", [])))
        return 1
    try:
        lock = acquire_dataset_lock(outdir, "multi-model transcription")
    except RuntimeError as exc:
        log(f"cannot start: {exc}")
        return 2
    try:
        done = _multi_locked(args, outdir)
    finally:
        release_dataset_lock(lock)
    if done:
        write_exports(outdir, load_station_contexts(args.config) or None)
    return 0


def multi_plan(args, outdir: Path) -> list:
    """[(row, station, extras still to ask), ...] for the multi command."""
    stations = {s.id: s for s in load_station_contexts(args.config)}
    only = [w.lower() for w in (args.only or [])]
    exclude = [w.lower() for w in (args.exclude or [])]
    chosen = getattr(args, "_only_ids", None)          # ticked in the window
    plan = []
    for row in dedupe_rows(read_manifest(outdir / "metadata.jsonl")):
        if row.get("status") != "ok" or not row.get("audio_path"):
            continue
        if row.get("transcript_issue") == "no_audio":
            continue
        if chosen and row["id"] not in chosen:
            continue
        blob = " ".join(str(row.get(k, "")) for k in (
            "station_id", "station_name", "station_language", "region",
            "country", "country_code", "category")).lower()
        if only and not any(w in blob for w in only):
            continue
        if any(w in blob for w in exclude):
            continue
        if not (outdir / row["audio_path"]).exists():
            continue
        station = station_context_from_row(row, stations)
        have = [e for e in (row.get("transcripts") or []) if not e.get("error")]
        have.append({"endpoint": row.get("stt_endpoint"),
                     "model": row.get("asr_model")})
        extras = []
        for profile in args._also_profiles:
            clone = copy.copy(args)
            clone._route_table, clone.fallback = {}, []
            clone._primary_profile = {**profile, "fallbacks": []}
            eff = apply_profile(clone, clone._primary_profile)
            asked = {"endpoint": resolve_endpoint(eff),
                     "model": backend_model(eff)}
            if args.redo or not any(same_model(asked, e) for e in have):
                extras.append((profile.get("label") or profile["id"], eff))
        if extras:
            plan.append((row, station, extras))
    if args.sample and len(plan) > args.sample:
        plan = random.Random(args.seed).sample(plan, args.sample)
    return plan


def _multi_locked(args, outdir: Path) -> int:
    from concurrent.futures import ThreadPoolExecutor, as_completed
    plan = multi_plan(args, outdir)
    if not plan:
        log("every clip already has a transcript from those models")
        return 0
    audio = sum(float(row.get("duration_sec") or 0) * len(extras)
                for row, _, extras in plan)
    log(f"sending {len(plan)} clip(s) to "
        f"{', '.join(p.get('label') or p['id'] for p in args._also_profiles)} "
        f"({fmt_hms(audio)} of audio in total)")

    def work(item):
        row, station, extras = item
        path = outdir / row["audio_path"]
        problem, pcm = read_clip(path)
        if problem:
            return row, no_audio_result(problem), True, 0.0
        started = time.monotonic()
        fresh = ask_extra_models(path, pcm, extras, station)
        known = list(row.get("transcripts") or [])
        if not known:
            # the label the row already has takes part like any other model
            known = [{"gateway": row.get("stt_gateway") or row.get("asr_model"),
                      "backend": row.get("stt_backend"),
                      "model": row.get("asr_model"),
                      "endpoint": row.get("stt_endpoint"),
                      "lang": row.get("asr_lang"),
                      "lang_prob": _finite(row.get("asr_lang_prob")),
                      "confidence": _finite(row.get("asr_confidence")),
                      "text": (row.get("text_original") if row.get("edited")
                               else row.get("text")) or "",
                      "transcript_issue": row.get("transcript_issue")}]
        known = [e for e in known if not any(same_model(e, r) for r in fresh)]
        combined = combine_results(known + fresh)
        changed = combined["text"] != (row.get("text") or "")
        return row, combined, changed, round(time.monotonic() - started, 2)

    updates, finished, relabelled = {}, 0, 0

    def flush():
        if updates:
            update_manifest_rows(outdir, updates)
            updates.clear()

    pool = ThreadPoolExecutor(max_workers=max(1, args.workers))
    try:
        jobs = [pool.submit(work, item) for item in plan]
        for job in as_completed(jobs):
            row, result, changed, seconds = job.result()
            finished += 1
            patch = quality_fields(result)
            # a transcript a person has checked is never replaced
            if changed and not row.get("reviewed") and not row.get("edited"):
                station = station_context_from_row(row)
                patch = label_fields(result, row, station, seconds)
                remove_word_timings(outdir, row["id"])
                apply_word_timing_metadata(
                    patch, result, outdir, row["id"],
                    bool(getattr(args, "save_word_timings", True)))
                relabelled += 1
            updates[row["id"]] = patch
            agreement = result.get("model_agreement")
            log(f"  [{finished}/{len(plan)}] {row['id']:<30} "
                f"{result.get('n_models', 0)} models"
                + (f", {agreement * 100:.0f}% agreement"
                   if agreement is not None else "")
                + (f", now using {result.get('gateway')}" if changed else ""))
            if len(updates) >= 20:
                flush()                # paid answers survive an interruption
    except KeyboardInterrupt:
        log("stopping; answers received so far are kept")
    finally:
        pool.shutdown(wait=True, cancel_futures=True)
        flush()
    log(f"done: {finished} clip(s) compared, {relabelled} label(s) improved")
    return finished


# --------------------------------------------------------------------------
# your own audio: microphone recordings and imported files
#
# These end up in the same dataset as radio clips and go through the same
# models, checks and exports. They are stored under a pretend station per
# speaker, with source=microphone or source=file so they stay easy to filter.
# --------------------------------------------------------------------------
OWN_STATION_ID = "my_voice"
OWN_MAX_CLIP_SEC = 14.0          # short enough to train a voice on
AUDIO_FILE_TYPES = (".wav", ".mp3", ".m4a", ".aac", ".flac", ".ogg", ".opus",
                    ".wma", ".webm", ".mp4", ".mkv", ".mov", ".amr", ".3gp")


READ_ALOUD = "read aloud"                 # "source" of a sentence that was read


def own_station(name: str = "", language: str = "unknown") -> Station:
    name = (name or "").strip() or "My voice"
    sid = OWN_STATION_ID
    if name != "My voice":
        # a name in Chinese or Tamil has no ASCII form, so number it instead
        sid = "voice_" + slugify(name, hashlib.sha1(
            name.encode("utf-8")).hexdigest()[:8])
    language = (language or "unknown").strip().lower()
    return Station(id=sid, name=name, url="", language=language,
                   expected_langs=(LANG_EXPECT.get(language, [language])
                                   if language != "unknown" else []),
                   region="Own recordings", country="Own recordings",
                   category="own voice")


def parse_mic_devices(text: str, platform: str) -> list:
    """[(value for ffmpeg, name to show), ...] from ffmpeg's device listing."""
    devices, in_audio = [], False
    for line in text.splitlines():
        body = re.sub(r"^\[[^\]]*\]\s*", "", line).rstrip()
        if platform.startswith("win"):
            if "DirectShow audio devices" in body:
                in_audio = True
            elif "DirectShow video devices" in body:
                in_audio = False
            match = re.match(r'^\s*"([^"]+)"(?:\s+\(([^)]*)\))?\s*$', body)
            # newer builds tag each line "(audio)", older ones use headings
            if match and ("audio" in match.group(2) if match.group(2)
                          else in_audio):
                devices.append((match.group(1), match.group(1)))
        elif platform == "darwin":
            if "audio devices" in body:
                in_audio = True
            elif "video devices" in body:
                in_audio = False
            match = re.match(r"^\s*\[(\d+)\]\s+(.+)$", body)
            if match and in_audio:
                devices.append((match.group(1), match.group(2).strip()))
        else:
            match = re.match(r"^\s*\*?\s*(\S+)\s+\[(.+?)\]", body)
            # ".monitor" is what the speakers play, not a microphone
            if match and not match.group(1).endswith(".monitor"):
                devices.append((match.group(1), match.group(2)))
    return devices


def list_microphones(ffmpeg: str) -> list:
    """Microphones ffmpeg can open here; the first one is the default."""
    if sys.platform.startswith("win"):
        cmd = ["-list_devices", "true", "-f", "dshow", "-i", "dummy"]
    elif sys.platform == "darwin":
        cmd = ["-f", "avfoundation", "-list_devices", "true", "-i", ""]
    else:
        cmd = ["-sources", "pulse"]
    try:
        done = subprocess.run([ffmpeg, "-hide_banner"] + cmd,
                              capture_output=True, timeout=15, **HIDDEN)
    except (OSError, subprocess.TimeoutExpired) as exc:
        log(f"could not list microphones: {exc}")
        return []
    text = (done.stdout + b"\n" + done.stderr).decode("utf-8", "replace")
    found = parse_mic_devices(text, sys.platform)
    if not sys.platform.startswith("win"):
        found.insert(0, ("default", "System default"))
    return found


def mic_input_args(device: str) -> list:
    """The ffmpeg input that opens one microphone on this system."""
    if sys.platform.startswith("win"):
        return ["-f", "dshow", "-i", f"audio={device}"]
    if sys.platform == "darwin":
        return ["-f", "avfoundation", "-i", f":{device or 'default'}"]
    return ["-f", "pulse", "-i", device or "default"]


class MicRecorder:
    """Record one microphone take into memory until stop() is called."""

    def __init__(self, ffmpeg: str, device: str = ""):
        if not device and sys.platform.startswith("win"):
            found = list_microphones(ffmpeg)
            if not found:
                raise RuntimeError("no microphone found")
            device = found[0][0]
        self.pcm = bytearray()
        self.level = 0.0                      # RMS of the latest 100 ms
        self.proc = subprocess.Popen(
            [ffmpeg, "-nostdin", "-hide_banner", "-loglevel", "error"]
            + mic_input_args(device)
            + ["-vn", "-ac", str(CHANNELS), "-ar", str(SAMPLE_RATE),
               "-f", "s16le", "-"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, **HIDDEN)
        self._err = _drain_stderr(self.proc)
        self._thread = threading.Thread(target=self._read, daemon=True)
        self._thread.start()

    def _read(self) -> None:
        step = BYTES_PER_SEC // 10
        try:
            while True:
                piece = self.proc.stdout.read(step)
                if not piece:
                    return
                self.pcm += piece
                levels = frame_levels(piece)
                self.level = sum(levels) / len(levels) if levels else 0.0
        except (OSError, ValueError):
            pass                              # the pipe closed: we stopped

    @property
    def seconds(self) -> float:
        return len(self.pcm) / BYTES_PER_SEC

    @property
    def running(self) -> bool:
        return self.proc.poll() is None

    @property
    def error(self) -> str:
        return " | ".join(self._err[-2:])

    def stop(self) -> bytes:
        try:
            self.proc.terminate()
        except OSError:
            pass
        self._thread.join(timeout=3)
        _kill(self.proc)
        return bytes(self.pcm)


def decode_audio_file(path: Path, ffmpeg: str) -> bytes:
    """Any audio or video file as 16 kHz mono PCM."""
    done = subprocess.run(
        [ffmpeg, "-nostdin", "-hide_banner", "-loglevel", "error",
         "-i", str(path), "-vn", "-sn", "-dn", "-ac", str(CHANNELS),
         "-ar", str(SAMPLE_RATE), "-f", "s16le", "-"], capture_output=True,
        **HIDDEN)
    if done.returncode != 0 and not done.stdout:
        lines = done.stderr.decode("utf-8", "replace").strip().splitlines()
        raise RuntimeError(lines[-1][:160] if lines else "ffmpeg failed")
    return done.stdout


def split_at_pauses(pcm: bytes, max_sec: float) -> list:
    """Cut long audio into clips no longer than max_sec, between sentences."""
    total = len(pcm) / BYTES_PER_SEC
    if max_sec <= 0 or total <= max_sec:
        return [(0.0, total)]
    levels, spans, start = frame_levels(pcm), [], 0.0
    while total - start > max_sec:
        cut = quietest_point(levels, start + max_sec * 0.5, start + max_sec)
        spans.append((start, cut))
        start = cut
    spans.append((start, total))
    return spans


def add_own_audio(args, pcm: bytes, station: Station, source: str,
                  original: str = "", on_row=None) -> list:
    """Save one take or file as clips, transcribe them, and return the rows.

    Every clip is written as status=pending first, so closing the program or
    losing the connection never loses a recording.
    """
    outdir = Path(args.outdir)
    args._outdir = outdir
    args.resume = False
    args.drop_empty = False
    lock = acquire_dataset_lock(outdir, "adding your own audio")
    try:
        state = RunState(float("inf"), outdir)
        prime_from_manifest(state, args)
        audio_dir = outdir / "audio" / station.id
        audio_dir.mkdir(parents=True, exist_ok=True)
        now = utcnow()
        segments = []
        for start, end in split_at_pauses(pcm, float(args.split_sec)):
            lo = int(start * SAMPLE_RATE) * SAMPLE_WIDTH
            hi = int(end * SAMPLE_RATE) * SAMPLE_WIDTH
            piece = pcm[lo:hi]
            if not piece:
                continue
            seq = state.next_seq(station.id)
            when = now - timedelta(seconds=len(pcm) / BYTES_PER_SEC - start)
            path = audio_dir / (f"{station.id}__"
                                f"{when.strftime('%Y%m%dT%H%M%SZ')}__"
                                f"{seq:05d}.wav")
            write_wav(path, piece)
            seg = Segment(
                station=station, path=path, seq=seq,
                duration=len(piece) / BYTES_PER_SEC,
                started_at=when.isoformat(timespec="seconds").replace(
                    "+00:00", "Z"),
                features={**analyze_pcm(piece), "source": source,
                          "original_file": original})
            state.persist_pending(build_pending_row(seg, args))
            segments.append(seg)
        if not getattr(args, "transcribe", True):
            log(f"saved {len(segments)} clip(s) without transcribing; run "
                f"`retry --retry-pending` when you are ready")
            return []
        worker = Labeller(0, args, state, queue.Queue())
        rows = []
        for seg in segments:
            worker.label_segment(seg)
            row = state.recent_rows[-1]
            rows.append(row)
            if on_row is not None:
                on_row(row)
        return rows
    finally:
        release_dataset_lock(lock)


def take_problem(pcm: bytes) -> str:
    """Why a recorded sentence should be read again, or ''."""
    if len(pcm) < BYTES_PER_SEC * 0.6:
        return "That was too short. Press Record, read the sentence, then stop."
    facts = analyze_pcm(pcm)
    if facts["voiced_ratio"] < 0.05:
        return "Nothing could be heard. Is the right microphone selected?"
    if facts["clipping_ratio"] > 0.01:
        return ("That was too loud and is distorted. Move away from the "
                "microphone a little and read it again.")
    return ""


def trim_silence(pcm: bytes, keep: float = 0.25) -> bytes:
    """Drop the quiet start and end, except for `keep` seconds of each."""
    levels = frame_levels(pcm)
    loud = [n for n, level in enumerate(levels) if level >= SILENCE_RMS]
    if not loud:
        return pcm
    step = len(pcm) / len(levels)
    pad = keep * BYTES_PER_SEC
    first = max(0, int((loud[0] * step - pad) // SAMPLE_WIDTH) * SAMPLE_WIDTH)
    last = int(((loud[-1] + 1) * step + pad) // SAMPLE_WIDTH) * SAMPLE_WIDTH
    return pcm[first:last]


def add_read_sentence(args, pcm: bytes, station: Station, text: str) -> dict:
    """Save a sentence that was read aloud. Its text is known, so no model is
    asked and the clip is approved straight away."""
    outdir = Path(args.outdir)
    args._outdir = outdir
    args.resume = False
    args.drop_empty = False
    lock = acquire_dataset_lock(outdir, "adding a sentence you read")
    try:
        state = RunState(float("inf"), outdir)
        prime_from_manifest(state, args)
        folder = outdir / "audio" / station.id
        folder.mkdir(parents=True, exist_ok=True)
        pcm = trim_silence(pcm)
        seq, now = state.next_seq(station.id), utcnow()
        path = folder / (f"{station.id}__{now.strftime('%Y%m%dT%H%M%SZ')}__"
                         f"{seq:05d}.wav")
        write_wav(path, pcm)
        code = norm_lang(station.language) if station.language != "unknown" else ""
        row = build_row(
            Segment(station=station, path=path, seq=seq,
                    duration=len(pcm) / BYTES_PER_SEC,
                    started_at=now.isoformat(timespec="seconds").replace(
                        "+00:00", "Z"),
                    features={**analyze_pcm(pcm), "source": READ_ALOUD}),
            {"text": text, "lang": code, "backend": READ_ALOUD,
             "model": "none", "word_timing_status": "not_requested"},
            "", args, 0.0)
        row.update(reviewed=True, note="", transcript_issue="")
        older = {r["id"]: {"keep": False, "note": "replaced by a newer take"}
                 for r in dedupe_rows(read_manifest(outdir / "metadata.jsonl"))
                 if r.get("source") == READ_ALOUD and r.get("keep")
                 and r.get("station_id") == station.id
                 and r.get("text") == text}
        state.persist_pending(row)
        if older:
            update_manifest_rows(outdir, older)
        return row
    finally:
        release_dataset_lock(lock)


def read_sentence_file(path: Path) -> list:
    """One sentence per line; long lines and repeats are left out."""
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-16" if raw[:2] in (
            b"\xff\xfe", b"\xfe\xff") else "gb18030", "latin-1"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    lines = (re.sub(r"\s+", " ", line).strip() for line in text.splitlines())
    return list(dict.fromkeys(line for line in lines if 1 < len(line) <= 300))


def cmd_record(args) -> int:
    """Record the microphone and add the take to the dataset."""
    if args.list_devices:
        found = list_microphones(args.ffmpeg)
        for value, name in found:
            print(f"  {value}" + (f"   ({name})" if name != value else ""))
        if not found:
            log("no microphone found")
        return 0 if found else 1
    station = own_station(args.name, args.language)
    try:
        mic = MicRecorder(args.ffmpeg, args.device)
    except (OSError, RuntimeError) as exc:
        log(f"cannot record: {exc}")
        return 2
    limit = args.seconds or float("inf")
    if args.seconds:
        log(f"recording {args.seconds:g}s from the microphone - speak now")
    else:
        log("recording from the microphone - press Enter to finish")
        done = threading.Event()

        def wait_for_enter():
            try:
                sys.stdin.readline()
            except (OSError, ValueError):
                return
            done.set()

        threading.Thread(target=wait_for_enter, daemon=True).start()
    try:
        while mic.running and mic.seconds < limit:
            if not args.seconds and done.is_set():
                break
            time.sleep(0.1)
    except KeyboardInterrupt:
        pass
    pcm = mic.stop()
    if args.seconds:
        pcm = pcm[:int(args.seconds * SAMPLE_RATE) * SAMPLE_WIDTH]
    if not pcm:
        log(f"nothing was recorded: {mic.error or 'the microphone gave no audio'}")
        return 2
    log(f"recorded {len(pcm) / BYTES_PER_SEC:.1f}s as '{station.name}'")
    return _finish_own_audio(args, [(pcm, "microphone", "")], station)


def cmd_import(args) -> int:
    """Add audio or video files you already have to the dataset."""
    files = []
    for name in args.files:
        path = Path(name)
        if path.is_dir():
            files.extend(sorted(p for p in path.rglob("*")
                                if p.suffix.lower() in AUDIO_FILE_TYPES))
        elif path.is_file():
            files.append(path)
        else:
            log(f"skipping {path}: not found")
    if not files:
        log("no audio files to import")
        return 1

    def takes():
        for path in files:
            try:
                pcm = decode_audio_file(path, args.ffmpeg)
            except (OSError, RuntimeError) as exc:
                log(f"skipping {path.name}: {exc}")
                continue
            if not pcm:
                log(f"skipping {path.name}: no audio in this file")
                continue
            log(f"importing {path.name} ({len(pcm) / BYTES_PER_SEC:.1f}s)")
            yield pcm, "file", path.name

    return _finish_own_audio(args, takes(),
                             own_station(args.name, args.language))


def _finish_own_audio(args, takes, station: Station) -> int:
    rows, count = [], 0
    try:
        for pcm, source, original in takes:
            count += 1
            rows += add_own_audio(args, pcm, station, source, original)
    except RuntimeError as exc:
        log(f"cannot add audio: {exc}")
        return 2
    if not count:
        return 1
    for row in rows:
        print(f"\n[{row['id']}] {row.get('text') or '(' + (row.get('note') or row.get('error') or 'no speech') + ')'}")
    write_exports(Path(args.outdir), load_station_contexts(args.config) or None)
    return 0


# --------------------------------------------------------------------------
# training: the dataset as a folder that can train an STT or TTS model
# --------------------------------------------------------------------------
TRAIN_KINDS = {"stt": "speech-to-text", "tts": "text-to-speech"}
STT_CLIP_SEC = 28.0                 # Whisper hears 30 seconds at a time
TTS_CLIP_SEC = 14.0                 # voice models learn from single sentences
MIN_TRAIN_CLIP_SEC = 1.0
MY_MODEL_PORT = 8009
VOICE_NOTICE = ("A text-to-speech model copies the voice it learns from. Only "
                "continue if this is your own voice, or the speaker agreed to "
                "have a synthetic version of it made.")


def training_files() -> Path:
    """The scripts that are copied into every training folder."""
    return resource_path("training")


def is_own_voice(row: dict) -> bool:
    return row.get("source") in ("microphone", "file", READ_ALOUD)


def word_positions(text: str, words: list):
    """Where each timed word starts in the transcript, or None if they differ."""
    low, at, found = text.casefold(), 0, []
    if len(low) != len(text):
        return None
    for word in words:
        spot = low.find(word["word"].strip().casefold(), at)
        if spot < 0:
            return None
        found.append(spot)
        at = spot + len(word["word"].strip())
    return found


def training_pieces(text: str, seconds: float, words: list,
                    max_sec: float) -> list:
    """[(start, end, text), ...] no longer than max_sec, cut between words.

    An empty list means the clip is too long and has no word timings, so
    nobody knows which words belong to which half.
    """
    if seconds <= max_sec:
        return [(0.0, seconds, text)]
    if not words:
        return []
    spots = word_positions(text, words)
    pieces, first = [], 0
    while first < len(words):
        begin = max(words[first - 1]["end"] if first else 0.0,
                    words[first]["start"] - 0.2)
        last = first
        while (last + 1 < len(words)
               and words[last + 1]["end"] + 0.2 - begin <= max_sec):
            last += 1
        if last + 1 < len(words):
            # stop at the longest pause in the second half, a full stop first
            def pause(i):
                gap = words[i + 1]["start"] - words[i]["end"]
                return gap + (0.5 if words[i]["word"][-1:] in _SENTENCE_END
                              else 0.0)
            late = [i for i in range(first, last + 1)
                    if words[i]["end"] - begin >= max_sec * 0.5]
            last = max(late or [last], key=pause)
        end = min(words[last + 1]["start"] if last + 1 < len(words)
                  else seconds, words[last]["end"] + 0.3)
        if spots:
            stop = spots[last + 1] if last + 1 < len(words) else len(text)
            said = text[0 if first == 0 else spots[first]:stop].strip()
        else:
            said = ""
            for word in words[first:last + 1]:
                said = join_text(said, word["word"])
        if end - begin <= max_sec + 0.5:       # one absurdly long "word"
            pieces.append((begin, end, said))
        first = last + 1
    return pieces


def why_not_trainable(row: dict, kind: str, checked_only: bool) -> str:
    """The reason a dataset row cannot teach a model, or ''."""
    if row.get("status") != "ok" or not str(row.get("text") or "").strip():
        return "no transcript"
    if not row.get("keep") or not row.get("audio_path"):
        return "excluded by you"
    if kind == "tts" and not is_own_voice(row):
        return "radio, not your own recording"
    if needs_check(row):
        return "needs checking first"
    if checked_only and not row.get("reviewed"):
        return "not checked by a person"
    return ""


def training_language(row: dict, fallback: str = "") -> str:
    """Short language code. What the speaker was known to speak comes first."""
    for value in (row.get("station_language"), row.get("asr_lang"), fallback):
        code = norm_lang(value or "")
        if code and code not in ("unknown", "und", "auto"):
            return code
    return ""


def plan_training(rows: list, outdir: Path, kind: str, checked_only=False,
                  languages=(), voice: str = "", fallback_language: str = ""):
    """(pieces, skipped): what goes into the training folder, and what not.

    pieces hold dicts with row, start, end, text, language; skipped counts
    clips per reason.
    """
    limit = TTS_CLIP_SEC if kind == "tts" else STT_CLIP_SEC
    wanted = {norm_lang(x) for x in languages if x}
    pieces, skipped, seen = [], {}, set()

    def skip(reason):
        skipped[reason] = skipped.get(reason, 0) + 1

    for row in rows:
        reason = why_not_trainable(row, kind, checked_only)
        language = training_language(row, fallback_language)
        if not reason and not language:
            reason = "language unknown (set it with --language)"
        if not reason and wanted and language not in wanted:
            reason = "another language"
        if not reason and voice and row.get("station_id") != voice:
            reason = "another voice"
        if not reason and not (outdir / row["audio_path"]).is_file():
            reason = "audio file missing"
        if reason:
            skip(reason)
            continue
        words = []
        if row.get("words_json") and not row.get("edited"):
            try:
                words = normalize_word_timings(json.loads(
                    (outdir / row["words_json"]).read_text(encoding="utf-8")))
            except (OSError, ValueError):
                pass
        cuts = training_pieces(str(row["text"]).strip(),
                               float(row.get("duration_sec") or 0), words,
                               limit)
        if not cuts:
            skip(f"longer than {limit:.0f}s without word timings")
        for start, end, text in cuts:
            key = normalise_for_compare(text)
            if not key or end - start < MIN_TRAIN_CLIP_SEC:
                skip("shorter than a second")
            elif len(key) > 20 and key in seen:       # adverts and jingles
                skip("repeats another clip")
            else:
                seen.add(key)
                pieces.append({"row": row, "start": start, "end": end,
                               "text": " ".join(text.split()),
                               "language": language})
    return pieces, skipped


def split_for_training(pieces: list) -> dict:
    """About 80% train, 10% validation, 10% test, the same way every time.

    Pieces of one recording stay together, so the test is made of recordings
    the model really never heard. With few recordings that is impossible and
    single pieces are divided instead.
    """
    def order(value):
        return hashlib.sha1(str(value).encode("utf-8")).hexdigest()

    recordings = {p["row"]["id"] for p in pieces}
    whole = len(recordings) >= 10

    def group(piece):
        return (piece["row"]["id"] if whole
                else f"{piece['row']['id']}@{piece['start']:.2f}")

    names = sorted({group(p) for p in pieces}, key=order)
    few = max(1, round(len(names) * 0.1)) if len(names) >= 3 else 0
    part = {name: ("test" if i < few else "validation" if i < 2 * few
                   else "train") for i, name in enumerate(names)}
    out = {"train": [], "validation": [], "test": []}
    for piece in pieces:
        out[part[group(piece)]].append(piece)
    return out


def even_loudness(pcm: bytes) -> bytes:
    """Trim the silence around a sentence and bring it to a common volume."""
    levels = frame_levels(pcm)
    span = speech_span(voiced_flags(levels))
    if span:
        lo = int(max(0.0, span[0] - 0.25) * SAMPLE_RATE) * SAMPLE_WIDTH
        hi = int((span[1] + 0.25) * SAMPLE_RATE) * SAMPLE_WIDTH
        pcm = pcm[lo:hi]
    samples = array.array("h")
    samples.frombytes(pcm)
    if sys.byteorder != "little":
        samples.byteswap()
    peak = max((abs(s) for s in samples), default=0)
    loud = (sum(s * s for s in samples) / max(1, len(samples))) ** 0.5
    if not peak or not loud:
        return pcm
    gain = min(3277 / loud, 31000 / peak)              # -20 dBFS, no clipping
    samples = array.array("h", (int(s * gain) for s in samples))
    if sys.byteorder != "little":
        samples.byteswap()
    return samples.tobytes()


def azure_text(text: str, language: str) -> str:
    """Azure wants plain ASCII for English and no tabs or line breaks."""
    text = " ".join(text.split())
    if language != "en":
        return text
    for old, new in (("\u2018", "'"), ("\u2019", "'"), ("\u201c", '"'),
                     ("\u201d", '"'), ("\u2013", "-"), ("\u2014", "--"),
                     ("\u2026", "...")):
        text = text.replace(old, new)
    return (unicodedata.normalize("NFKD", text).encode("ascii", "ignore")
            .decode("ascii"))


def write_azure_zips(folder: Path, kind: str, clips: list) -> list:
    """Upload-ready files for Azure Custom Speech, or custom voice for TTS.

    Limits from the Azure documentation: 2 GB and 10,000 files per zip, WAV
    16 kHz mono, "name<TAB>text" lines, and a byte order mark except for
    English.
    """
    made, groups = [], {}
    for clip in clips:
        use = "test" if clip["split"] == "test" and kind == "stt" else "train"
        groups.setdefault((clip["language"], use), []).append(clip)
    for (language, use), items in sorted(groups.items()):
        batches, size = [[]], 0
        for clip in items:
            weight = (folder / clip["file"]).stat().st_size
            if batches[-1] and (len(batches[-1]) >= 9000
                                or size + weight > 1.9e9):
                batches.append([])
                size = 0
            batches[-1].append(clip)
            size += weight
        encoding = "ascii" if language == "en" else "utf-8-sig"
        for n, batch in enumerate(batches, 1):
            more = f"-{n}" if len(batches) > 1 else ""
            name = (f"azure-custom-{'speech' if kind == 'stt' else 'voice'}"
                    f"-{language}-{use}{more}")
            lines = "".join(
                f"{Path(c['file']).name if kind == 'stt' else Path(c['file']).stem}"
                f"\t{azure_text(c['text'], language)}\n" for c in batch)
            with zipfile.ZipFile(folder / f"{name}.zip", "w",
                                 zipfile.ZIP_DEFLATED) as archive:
                for clip in batch:
                    archive.write(folder / clip["file"],
                                  Path(clip["file"]).name)
                if kind == "stt":
                    archive.writestr("trans.txt", lines.encode(encoding))
            made.append(f"{name}.zip")
            if kind == "tts":             # custom voice takes the text apart
                (folder / f"{name}.txt").write_bytes(lines.encode(encoding))
                made.append(f"{name}.txt")
    return made


LAUNCH_BAT = """@echo off\r
cd /d "%~dp0"\r
where py >nul 2>nul && (set "PY=py -3") || (set "PY=python")\r
%PY% run.py {script} %*\r
if errorlevel 1 echo If Python is missing, install it from https://www.python.org\r
pause\r
"""
LAUNCH_SH = """#!/bin/sh
cd "$(dirname "$0")" && exec python3 run.py {script} "$@"
"""

TRAINING_README = """{title}
Made by RaDUO on {date} from {clips} clips, {length} of audio ({languages}).

START
  Windows        double-click start_training.bat
  macOS, Linux   sh start_training.sh
  Python 3.10 or newer is needed. Everything else is installed on the first
  run (2 to 6 GB) into the .venv folder next to this one. An NVIDIA graphics
  card is strongly recommended. Without one, train for free on Google Colab:
  in RaDUO choose Train a model, More ways to train. This folder also holds
  everything that is needed on any other computer.

{how}
WHEN IT IS DONE
{use}
USE THE SAME CLIPS SOMEWHERE ELSE
{formats}
BEFORE YOU SHARE A MODEL
  A model can repeat what it was trained on. Recordings, transcripts and voices
  belong to other people: check that you may use and publish them. See RaDUO's
  Terms of Use.
"""
STT_HOW = """CHOICES
  start_training --base openai/whisper-large-v3-turbo   better, needs more memory
  start_training --base openai/whisper-tiny             quick try-out
  start_training --from-scratch                         your own model from zero;
                                                        needs hundreds of hours
  start_training --batch 4                              if memory runs out
  The error rate is measured before and after on clips the model never saw.
"""
STT_USE = """  Press "Use my model" on RaDUO's Train page (or run: radio_dataset.py use-model
  stt). RaDUO then offers "My trained model" next to the others. Without RaDUO:
  use_model serves it at http://127.0.0.1:8009/v1 like OpenAI's API, and
  use_model recording.wav prints one transcript.
"""
STT_FORMATS = """  data/                 Hugging Face: load_dataset("audiofolder", data_dir="data")
  train.jsonl etc.      NVIDIA NeMo style manifest, with validation and test
  azure-custom-*.zip    Azure Custom Speech, if you asked for it. Azure wants
                        numbers written as words: {digits} line(s) here contain
                        digits.
"""
TTS_HOW = """ONLY WITH PERMISSION
  {notice}

CHOICES
  start_training --steps 1000      a quick first impression
  start_training --from-scratch    your own voice model from zero; many hours
  start_training --batch 4         if memory runs out
  30 minutes of clean speech is a sensible minimum. SpeechT5, the model used
  here, learned English; other languages are experimental with it. Piper (see
  below) is the better choice for them.
"""
TTS_USE = """  Listen to my-model/sample1-before.wav and sample1-after.wav. Then double-click
  use_model and type a sentence, or run: use_model "Good morning"
"""
TTS_FORMATS = """  wavs/ + metadata.csv  the LJSpeech layout (name|text|text) that most voice
                        trainers read, for example Piper and Coqui TTS:
                        https://github.com/OHF-Voice/piper1-gpl
                        https://github.com/idiap/coqui-ai-TTS
                        The clips are 16 kHz mono.
  azure-custom-*        Azure custom voice, if you asked for it
"""


def copy_training_scripts(folder: Path, kind: str) -> None:
    here = training_files()
    for source, target in (("run.py", "run.py"),
                           (f"train_{kind}.py", "train.py"),
                           (f"use_{kind}.py", "use.py"),
                           (f"requirements-{kind}.txt", "requirements.txt")):
        shutil.copyfile(here / source, folder / target)
    for name, script in (("start_training", "train.py"),
                         ("use_model", "use.py")):
        (folder / f"{name}.bat").write_bytes(
            LAUNCH_BAT.format(script=script).encode("ascii"))
        (folder / f"{name}.sh").write_bytes(
            LAUNCH_SH.format(script=script).encode("ascii"))


def write_training_folder(outdir: Path, folder: Path, kind: str, pieces: list,
                          azure: bool = False, on_step=None) -> dict:
    """Write clips, transcripts and scripts. Returns a summary."""
    marker = folder / "pack.json"
    if folder.exists() and any(folder.iterdir()):
        if not marker.exists():
            raise RuntimeError(f"{folder} already holds other files; choose an "
                               f"empty folder")
        # a finished model belongs to the clips it learned from: keep it aside
        if (folder / "my-model").exists():
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            (folder / "my-model").rename(folder / f"my-model-{stamp}")
        # everything below was written by an earlier run of this function
        for old in ("data", "wavs"):
            shutil.rmtree(folder / old, ignore_errors=True)
        for old in folder.glob("azure-custom-*"):
            old.unlink()
    folder.mkdir(parents=True, exist_ok=True)
    marker.write_text("{}", encoding="utf-8")

    clips, used = [], {}
    parts = split_for_training(pieces)
    if kind == "tts":            # a voice is judged by ear, not by a test score
        parts["train"] += parts.pop("test")
    loaded = (None, b"")
    for split, members in parts.items():
        for piece in members:
            row = piece["row"]
            if loaded[0] != row["id"]:
                loaded = (row["id"], read_clip(outdir / row["audio_path"])[1])
            pcm = loaded[1]
            if not pcm:
                continue
            lo, hi = (int(t * SAMPLE_RATE) * SAMPLE_WIDTH
                      for t in (piece["start"], piece["end"]))
            pcm = pcm[lo:hi]
            if kind == "tts":
                pcm = even_loudness(pcm)
            number = used[row["id"]] = used.get(row["id"], 0) + 1
            name = f"{slugify(row['id'])}_{number:02d}.wav"
            rel = f"wavs/{name}" if kind == "tts" else f"data/{split}/{name}"
            (folder / rel).parent.mkdir(parents=True, exist_ok=True)
            write_wav(folder / rel, pcm)
            clips.append({"file": rel, "split": split, "text": piece["text"],
                          "language": piece["language"],
                          "duration": round(len(pcm) / BYTES_PER_SEC, 3),
                          "clip": row["id"], "speaker": row.get("station_id")})
            if on_step:
                on_step(len(clips), len(pieces))

    for split in parts:
        mine = [c for c in clips if c["split"] == split]
        with (folder / f"{split}.jsonl").open("w", encoding="utf-8") as fh:
            for c in mine:
                fh.write(json.dumps(
                    {"audio_filepath": c["file"], "duration": c["duration"],
                     "text": c["text"], "language": c["language"],
                     "speaker": c["speaker"], "source_clip": c["clip"]},
                    ensure_ascii=False) + "\n")
        if kind == "stt" and mine:
            with (folder / "data" / split / "metadata.csv").open(
                    "w", encoding="utf-8", newline="") as fh:
                w = csv.writer(fh)
                w.writerow(["file_name", "transcription", "language",
                            "duration"])
                for c in mine:
                    w.writerow([Path(c["file"]).name, c["text"], c["language"],
                                c["duration"]])
    if kind == "tts":
        with (folder / "metadata.csv").open("w", encoding="utf-8",
                                            newline="\n") as fh:
            for c in clips:
                text = c["text"].replace("|", " ")
                fh.write(f"{Path(c['file']).stem}|{text}|{text}\n")

    copy_training_scripts(folder, kind)
    zips = write_azure_zips(folder, kind, clips) if azure else []
    seconds = sum(c["duration"] for c in clips)
    summary = {"kind": kind, "made_at": utcnow().isoformat(),
               "clips": len(clips), "seconds": round(seconds, 1),
               "languages": sorted({c["language"] for c in clips}),
               "splits": {k: sum(c["split"] == k for c in clips)
                          for k in parts}, "azure": zips}
    digits = sum(any(ch.isdigit() for ch in c["text"]) for c in clips)
    how, use, formats = ((STT_HOW, STT_USE, STT_FORMATS) if kind == "stt"
                         else (TTS_HOW, TTS_USE, TTS_FORMATS))
    (folder / "README.txt").write_text(TRAINING_README.format(
        title=("TRAIN YOUR SPEECH-TO-TEXT MODEL" if kind == "stt"
               else "TRAIN YOUR TEXT-TO-SPEECH VOICE"),
        date=datetime.now().strftime("%Y-%m-%d"), clips=len(clips),
        length=fmt_hms(seconds), languages=", ".join(summary["languages"]),
        how=how.format(notice=textwrap.fill(
            VOICE_NOTICE, 74, subsequent_indent="  ")), use=use,
        formats=formats.format(digits=digits)), encoding="utf-8")
    marker.write_text(json.dumps(summary, indent=1), encoding="utf-8")
    return summary


def training_folder(args) -> Path:
    return Path(getattr(args, "folder", "") or
                Path(args.outdir) / "training" / args.kind)


COLAB_URL = ("https://colab.research.google.com/github/osscv/RaDUO/blob/main/"
             "training/RaDUO_training.ipynb")


def pack_training_folder(folder: Path) -> Path:
    """One .zip with everything the cloud notebook needs."""
    target = folder.parent / f"raduo-{folder.name}-training.zip"
    part = target.with_name(target.name + ".part")
    with zipfile.ZipFile(part, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
        for path in sorted(folder.rglob("*")):
            inside = path.relative_to(folder)
            if path.is_file() and not inside.parts[0].startswith(
                    ("my-model", "azure-custom-", "__pycache__")):
                z.write(path, inside)
    os.replace(part, target)
    return target


# what a finished model consists of; programs and pickles are not among them
MODEL_FILE_TYPES = {".json", ".safetensors", ".txt", ".model", ".wav", ".npy",
                    ".jinja"}


def unpack_model(pack: Path, folder: Path) -> Path:
    """Put a model that was trained elsewhere into a training folder."""
    fresh, target = folder / "my-model-new", folder / "my-model"
    with zipfile.ZipFile(pack) as z:
        names = [n for n in z.namelist() if not n.endswith("/")]
        root = min((n[:-len("config.json")] for n in names
                    if n == "config.json" or n.endswith("/config.json")),
                   key=len, default=None)
        if root is None or f"{root}model.safetensors" not in names:
            raise RuntimeError(f"{pack.name} does not contain a trained model")
        shutil.rmtree(fresh, ignore_errors=True)
        fresh.mkdir(parents=True)
        for name in names:
            inside = name[len(root):]
            # only plain files of the model itself, so no path can lead outside
            if (name.startswith(root) and inside == Path(inside).name
                    and "\\" not in inside and ":" not in inside
                    and Path(inside).suffix.lower() in MODEL_FILE_TYPES):
                with z.open(name) as src, (fresh / inside).open("wb") as out:
                    shutil.copyfileobj(src, out)
    if target.exists():
        target.rename(folder / f"my-model-{datetime.now():%Y%m%d-%H%M%S}")
    fresh.rename(target)
    return target


def cmd_prepare(args) -> int:
    """Turn the dataset into a folder that can train a model."""
    outdir = Path(args.outdir)
    rows = dedupe_rows(read_manifest(outdir / "metadata.jsonl"))
    voice = ""
    if args.kind == "tts":
        voices = {r["station_id"]: r.get("station_name") for r in rows
                  if is_own_voice(r) and r.get("station_id")}
        if not voices:
            log("no recordings of your own yet. Add some with `record` or "
                "`import`; radio clips are never used to build a voice, "
                "because the people in them did not agree to it")
            return 1
        voice = (own_station(args.voice).id if args.voice
                 else next(iter(voices)) if len(voices) == 1 else "")
        if voice not in voices:
            log("choose one voice with --voice: "
                + ", ".join(str(v) for v in voices.values()))
            return 2
        if not args.i_have_permission:
            log(VOICE_NOTICE)
            log("to confirm this, add --i-have-permission")
            return 2
    pieces, skipped = plan_training(rows, outdir, args.kind, args.checked_only,
                                    args.only_language, voice, args.language)
    for reason, count in sorted(skipped.items(), key=lambda x: -x[1]):
        log(f"  left out {count:>5}  {reason}")
    if len(pieces) < 3:
        log(f"only {len(pieces)} usable clip(s): nothing to train on yet")
        return 1
    folder = training_folder(args)
    try:
        summary = write_training_folder(outdir, folder, args.kind, pieces,
                                        args.azure)
    except (OSError, RuntimeError) as exc:
        log(f"cannot write the training folder: {exc}")
        return 2
    log(f"{summary['clips']} clips / {fmt_hms(summary['seconds'])} ready in "
        f"{folder}  " + " ".join(f"{k}={v}" for k, v in
                                 summary["splits"].items()))
    advice = training_advice(args.kind, summary["seconds"])
    if advice:
        log(advice)
    if args.zip:
        log(f"packed as {pack_training_folder(folder)}")
        log(f"next: open {COLAB_URL}")
    else:
        log(f"next: train {args.kind}")
    return 0


def training_advice(kind: str, seconds: float) -> str:
    hours = seconds / 3600
    if kind == "tts" and hours < 0.5:
        return ("under 30 minutes of speech: fine for a try-out, but record "
                "more for a voice that sounds good")
    if kind == "stt" and hours < 1:
        return ("under an hour of speech: fine for a try-out, but expect "
                "little improvement until there is more")
    return ""


def find_python() -> list:
    """A Python that can create the training environment."""
    if not getattr(sys, "frozen", False):
        return [sys.executable]
    for command in (["py", "-3"], ["python3"], ["python"]):
        try:
            done = subprocess.run(
                command + ["-c", "import sys; print(sys.version_info >= (3, 10))"],
                capture_output=True, text=True, timeout=20, **HIDDEN)
        except (OSError, subprocess.SubprocessError):
            continue
        if done.stdout.strip() == "True":
            return command
    return []


def training_command(folder: Path, script: str, options: list) -> list:
    """The command that runs a script of a training folder."""
    python = find_python()
    if not python:
        raise RuntimeError("training needs Python 3.10 or newer, which was not "
                           "found. Install it from https://www.python.org and "
                           "try again")
    if not (folder / "run.py").exists():
        raise RuntimeError(f"{folder} is not a training folder yet; prepare it "
                           f"first")
    return python + ["-u", str(folder / "run.py"), script] + options


def cmd_train(args) -> int:
    """Fine-tune a model, or build one from scratch, on a prepared folder."""
    folder = training_folder(args)
    if not (folder / "pack.json").exists():
        code = cmd_prepare(args)
        if code:
            return code
    options = []
    if args.base:
        options += ["--base", args.base]
    if args.from_scratch:
        options.append("--from-scratch")
    if args.batch:
        options += ["--batch", str(args.batch)]
    if args.epochs and args.kind == "stt":
        options += ["--epochs", f"{args.epochs:g}"]
    if args.steps and args.kind == "tts":
        options += ["--steps", str(args.steps)]
    try:
        return subprocess.call(training_command(folder, "train.py", options),
                               env=outside_env())
    except RuntimeError as exc:
        log(str(exc))
        return 2
    except KeyboardInterrupt:
        log("stopped. Run the same command to continue where it left off")
        return 130


def add_my_model(models_file) -> None:
    """List the trained model with the others, so any page can choose it."""
    profiles = load_profiles(models_file)
    endpoint = f"http://127.0.0.1:{MY_MODEL_PORT}/v1/audio/transcriptions"
    if any(p.get("endpoint") == endpoint for p in profiles):
        return
    routes = load_routes(models_file, profiles)
    profiles.append({
        "id": "my-trained-model", "label": "My trained model",
        "kind": "openai", "endpoint": endpoint, "model": "my-model",
        "notes": "Trained with RaDUO. Start it on the Train page, or with "
                 "`use-model stt`, before you select it."})
    save_profiles(models_file, profiles, include_tokens=True, routes=routes)
    log(f"added 'My trained model' to {models_file}")


def cmd_use_model(args) -> int:
    """Serve the trained STT model to RaDUO, or speak with the trained voice."""
    folder = training_folder(args)
    if args.kind == "stt" and not args.words:
        add_my_model(args.models_file)
    options = list(args.words)
    if args.kind == "tts" and args.out:
        options += ["--out", str(Path(args.out).resolve())]
    try:
        return subprocess.call(training_command(folder, "use.py", options),
                               env=outside_env())
    except RuntimeError as exc:
        log(str(exc))
        return 2
    except KeyboardInterrupt:
        return 0


# --------------------------------------------------------------------------
# station discovery via the public radio-browser.info directory
# --------------------------------------------------------------------------
RB_MIRRORS = [
    "https://de1.api.radio-browser.info",
    "https://fi1.api.radio-browser.info",
    "https://all.api.radio-browser.info",
]

# radio-browser language name -> (our label, ASR codes we accept)
LANG_PROFILES = {
    "english": ("english", ["en"]),
    "cantonese": ("cantonese", ["yue", "zh"]),
    "chinese": ("mandarin", ["zh", "cmn"]),
    "mandarin": ("mandarin", ["zh", "cmn"]),
    "indonesian": ("indonesian", ["id", "ms"]),
    "malay": ("malay", ["ms", "id"]),
    "tamil": ("tamil", ["ta"]),
    "japanese": ("japanese", ["ja"]),
    "korean": ("korean", ["ko"]),
    "thai": ("thai", ["th"]),
    "vietnamese": ("vietnamese", ["vi"]),
    "hindi": ("hindi", ["hi"]),
    "arabic": ("arabic", ["ar"]),
    "spanish": ("spanish", ["es"]),
}

REGION_BY_CC = {
    "SG": "Southeast Asia", "MY": "Southeast Asia", "ID": "Southeast Asia",
    "TH": "Southeast Asia", "VN": "Southeast Asia", "PH": "Southeast Asia",
    "BN": "Southeast Asia", "KH": "Southeast Asia", "MM": "Southeast Asia",
    "LA": "Southeast Asia",
    "CN": "Greater China", "HK": "Greater China", "TW": "Greater China",
    "MO": "Greater China",
    "JP": "East Asia", "KR": "East Asia", "MN": "East Asia",
    "IN": "South Asia", "PK": "South Asia", "BD": "South Asia",
    "LK": "South Asia", "NP": "South Asia",
    "GB": "Europe", "IE": "Europe", "FR": "Europe", "DE": "Europe",
    "NL": "Europe", "ES": "Europe", "IT": "Europe", "PT": "Europe",
    "SE": "Europe", "NO": "Europe", "DK": "Europe", "FI": "Europe",
    "PL": "Europe", "CH": "Europe", "AT": "Europe", "BE": "Europe",
    "US": "North America", "CA": "North America", "MX": "North America",
    "AU": "Oceania", "NZ": "Oceania",
    "AE": "Middle East", "SA": "Middle East", "QA": "Middle East",
    "IL": "Middle East", "TR": "Middle East",
    "ZA": "Africa", "NG": "Africa", "KE": "Africa", "EG": "Africa",
    "BR": "South America", "AR": "South America", "CL": "South America",
}

# country code -> display name, for the pickers. Searching by code is more
# reliable than by name (radio-browser spells the UK out in full, for example).
CC_NAMES = {
    "SG": "Singapore", "MY": "Malaysia", "ID": "Indonesia", "TH": "Thailand",
    "VN": "Vietnam", "PH": "Philippines", "BN": "Brunei", "KH": "Cambodia",
    "MM": "Myanmar", "LA": "Laos",
    "CN": "China", "HK": "Hong Kong", "TW": "Taiwan", "MO": "Macau",
    "JP": "Japan", "KR": "South Korea", "MN": "Mongolia",
    "IN": "India", "PK": "Pakistan", "BD": "Bangladesh", "LK": "Sri Lanka",
    "NP": "Nepal",
    "GB": "United Kingdom", "IE": "Ireland", "FR": "France", "DE": "Germany",
    "NL": "Netherlands", "ES": "Spain", "IT": "Italy", "PT": "Portugal",
    "SE": "Sweden", "NO": "Norway", "DK": "Denmark", "FI": "Finland",
    "PL": "Poland", "CH": "Switzerland", "AT": "Austria", "BE": "Belgium",
    "US": "United States", "CA": "Canada", "MX": "Mexico",
    "AU": "Australia", "NZ": "New Zealand",
    "AE": "United Arab Emirates", "SA": "Saudi Arabia", "QA": "Qatar",
    "IL": "Israel", "TR": "Turkey",
    "ZA": "South Africa", "NG": "Nigeria", "KE": "Kenya", "EG": "Egypt",
    "BR": "Brazil", "AR": "Argentina", "CL": "Chile",
}


def countries_by_region() -> dict:
    """{region: [(display name, country code), ...]} for the pickers."""
    out: dict = {}
    for cc, region in REGION_BY_CC.items():
        out.setdefault(region, []).append((CC_NAMES.get(cc, cc), cc))
    for region in out:
        out[region].sort()
    return dict(sorted(out.items()))


SPEECH_TAGS = ["news", "talk", "information", "public radio", "current affairs"]

CATEGORY_RULES = [
    ("news", ("news", "berita", "\u65b0\u805e", "\u65b0\u95fb", "\u8d44\u8baf",
              "info")),
    ("talk", ("talk", "phone-in", "discussion", "current affairs",
              "public radio", "bicara", "\u8a71")),
    ("sport", ("sport", "football", "soccer")),
    ("religious", ("religio", "islam", "quran", "christian", "gospel",
                   "buddh", "dakwah")),
    ("business", ("business", "finance", "economy", "\u7ecf\u6d4e", "money")),
    ("traffic", ("traffic", "weather")),
    ("classical", ("classical", "\u53e4\u5178")),
    ("music", ("music", "hits", "pop", "rock", "dance", "jazz", "oldies",
               "top 40", "hip hop", "r&b", "chill", "lounge", "country",
               "\u97f3\u4e50", "\u6b4c", "\u91d1\u66f2")),
]

MUSIC_HINTS = (
    "dance", "trance", "techno", "house", "edm", "hits", "top 40", "hip hop",
    "rnb", "r&b", "metal", "kpop", "k-pop", "oldies", "lounge", "chill",
    "smooth jazz", "radio paradise", "mangoradio", "\u97f3\u4e50", "\u91d1\u66f2",
)


def rb_categorise(row: dict) -> str:
    blob = f"{row.get('tags', '')} {row.get('name', '')}".lower()
    for label, needles in CATEGORY_RULES:
        if any(n in blob for n in needles):
            return label
    return "mixed"


def rb_looks_musical(row: dict) -> bool:
    blob = f"{row.get('name', '')} {row.get('tags', '')}".lower()
    if any(n in blob for n in ("news", "talk", "berita", "information")):
        return False
    return any(h in blob for h in MUSIC_HINTS)


def rb_get(path: str, params: dict) -> list:
    query = urllib.parse.urlencode(params)
    last = None
    for base in RB_MIRRORS:
        req = urllib.request.Request(
            f"{base}{path}?{query}",
            headers={"User-Agent": "radio-dataset/1.0",
                     "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=25) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as exc:
            last = exc
    log(f"radio-browser unreachable: {last!r}")
    return []


def rb_search(limit: int, min_bitrate: int, language=None, country=None,
              tag=None, countrycode=None) -> list:
    params = {"hidebroken": "true", "order": "votes", "reverse": "true",
              "limit": str(limit)}
    if language:
        params["language"] = language
    if country:
        params["country"] = country
    if countrycode:
        params["countrycode"] = countrycode
    if tag:
        params["tagList"] = tag
        params["tagExact"] = "false"
    out, seen = [], set()
    for r in rb_get("/json/stations/search", params):
        url = r.get("url_resolved") or r.get("url") or ""
        if not url.startswith(("http://", "https://")) or url in seen:
            continue
        if r.get("bitrate") and r["bitrate"] < min_bitrate:
            continue
        seen.add(url)
        out.append(r)
    return out


def rb_gather(args, language=None, country=None, countrycode=None) -> list:
    rows, seen = [], set()

    def extend(batch):
        for r in batch:
            url = r.get("url_resolved") or r.get("url") or ""
            if url and url not in seen:
                seen.add(url)
                rows.append(r)

    if args.speech_only or args.tag:
        for tag in (args.tag or SPEECH_TAGS):
            extend(rb_search(args.candidates, args.min_bitrate, language,
                             country, tag, countrycode))
    if not args.tag:
        extend(rb_search(args.candidates, args.min_bitrate, language, country,
                         None, countrycode))
    if args.speech_only:
        rows = [r for r in rows if not rb_looks_musical(r)]
    return rows


def rb_station_id(row: dict, url: str, suffix: str) -> str:
    """ASCII id; CJK-only names fall back to the stream host."""
    base = slugify(row.get("name") or "", "")
    if not base:
        host = urllib.parse.urlparse(url).hostname or "stream"
        base = slugify(host.replace(".", "_"), "stream")
    return f"{base[:32]}_{suffix[:3]}"


def save_probe_clip(url: str, ffmpeg: str, seconds: float, dest: Path) -> bool:
    cmd = [ffmpeg, "-nostdin", "-hide_banner", "-loglevel", "error",
           "-user_agent", USER_AGENT, "-rw_timeout", "15000000",
           "-t", str(seconds), "-i", url,
           "-vn", "-ac", "1", "-ar", str(SAMPLE_RATE), "-y", str(dest)]
    try:
        subprocess.run(cmd, capture_output=True, timeout=seconds + 30,
                       **HIDDEN)
    except subprocess.TimeoutExpired:
        return False
    return dest.exists() and dest.stat().st_size > 32_000


def _entry_from_rb(row: dict, sid: str, label: str, expected: list,
                   asr_lang: str = "") -> dict:
    cc = (row.get("countrycode") or "").upper()
    return {
        "id": sid,
        "name": (row.get("name") or "").strip() or row.get("url", ""),
        "url": row.get("url_resolved") or row.get("url"),
        "language": label,
        "expected_langs": expected,
        "region": REGION_BY_CC.get(cc, "unknown"),
        "country": row.get("country") or "unknown",
        "country_code": cc,
        "city": row.get("state") or "",
        "category": rb_categorise(row),
        "enabled": True,
        "notes": (f"radio-browser {row.get('codec', '?')} "
                  f"{row.get('bitrate', '?')}kbps"
                  + (f", asr_lang={asr_lang}" if asr_lang else "")),
    }


def build_discover_queries(args) -> list:
    """Turn the selected languages/countries into directory queries.

    With combine=True a language and a country are sent together, so you get
    "Tamil stations in Malaysia" rather than every Tamil station plus every
    Malaysian station.
    """
    langs = [x for x in (args.language or []) if x]
    countries = [x for x in (args.country or []) if x]
    codes = [x for x in (getattr(args, "countrycode", None) or []) if x]
    combine = bool(getattr(args, "combine", False))

    def lang_profile(name: str):
        return LANG_PROFILES.get(
            name.lower(), (name.lower(), [norm_lang(name) or name[:2]]))

    queries = []
    places = ([("country", c) for c in countries]
              + [("cc", c) for c in codes])

    if combine and langs and places:
        for name in langs:
            label, expected = lang_profile(name)
            for kind, place in places:
                pretty = CC_NAMES.get(place, place) if kind == "cc" else place
                queries.append({
                    "desc": f"{name} in {pretty}",
                    "language": name,
                    "country": place if kind == "country" else None,
                    "cc": place if kind == "cc" else None,
                    "label": label, "expected": expected,
                    "suffix": f"{label}_{slugify(str(place), 'x')}",
                })
        return queries

    for name in langs:
        label, expected = lang_profile(name)
        queries.append({"desc": f"language={name}", "language": name,
                        "country": None, "cc": None, "label": label,
                        "expected": expected, "suffix": label})
    for kind, place in places:
        pretty = CC_NAMES.get(place, place) if kind == "cc" else place
        queries.append({
            "desc": f"country={pretty}", "language": None,
            "country": place if kind == "country" else None,
            "cc": place if kind == "cc" else None,
            "label": "unknown", "expected": [],
            "suffix": slugify(str(place), "cc"),
        })
    return queries


def discover_core(args, known_urls=None, known_ids=None, on_status=None,
                  on_found=None) -> list:
    """Search radio-browser, verify candidates in parallel, return entries.

    Candidates used to be probed one at a time, which meant a three-language
    search could run for 15 minutes with nothing to show. Now the directory
    lookups report as they land and the stream probes run concurrently, with
    progress pushed through on_status(done, total, message).
    """
    known_urls = set(known_urls or ())
    known_ids = set(known_ids or ())
    found: list = []

    def status(done, total, message):
        if on_status:
            try:
                on_status(done, total, message)
            except Exception:                              # noqa: BLE001
                pass

    # ---- 1. ask the directory (a handful of HTTP calls) ----------------
    queries = build_discover_queries(args)
    if not queries:
        log("nothing to search for: pick at least one language or country")
        return []

    shortlist = []                    # (candidate, label, expected, suffix)
    seen_urls = set(known_urls)
    for i, q in enumerate(queries, 1):
        status(0, 0, f"searching radio-browser: {q['desc']} "
                     f"({i}/{len(queries)})")
        cands = rb_gather(args, language=q["language"], country=q["country"],
                          countrycode=q["cc"])
        label, expected, suffix = q["label"], q["expected"], q["suffix"]
        log(f"=== {q['desc']}: {len(cands)} candidate(s) from the directory")

        picked = 0
        # probe at most a few times the number we want to keep
        budget = max(args.per_query * 4, args.per_query + 6)
        for c in cands:
            if picked >= budget:
                break
            url = c.get("url_resolved") or c.get("url")
            if not url or url in seen_urls:
                continue
            seen_urls.add(url)
            this_label, this_expected = label, expected
            if not q["language"]:
                # searching by country only: take the language from the entry
                for lang in [x.strip().lower() for x in
                             (c.get("language") or "").split(",") if x.strip()]:
                    if lang in LANG_PROFILES:
                        this_label, this_expected = LANG_PROFILES[lang]
                        break
            shortlist.append((c, this_label, this_expected, suffix))
            picked += 1

    if not shortlist:
        log("no new candidates (everything found is already in your list)")
        status(0, 0, "no new candidates")
        return []

    # ---- 2. probe the shortlist concurrently ---------------------------
    total = len(shortlist)
    log(f"testing {total} candidate stream(s) with "
        f"{args.probe_workers} workers")
    status(0, total, f"testing {total} streams...")

    fake = [Station(id=f"cand{i}", name="", url=c[0].get("url_resolved")
                    or c[0].get("url"))
            for i, c in enumerate(shortlist)]
    by_probe_id = {st.id: shortlist[i] for i, st in enumerate(fake)}
    done = {"n": 0, "ok": 0}
    results = {}
    lock = threading.Lock()

    def finished(st, res):
        with lock:
            done["n"] += 1
            n = done["n"]
            results[st.id] = res
            if res.get("ok") and res.get("rms", 0) >= args.min_rms:
                done["ok"] += 1
        cand = by_probe_id[st.id][0]
        name = (cand.get("name") or "?").strip()[:34]
        if res.get("ok") and res.get("rms", 0) >= args.min_rms:
            log(f"  ok    {name:<34} rms={res['rms']}")
        elif res.get("ok"):
            log(f"  quiet {name:<34} rms={res['rms']} < {args.min_rms}")
        else:
            log(f"  dead  {name:<34} {str(res.get('error', '?'))[:44]}")
        status(n, total, f"tested {n}/{total} - {done['ok']} usable so far")

    probe_all(fake, args.ffmpeg, args.probe_seconds, args.probe_workers,
              on_result=finished)

    # ---- 3. keep the good ones, in directory (popularity) order --------
    session = requests.Session()
    tmp_dir = Path(DEFAULT_SOURCE_DIR)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    per_query_count: dict = {}

    for st in fake:
        cand, label, expected, suffix = by_probe_id[st.id]
        res = results.get(st.id, {})
        if not res.get("ok") or res.get("rms", 0) < args.min_rms:
            continue
        if per_query_count.get(suffix, 0) >= args.per_query:
            continue
        url = cand.get("url_resolved") or cand.get("url")

        sid = rb_station_id(cand, url, suffix)
        base, n = sid, 2
        while sid in known_ids:
            sid = f"{base}_{n}"
            n += 1

        asr_lang = ""
        if args.verify_asr:
            clip = tmp_dir / ".discover_probe.wav"
            clip.unlink(missing_ok=True)
            status(total, total, f"checking the language of {sid}")
            if not save_probe_clip(url, args.ffmpeg, 10.0, clip):
                log(f"  skip  {sid:<34} could not capture an ASR probe")
                continue
            context = Station(
                id=sid, name=(cand.get("name") or sid).strip(), url=url,
                language=label or "unknown", expected_langs=list(expected))
            try:
                checked = transcribe_with_failover(
                    clip, args, session, station=context)
                asr_lang = (checked.get("lang") or "").strip().lower()
            except Exception as exc:                       # noqa: BLE001
                log(f"  skip  {sid:<34} language check failed: "
                    f"{str(exc)[:60]}")
                continue
            finally:
                clip.unlink(missing_ok=True)
            if not asr_lang:
                log(f"  skip  {sid:<34} ASR returned no language")
                continue
            if expected and not langs_agree(asr_lang, expected):
                log(f"  skip  {sid:<34} heard '{asr_lang}', wanted {expected}")
                continue
            if not expected:
                label = norm_lang(asr_lang) or label
                expected = [label]

        entry = _entry_from_rb(cand, sid, label, expected, asr_lang)
        known_ids.add(sid)
        known_urls.add(url)
        per_query_count[suffix] = per_query_count.get(suffix, 0) + 1
        found.append(entry)
        log(f"  KEEP  {entry['name'][:34]:<34} "
            f"{str(entry['country'])[:14]:<15}{entry['category']:<10} id={sid}")
        if on_found:
            try:
                on_found(entry)
            except Exception:                              # noqa: BLE001
                pass

    status(total, total, f"done - {len(found)} station(s) added")
    log(f"discover: kept {len(found)} of {total} candidate(s)")
    return found


def cmd_discover(args) -> int:
    """Find candidate streams by language/country and verify each one."""
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    existing: list = []
    if args.append and out_path.exists():
        data = json.loads(out_path.read_text(encoding="utf-8"))
        existing = data["stations"] if isinstance(data, dict) else data

    found = discover_core(args,
                          known_urls={s.get("url") for s in existing},
                          known_ids={s.get("id") for s in existing})
    accepted = list(existing) + found
    if not accepted:
        return 2

    for i, entry in enumerate(accepted):        # validate before writing
        Station.from_dict(entry, i)
    out_path.write_text(json.dumps({"stations": accepted},
                                   ensure_ascii=False, indent=2),
                        encoding="utf-8")
    log(f"wrote {len(accepted)} station(s) -> {out_path}")
    log(f"next:  python {Path(sys.argv[0]).name} probe --config {out_path}")
    return 0


# --------------------------------------------------------------------------
# init-config / merge / guide
# --------------------------------------------------------------------------
def cmd_init_config(args) -> int:
    path = Path(args.config)
    if path.exists() and not args.force:
        log(f"'{path}' already exists (pass --force to overwrite)")
        return 1
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "_comment": [
            "Station roster for radio_dataset.py.",
            "language        your ground-truth label for the station",
            "expected_langs  ASR codes you accept; anything else sets "
            "lang_match=false",
            "region/country/country_code/city  provenance saved on every clip",
            "category        news | talk | music | mixed | business | traffic",
            "enabled         false parks a station without deleting it",
            "Live stream URLs rot: re-run `probe` before a long collection.",
        ],
        "stations": builtin_station_dicts(),
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                    encoding="utf-8")
    log(f"wrote {len(payload['stations'])} stations -> {path}")
    return 0


def cmd_merge(args) -> int:
    """Fold clips from other dataset folders into this one, re-numbering ids.

    Sequence numbers restart per station in every run, so ids can collide
    across folders. Each imported clip therefore gets a fresh sequence number
    and its audio is copied under the new name; nothing is overwritten.
    """
    dest = Path(args.outdir)
    (dest / "audio").mkdir(parents=True, exist_ok=True)
    args._outdir = dest

    stations = None
    try:
        stations = load_stations(Path(args.config))
    except SystemExit:
        pass

    existing = dedupe_rows(read_manifest(dest / "metadata.jsonl"))
    next_seq: dict = {}
    for r in existing:
        m = re.search(r"__(\d+)$", r.get("id", ""))
        if m:
            sid = r.get("station_id", "")
            next_seq[sid] = max(next_seq.get(sid, 0), int(m.group(1)))
    taken_ids = {r.get("id") for r in existing}

    imported = orphans = skipped = 0
    new_rows = []

    for src_name in args.source:
        src = Path(src_name)
        if src.resolve() == dest.resolve():
            log(f"skipping {src} (same as --outdir)")
            continue
        if not src.exists():
            log(f"skipping {src} (not found)")
            continue
        rows = dedupe_rows(read_manifest(src / "metadata.jsonl"))
        claimed = set()
        log(f"--- {src}: {len(rows)} manifest row(s) ---")

        for r in rows:
            rel = r.get("audio_path") or ""
            wav = (src / rel) if rel else None
            if wav is not None and wav.exists():
                claimed.add(wav.resolve())
            elif not args.keep_missing:
                skipped += 1
                continue

            sid = r.get("station_id") or "unknown"
            seq = next_seq.get(sid, 0) + 1
            next_seq[sid] = seq
            new_id = f"{sid}__{seq:05d}"
            while new_id in taken_ids:
                seq += 1
                next_seq[sid] = seq
                new_id = f"{sid}__{seq:05d}"
            taken_ids.add(new_id)

            row = dict(r)
            row["id"] = new_id
            row["imported_from"] = str(src)
            row["original_id"] = r.get("id", "")

            if wav is not None and wav.exists():
                target_dir = dest / "audio" / sid
                target_dir.mkdir(parents=True, exist_ok=True)
                target = target_dir / f"{new_id}{wav.suffix}"
                if not args.dry_run:
                    shutil.copy2(wav, target)
                row["audio_path"] = f"audio/{sid}/{target.name}"
            else:
                row["audio_path"] = ""
                row["keep"] = False
            new_rows.append(row)
            imported += 1

        if args.include_orphans:
            for wav in sorted((src / "audio").rglob("*.wav")):
                if wav.resolve() in claimed:
                    continue
                sid = wav.parent.name
                seq = next_seq.get(sid, 0) + 1
                next_seq[sid] = seq
                new_id = f"{sid}__{seq:05d}"
                taken_ids.add(new_id)
                target_dir = dest / "audio" / sid
                target_dir.mkdir(parents=True, exist_ok=True)
                target = target_dir / f"{new_id}.wav"
                dur = 0.0
                try:
                    with wave.open(str(wav), "rb") as wf:
                        dur = wf.getnframes() / float(wf.getframerate() or 1)
                except Exception:                          # noqa: BLE001
                    pass
                if not args.dry_run:
                    shutil.copy2(wav, target)
                new_rows.append({
                    "id": new_id,
                    "audio_path": f"audio/{sid}/{target.name}",
                    "station_id": sid,
                    "duration_sec": round(dur, 3),
                    "sample_rate": SAMPLE_RATE, "channels": CHANNELS,
                    "text": "", "asr_lang": "", "n_chars": 0, "n_words": 0,
                    "status": "pending", "error": "", "keep": False,
                    "words_json": "", "n_words_timed": 0,
                    "word_timing_status": "pending",
                    "word_timing_mode": "", "word_timing_source": "",
                    "note": "imported unlabelled; run `retry` to transcribe",
                    "imported_from": str(src), "original_id": "",
                })
                orphans += 1

    if args.dry_run:
        log(f"DRY RUN: would import {imported} labelled clip(s), "
            f"{orphans} unlabelled, skip {skipped} with missing audio")
        return 0

    if new_rows:
        with (dest / "metadata.jsonl").open("a", encoding="utf-8") as fh:
            for row in new_rows:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    log(f"imported {imported} labelled clip(s), {orphans} unlabelled, "
        f"skipped {skipped} with missing audio -> {dest}")
    if orphans:
        log(f"run `retry --retry-pending` to label the {orphans} "
            f"unlabelled clip(s)")
    write_exports(dest, stations)
    return 0


def cmd_cleanup(args) -> int:
    """Preview-first cleanup for audio that lacks a usable transcript."""
    categories = tuple(args.category or ("orphan", "partial"))
    try:
        preview = cleanup_dataset_audio(Path(args.outdir), categories, delete=False)
    except (RuntimeError, ValueError) as exc:
        log(f"cleanup refused: {exc}")
        return 2

    active = [f"{name}={count}" for name, count in preview["counts"].items()
              if count]
    log("cleanup audit: " + (", ".join(active) if active else "no candidates"))
    log(f"  total {preview['count']} file(s), {fmt_hms(preview['duration_sec'])}, "
        f"{preview['bytes'] / (1024 * 1024):.1f} MiB")
    limit = len(preview["candidates"]) if args.list_all else 25
    for item in preview["candidates"][:limit]:
        log(f"  {item['category']:<9} {fmt_mmss(item['duration_sec']):>6}  "
            f"{item['relative_path']}")
    if preview["count"] > limit:
        log(f"  ... {preview['count'] - limit} more (pass --list-all to show all)")

    if not args.delete:
        log("PREVIEW ONLY: nothing was deleted. Re-run with --delete; "
            "pending/asr_error/empty are included only when explicitly selected.")
        return 0
    if not preview["count"]:
        return 0

    if not args.yes:
        if not sys.stdin.isatty():
            log("refusing non-interactive deletion without --yes")
            return 2
        phrase = input(
            f"Type DELETE to permanently remove {preview['count']} file(s): ")
        if phrase.strip() != "DELETE":
            log("cleanup cancelled; nothing was deleted")
            return 1

    # Re-acquire the lock and re-audit immediately before deletion so a stale
    # preview can never authorize a different set while collection is active.
    try:
        result = cleanup_dataset_audio(
            Path(args.outdir), categories, delete=True,
            expected_fingerprint=preview["fingerprint"])
    except (RuntimeError, ValueError) as exc:
        log(f"cleanup refused: {exc}")
        return 2
    log(f"deleted {len(result['deleted'])}/{result['count']} audited file(s); "
        f"updated {result['updated_rows']} manifest row(s)")
    for item, error in result["failed"]:
        log(f"  could not delete {item['relative_path']}: {error}")
    return 2 if result["failed"] else 0


def cmd_keys(args) -> int:
    """Show or adjust per-key status and allowance."""
    profiles = getattr(args, "_profiles", None) or load_profiles(args.models_file)
    if args.enable:
        ok = enable_key_digest(args.enable)
        log(f"key {args.enable}: {'re-enabled' if ok else 'not found'}")
        return 0 if ok else 1
    if args.reset:
        ok = reset_key_usage(args.reset)
        log(f"key {args.reset}: {'usage reset' if ok else 'not found'}")
        return 0 if ok else 1
    if args.set_limit:
        set_key_allowance(args.set_limit, args.limit, args.unit)
        log(f"key {args.set_limit}: allowance {args.limit:g} {args.unit}")
        return 0

    rows = key_report(profiles)
    if not rows:
        log("no API keys configured")
        return 1
    print(f"{'model':<24}{'key':<12}{'from':<22}{'status':<11}"
          f"{'used':>14}{'allowance':>14}{'left':>14}{'clips':>7}  doing")
    for row in rows:
        limit = (f"{row['limit']:g} {row['unit']}" if row["limit"]
                 else "unmetered")
        left = ("-" if row["remaining"] is None
                else f"{row['remaining']:,.1f}")
        print(f"{str(row['profile_label'])[:23]:<24}{row['digest']:<12}"
              f"{str(row['source'])[:21]:<22}{row['status']:<11}"
              f"{row['used']:>10,.1f} {row['unit'][:3]:<3}{limit:>14}"
              f"{left:>14}{row['requests']:>7}  {row['doing'] or '-'}")
        if row["last_error"]:
            print(f"{'':<24}last error: {row['last_error'][:90]}")
    print(f"\nusage is stored in {key_state_path()} by key digest only")
    return 0


def cmd_purge(args) -> int:
    """Preview-first removal of manifest rows that hold no usable transcript."""
    categories = tuple(args.category or ("failed", "empty", "excluded",
                                         "deleted"))
    try:
        preview = purge_dataset_rows(Path(args.outdir), categories, delete=False)
    except (RuntimeError, ValueError) as exc:
        log(f"purge refused: {exc}")
        return 2

    active = [f"{name}={count}" for name, count in preview["counts"].items()
              if count]
    log("purge audit: " + (", ".join(active) if active else "no rows"))
    log(f"  {preview['count']} row(s), {preview['audio_files']} audio file(s), "
        f"{fmt_hms(preview['duration_sec'])}, "
        f"{preview['bytes'] / (1024 * 1024):.1f} MiB")
    limit = preview["count"] if args.list_all else 25
    for item in preview["items"][:limit]:
        detail = item["relative_path"] or "(no audio)"
        log(f"  {item['category']:<8} {item['row_id']:<34} {detail}"
            + (f"  {item['error'][:60]}" if item["error"] else ""))
    if preview["count"] > limit:
        log(f"  ... {preview['count'] - limit} more (pass --list-all to show all)")

    if not args.delete:
        log("PREVIEW ONLY: nothing was removed. Re-run with --delete. "
            "Retry failed/pending clips first: most failures are gateway "
            "problems, not bad audio.")
        return 0
    if not preview["count"]:
        return 0

    if not args.yes:
        if not sys.stdin.isatty():
            log("refusing non-interactive removal without --yes")
            return 2
        phrase = input(f"Type REMOVE to drop {preview['count']} row(s) and "
                       f"delete {preview['audio_files']} file(s): ")
        if phrase.strip() != "REMOVE":
            log("purge cancelled; nothing was removed")
            return 1

    try:
        result = purge_dataset_rows(
            Path(args.outdir), categories, delete=True,
            expected_fingerprint=preview["fingerprint"])
    except (RuntimeError, ValueError) as exc:
        log(f"purge refused: {exc}")
        return 2
    log(f"removed {result['removed_rows']} row(s) and "
        f"{result['deleted_files']} audio file(s); copies appended to "
        f"{REMOVED_ROWS_NAME}")
    for row_id, error in result["failed"]:
        log(f"  could not delete audio for {row_id}: {error}")
    return 2 if result["failed"] else 0


def cmd_adopt(args) -> int:
    """Register legacy/external WAVs that have no manifest row.

    Current collection writes a pending row before queueing ASR. Older runs,
    manually copied audio, or versions predating that checkpoint may still
    have complete orphan WAVs. This registers them as status=pending so
    `retry --retry-pending` can label them instead of deleting them.
    """
    outdir = Path(args.outdir)
    args._outdir = outdir
    audio_dir = outdir / "audio"
    if not audio_dir.exists():
        log(f"no audio folder in {outdir}")
        return 1

    rows = dedupe_rows(read_manifest(outdir / "metadata.jsonl"))
    linked = {str(r.get("audio_path") or "").replace("\\", "/")
              for r in rows if r.get("audio_path")}
    next_seq: dict = {}
    taken = {r.get("id") for r in rows}
    for r in rows:
        m = re.search(r"__(\d+)$", r.get("id", ""))
        if m:
            sid = r.get("station_id", "")
            next_seq[sid] = max(next_seq.get(sid, 0), int(m.group(1)))

    station_meta = {}
    try:
        for st in load_stations(Path(args.config)):
            station_meta[st.id] = st.meta()
    except SystemExit:
        pass

    orphans = []
    for wav in sorted(audio_dir.rglob("*.wav")):
        rel = str(wav.relative_to(outdir)).replace("\\", "/")
        if rel not in linked:
            orphans.append(wav)
    if not orphans:
        log("every WAV already has a manifest row - nothing to adopt")
        return 0

    total_sec = 0.0
    new_rows = []
    for wav in orphans:
        sid = wav.parent.name
        try:
            with wave.open(str(wav), "rb") as wf:
                rate = wf.getframerate() or SAMPLE_RATE
                dur = wf.getnframes() / float(rate)
                channels = wf.getnchannels()
        except Exception as exc:                           # noqa: BLE001
            log(f"  skipping {wav.name}: unreadable ({exc})")
            continue
        if dur < args.min_sec_keep:
            log(f"  skipping {wav.name}: only {dur:.1f}s", level=2)
            continue
        seq = next_seq.get(sid, 0) + 1
        next_seq[sid] = seq
        clip_id = f"{sid}__{seq:05d}"
        while clip_id in taken:
            seq += 1
            next_seq[sid] = seq
            clip_id = f"{sid}__{seq:05d}"
        taken.add(clip_id)
        total_sec += dur
        stamp = ""
        m = re.search(r"__(\d{8}T\d{6}Z)__", wav.name)
        if m:
            raw = m.group(1)
            stamp = (f"{raw[0:4]}-{raw[4:6]}-{raw[6:8]}T"
                     f"{raw[9:11]}:{raw[11:13]}:{raw[13:15]}Z")
        row = {
            "id": clip_id,
            "audio_path": str(wav.relative_to(outdir)).replace("\\", "/"),
            "station_id": sid,
            **{k: v for k, v in (station_meta.get(sid) or {}).items()
               if k != "station_id"},
            "duration_sec": round(dur, 3),
            "sample_rate": rate,
            "channels": channels,
            "recorded_at_utc": stamp,
            "text": "", "asr_lang": "", "asr_lang_norm": "",
            "n_chars": 0, "n_words": 0,
            "status": "pending", "error": "", "keep": False,
            "words_json": "", "n_words_timed": 0,
            "word_timing_status": "pending",
            "word_timing_mode": "", "word_timing_source": "",
            "note": "recorded but never transcribed; adopted by `adopt`",
        }
        if args.analyse:
            try:
                with wave.open(str(wav), "rb") as wf:
                    pcm = wf.readframes(wf.getnframes())
                row.update(analyze_pcm(pcm))
            except Exception:                              # noqa: BLE001
                pass
        new_rows.append(row)

    if args.dry_run:
        log(f"DRY RUN: would adopt {len(new_rows)} clip(s), "
            f"{fmt_hms(total_sec)} of audio")
        return 0

    with (outdir / "metadata.jsonl").open("a", encoding="utf-8") as fh:
        for row in new_rows:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    log(f"adopted {len(new_rows)} clip(s), {fmt_hms(total_sec)} of audio, "
        f"as status=pending")
    log(f"label them with:  python {Path(sys.argv[0]).name} retry "
        f"--retry-pending")
    stations = None
    try:
        stations = load_stations(Path(args.config))
    except SystemExit:
        pass
    write_exports(outdir, stations)
    return 0


GUIDE = """
RaDUO - record speech, transcribe it, train a model with it
===========================================================

WHAT IT DOES
  Records many radio stations at once, your microphone or audio files, cuts
  them into clips, sends every clip to one or more speech-to-text models, and
  writes a labelled dataset with region/country/language features. That
  dataset can fine-tune or build a speech model of your own.

  Run it without a command to open the window. Everything below also has a
  place there.

LAYOUT
  source/stations.json      the station roster (edit this; optional - a
                            36-station roster is built into the script)
  dataset/                  everything the tool produces
    audio/<station>/*.wav   16 kHz mono WAV clips
    metadata.jsonl          SOURCE OF TRUTH, one JSON object per clip
    dataset.xlsx            Excel workbook incl. a `balance` sheet
    dataset_readable.csv    human-readable CSV (friendly headers, mm:ss)
    manifest.csv            full flat CSV, every field
    metadata.csv            training file, including audio-quality features
    word_timings/*.json     normalized word/start/end timing sidecars
    transcripts.csv         every model's answer, when several were asked
    crosscheck_readable.csv model-vs-model comparison, worst rows first
    training/<stt|tts>/     training folders, see TRAINING A MODEL

FIRST RUN
  1. python radio_dataset.py get-ffmpeg       # if this computer has none
  2. python radio_dataset.py get-model        # free, no API key needed
  3. python radio_dataset.py probe            # confirm streams are alive
  4. python radio_dataset.py collect --hours 10 --backend local
  5. python radio_dataset.py stats            # what did I get?

EVERYDAY COMMANDS
  probe        check every stream, randomised clip length (--probe-seconds 4-10)
  collect      the main job: record + label. Ctrl+C once to stop cleanly.
  record       record your own voice from the microphone and transcribe it
  import       add audio or video files you already have
  multi        ask more models about clips that are already in the dataset
  retry        re-label failed, empty, cut-off or pending clips
  cleanup      preview interrupted/untranscribed audio; deletes only with an
               explicit category, --delete, and confirmation
  adopt        register legacy orphan WAVs as pending instead of deleting them
  crosscheck   re-label a sample with the OTHER model, report agreement
  export       rebuild the xlsx and CSVs from metadata.jsonl
  stats        breakdowns by language / region / country / category / station
  discover     find new stations from radio-browser.info and verify them
  merge        fold another dataset folder into this one, re-numbering ids
  prepare      make a training folder: prepare stt, or prepare tts
  train        train it: fine-tune an existing model or start from scratch
  use-model    serve your speech-to-text model, or let your voice speak
  init-config  write the built-in roster to source/stations.json
  guide        print this text

YOUR OWN VOICE AND FILES
    record                                    press Enter to stop
    record --seconds 30 --name "Ana" --language english
    record --list-devices
    import interview.mp3 lecture.mp4 --name "Ana" --language english
  Long recordings are split at pauses. In the window, open My voice.

  My voice can also show sentences to read aloud. Their text is known, so no
  model is asked and the clips are approved straight away.

THE FREE MODEL
    get-model base                 148 MB, quick
    get-model small                486 MB, the best choice for most computers
    get-model large-v3-turbo       1.6 GB, the most accurate
    collect --backend local --model small
  Whisper then runs on this computer: no key, no cost, and no audio is sent
  anywhere. On four processor cores "small" works about three times as fast as
  people speak, so with many stations clips wait until after the recording.

SEVERAL MODELS FOR THE SAME CLIP
    collect --profile openrouter-whisper --also deepgram-nova-3 \
            --also elevenlabs-scribe
    multi --also deepgram-nova-3 --sample 50  for clips you already have
  Every answer is kept. The one most models agree on becomes the transcript,
  your main model wins a tie, and clips with little agreement are marked for
  checking. Text you corrected or approved is never replaced. Each extra model
  is one more request per clip, and is charged that way.

EMPTY, SHORT AND CUT-OFF CLIPS
  Before a clip is sent, its loudness is measured. A broken or silent file is
  marked "no audio" without costing a request. If people speak but the answer
  is empty, only the spoken part is sent again. If a transcript stops while
  people are still talking, the rest is sent and joined on. If a request times
  out, the clip is sent in two halves. Clips also run on for a moment so that
  they end at a pause. Turn the repairs off with --recover off.

TRAINING A MODEL
    prepare stt --checked-only     folder with clips, transcripts and scripts
    train stt                      fine-tune Whisper small on your clips
    train stt --base openai/whisper-large-v3-turbo
    train stt --from-scratch       your own weights, needs very much data
    use-model stt                  serve it; RaDUO lists "My trained model"
    train tts --i-have-permission  a voice made from your own recordings
    use-model tts "Good morning"   writes a WAV file
  The first run installs PyTorch into the training folder (2 to 6 GB). An
  NVIDIA graphics card is strongly advised. Without one, "prepare stt --zip"
  packs the clips for free training on Google Colab; docs/TRAINING.md explains
  it step by step. --azure adds upload files for Azure Custom Speech.
  A voice is only ever built from recordings of your own, never from radio.

PICKING WHAT TO RECORD
  In the window, open Radio. Search the station list, or choose Language,
  Country, Region or Type and a value, then press "Only these", "Add" or
  "Remove". Single stations are ticked by clicking their box.

  On the CLI, --only / --exclude match id, name, language, region, country or
  category/type:
    collect --only cantonese --only malay
    collect --only "Hong Kong" --exclude music
    probe  --only Taiwan

CONTROLLING CLIP LENGTH
  Default is a weighted mix: 40% ~20s, 35% ~30s, 25% spread up to 180s.
  Force a uniform range instead:  collect --min-sec 30 --max-sec 60

WATCHING IT WORK
  --log-level normal   one line per clip captured and per label (default)
  --log-level verbose  adds connect / queue / ASR-send events
  --status-every 25    live per-station board: who is recording what, right now
  --report-every 60    rolling totals, throughput and ETA

CONFIGURING THE SPEECH-TO-TEXT MODEL
  A model is just three things: an endpoint, a model id and (maybe) a token.
  Saved sets of those live in source/models.json and are editable on the
  Models page, or straight from the command line:

    collect --api http://my-server:8820/v1/audio/transcriptions \
            --model qwen3-asr
    collect --api https://api.openai.com/v1/audio/transcriptions \
            --model whisper-1 --token-env OPENAI_API_KEY
    collect --backend elevenlabs --model scribe_v1 \
            --token-env ELEVENLABS_API_KEY
    collect --backend revolab --revolab-model aisyah-1.0-pro \
            --token-env REVOLAB_API_KEY

  --backend picks the wire protocol only:
    qwen / openai / custom  POST to /v1/audio/transcriptions,
                            token sent as 'Authorization: Bearer ...'
    elevenlabs              POST to /v1/speech-to-text,
                            token sent as 'xi-api-key', returns word timings
    revolab                 POST to RevoLab's native /v1/stt,
                            token sent as 'Authorization: Bearer ...'
    deepgram                the clip is the request body, options ride in the
                            query string, key sent as 'Authorization: Token'
    inworld                 base64 audio inside a JSON body,
                            key sent as 'Authorization: Basic ...'

  BUILT-IN PROVIDERS
  Each of these is ready on the Models page; add a key and select it. Nothing is
  called until you do, and every metered chain is announced before a run starts.

    qwen-local           self-hosted Qwen3-ASR, unmetered      (openai)
    openrouter-whisper   openai/whisper-large-v3 and many more (openai)
                         https://openrouter.ai/api/v1/audio/transcriptions
                         key: $OPENROUTER_API_KEY
    telnyx-whisper       openai/whisper-large-v3-turbo,        (openai)
                         distil-whisper/distil-large-v2, deepgram/nova-3
                         https://api.telnyx.com/v2/ai/audio/transcriptions
                         key: $TELNYX_API_KEY, segment timestamps only
    deepgram-nova-3      nova-3 and any other Deepgram model   (deepgram)
                         https://api.deepgram.com/v1/listen
                         key: $DEEPGRAM_API_KEY; word timings, transcript
                         confidence, detected language, smart formatting
    inworld-stt-1        inworld/inworld-stt-1                 (inworld)
                         https://api.inworld.ai/stt/v1/transcribe
                         key: $INWORLD_API_KEY; reports the transcribed
                         duration but no detected language, so lang_match
                         stays unknown for its clips
    elevenlabs-scribe    scribe_v1 / v1_experimental / v2      (elevenlabs)
    revolab-aisyah-pro   aisyah-1.0-pro / aisyah-1.0-flash     (revolab)

  OpenRouter and Telnyx need no protocol of their own: both accept the OpenAI
  transcription upload, so they use 'openai' with their own endpoint and model.
  OpenRouter reports the audio seconds and real token counts it charged for, so
  a key metered in tokens shows measured usage rather than an estimate.

    collect --backend deepgram --deepgram-model nova-3 \
            --token-env DEEPGRAM_API_KEY
    collect --backend inworld --token-env INWORLD_API_KEY
    collect --profile openrouter-whisper
    collect --profile telnyx-whisper

  Deepgram asks for language detection when --send-language is auto, and sends
  the hint as a constraint otherwise. --no-deepgram-smart-format returns raw
  unpunctuated text; --deepgram-diarize tags speakers.

  REVOLAB AISYAH
    Built-in profile 'revolab-aisyah-pro' points at https://api.revolab.ai/v1/stt
    with model aisyah-1.0-pro and reads the key from $REVOLAB_API_KEY, so the
    secret never touches source/models.json:

      setx REVOLAB_API_KEY "rvl_live_..."      (new shell afterwards)
      collect --profile revolab-aisyah-pro --hours 10

    Use https://api.revolab.ai/v1/stt as the endpoint, not a docs.revolab.ai
    documentation link: the doc site answers a multipart POST with HTTP 405
    Not Allowed, which looks like an API outage. A profile carrying an Aisyah
    model or any revolab.ai URL is repaired automatically -- protocol switched
    to 'revolab' and the endpoint pointed at the real API -- and the change is
    logged, so an older openai-protocol profile starts working again.

    Speech-to-text models are aisyah-1.0-pro (accuracy first) and
    aisyah-1.0-flash (faster). Anything else is rejected before a request is
    made. The request sends the clip plus the model and, unless
    --send-language auto, a language hint. Every documented answer field is
    kept: the transcript, the detected language, and -- in their own columns --
    asr_confidence (transcript confidence, not language confidence),
    provider_duration_sec and provider_latency_ms. This API is metered, and
    collect prints a metered-chain warning before recording starts.

    Word-level timings are not part of the documented native response, so none
    are requested and word_timing_status records 'unsupported_provider'; any
    timings a response does carry are still normalized and saved. Pair the
    profile with an unmetered fallback, or route only selected languages to it,
    to keep spend predictable. Official reference:
      https://docs.revolab.ai/models          https://docs.revolab.ai/api/stt
      https://docs.revolab.ai/authentication  https://docs.revolab.ai/quickstart

  WORD TIMESTAMPS
    --word-timestamps auto     request OpenAI verbose_json word timings; if a
                               gateway explicitly rejects those optional fields,
                               remember it and retry transcription without them
    --word-timestamps openai   require the OpenAI timestamp request fields
    --word-timestamps off      do not request timestamps

  Responses may return top-level words or segments[].words; both are normalized
  to {word, start, end} seconds in word_timings/<clip-id>.json. Manifest, Excel,
  readable CSV, and metadata.csv include timing status/count/provenance. A retry
  removes stale sidecars before writing replacement timings.

  Qwen3-ASR-1.7B performs transcription. Official Qwen word timestamping uses
  Qwen3-ForcedAligner-0.6B after transcription, so a custom OpenAI-compatible
  server returns words only if its serving stack wires in alignment. `auto` is
  therefore the safe default; `not_returned` is recorded when accepted fields
  produce no words. Official reference:
    https://huggingface.co/docs/transformers/main/model_doc/qwen3_asr

  Reuse a saved profile instead of retyping:
    collect --profile elevenlabs-scribe

  Saved fallback setup: on the Models page, edit the primary model, add other
  models under "try these next", put them in the desired order, then Save to
  file. The order is retained in source/models.json. From the CLI, --fallback
  is repeatable and follows the selected profile's saved fallbacks:
    collect --profile qwen-local \
            --fallback office-qwen --fallback elevenlabs-scribe

  BACKUP ENDPOINT FOR ONE LANGUAGE
  A route picks the first model for a language; that model's own fallback list
  is what runs when it errors. So "English goes to Qwen, and if Qwen fails use
  another endpoint" is two settings:

    1. Models page -> select the Qwen model -> Edit -> under "If this gateway
       errors or is overloaded, try these next (in order)" add the backup
       (another self-hosted endpoint, RevoLab Aisyah, ElevenLabs Scribe ...).
    2. Same page, "Use a different model for one language": english goes to
       Qwen -> Set.

  The table below it then shows the whole plan per language, including an
  "If it fails, try" column, so a language whose model has no backup is
  visible as "nothing, the clip fails". Equivalent from the CLI, where the
  chain is the routed profile followed by its saved fallbacks:

    collect --route english=qwen-local --fallback revolab-aisyah-pro

  Each gateway is retried --asr-retries times on transient errors, then the
  next one in the chain is tried. After --failover-threshold consecutive
  failures a gateway is paused for --failover-cooldown seconds, so a dead
  endpoint stops eating clips. Add a backup to any metered profile too: it is
  the difference between a failed row and a labelled clip.

CLASS BALANCE
  A speech model trained on 4 hours of Malay and 20 minutes of Tamil learns
  Malay. The Dataset page, `stats`, and dataset.xlsx all report how evenly the
  usable audio is spread, per language, region, country, and category.

  Balance is measured on usable audio only -- kept clips that have a transcript
  -- because a class full of failed or empty clips looks large in the raw
  counts yet contributes nothing to training. Each class reports:

    Usable audio     hours that can actually be trained on
    % of usable      that class's share of the usable total
    Need for parity  extra audio required to match the largest class

  The header line names the even share (100% / number of classes), the verdict,
  the largest and smallest classes, and their ratio:

    balance (7 classes, even share 14.3%): imbalanced, malay 38.1% vs
    tamil 1.2% (x31.7); +6h12m00s needed for parity

  Verdicts come from the largest-to-smallest ratio: up to 1.5x balanced, up to
  3x mild imbalance, up to 10x imbalanced, beyond that severe. The Dataset
  page draws the groups as bars with a line at the even share, and highlights
  the ones that have clearly less. dataset.xlsx adds a `balance` sheet with
  the same figures per grouping.

  Ways to act on it: record longer with --only for the thin languages, weight
  the sampler in your training code, or cap the dominant class. Note the
  station list itself is uneven (108 English stations against 2 Tamil), so
  equal recording time does not produce equal audio.

  Route a station language to its own ordered chain with repeatable --route:
    collect --profile qwen-local \
            --route cantonese=hk-asr --route tamil=elevenlabs-scribe
    collect --profile qwen-local --route malay=revolab-aisyah-pro

  Route languages match by meaning, so malay / ms / msa all select the same
  stations; the roster spells languages out ("malay", "mandarin"). A route
  covers only the station's own language -- Malay stations also accept
  Indonesian transcripts for scoring, but an indonesian route never captures
  them. Every run prints "route <language> -> <model>" for each route, plus a
  warning when a routed gateway has no usable key, and the Models page writes
  models and routes straight to source/models.json so a restart keeps them
  (tokens typed into the UI are still never written).

  Transient errors retry the same gateway up to --asr-retries times. Permanent
  errors, exhausted retries, and missing credentials move to the next usable
  fallback. After --failover-threshold consecutive failures, the circuit
  breaker skips that gateway for --failover-cooldown seconds, including when
  it is the final gateway, so a dead service is not hammered.

  dataset/run_config.json records the resolved primary, every ordered default
  and routed chain, language routes, retry count, and breaker settings without
  storing tokens. Each metadata row records stt_endpoint, stt_gateway,
  asr_attempts, failover_used, asr_seconds, stt_backend, and asr_model, plus
  asr_confidence / provider_duration_sec / provider_latency_ms when the backend
  reports them; retry refreshes these fields and clears obsolete word-timing
  references and stale provider provenance.

  Tokens: prefer --token-env VAR (or the env-var field on the Models page) so
  the secret never reaches disk. --token works too but lands in your shell
  history, and saving a typed token to source/models.json stores it in plain
  text -- the UI asks first.

  SEVERAL KEYS FOR ONE PROVIDER
  Per-key quotas make "another key on the same endpoint" as useful as another
  endpoint, so a gateway can hold a list of keys and rotate through it. A key
  that answers 401, 402, 403 or 429 is parked for --key-cooldown seconds and
  the next key is used for that same request; the clip is not lost and the
  gateway is not abandoned. Only when every key is parked does the chain move
  on to the next gateway.

  Adding a key never means creating a second model. The API keys page has one
  button, "Add key...": paste the key, choose which model it belongs to, press
  Add. That is the whole procedure -- no environment variable to invent, no
  naming scheme, no duplicate profile. The same list is also editable inside a
  model's own Edit form.

  WHAT HAPPENS WHEN A KEY GOES WRONG
    rejected (401/403)   disabled at once and skipped from then on, so no later
                         clip waits on it; press "Switch on again" when
                         it is fixed
    out of allowance     rested for --key-cooldown seconds, then tried again
    (402/429)
    allowance used up    retired by this tool before a request is even sent

  In every case the next key takes over the same request, so the clip is not
  lost and the gateway is not abandoned. Only when no key is usable does the
  chain move to the next gateway.

  SEEING AND CAPPING WHAT EACH KEY SPENDS
  Providers meter differently, so each key carries its own allowance and unit:

    minutes / seconds / hours   audio sent to that key
    requests                    clips sent
    characters                  transcript characters returned
    tokens                      estimated as characters / 4

  Set it with "Edit..." (or when adding the key) and the API keys page
  shows, per key: which model it belongs to, where it came from, its status,
  the clip it is working on right now, used, allowance, remaining, clip count,
  audio sent, last use and last error. Rows are tinted while busy, resting,
  disabled or exhausted. Change the unit at any time -- usage is derived from
  raw counters, so nothing is lost. "Reset usage" zeroes the counters when the
  provider's billing period rolls over.

  Double-click a key (or "Edit...") to rename it, change its allowance, or
  paste a renewed key into the same slot -- the name and allowance carry over
  and usage restarts at zero, because the provider's quota did too. Keys that
  come from an environment variable are changed by editing that variable.

  The view refreshes on its own, roughly every second while a run is active and
  every few seconds otherwise, and it re-reads the usage file whenever another
  process has written to it, so a command-line run or a second window shows up
  too. Simultaneous writers can undercount, so treat the figures as a guard
  rail and check the provider's dashboard for the authoritative number.

  Counters live in source/key_usage.json, indexed by a short key digest, so
  that file contains no secrets and survives restarts. From the CLI:

    keys                                   status table for every key
    keys --set-limit 3f9a1c2b7d --limit 300 --unit minutes
    keys --reset 3f9a1c2b7d                new billing period
    keys --enable 3f9a1c2b7d               after fixing a rejected key

  Environment variables still work and remain the safest option, since nothing
  is written to disk: name one or several in the model's env-var field, and a
  single variable may itself hold a comma-separated list.

    collect --token-env REVOLAB_API_KEY,REVOLAB_API_KEY2
    collect --token "key_one,key_two" --key-cooldown 1800

  Keys are only ever identified in logs and files by a short digest.

LANGUAGES
  Every ISO 639-1 language is recognised, plus the ISO 639-3 codes speech APIs
  actually return: Chinese varieties (yue Cantonese, nan Hokkien, hak Hakka,
  wuu Wu, hsn Xiang, gan Gan), the regional languages of Indonesia (min, bug,
  ban, ace, bjn, mad, sas, gor, nij, bbc, mak, rej) and the Philippines (fil,
  ceb, ilo, hil, war, pam, bcl, pag), Arabic varieties (arz, ary, apc, acm,
  afb, aeb), South Asian languages (bho, mai, awa, sat, mni, kok, pnb, ckb ...)
  and major African ones.

  Names, two-letter codes, three-letter codes and BCP-47 tags all normalise to
  the same canonical code, so "malay", "ms", "msa", "may", "zsm" and "ms-MY"
  are one language, and "zh-yue" is Cantonese rather than Mandarin. The
  Transcripts page language picker lists every one of them.

  Note: eleven_v3 / eleven_multilingual_v2 etc. are TEXT-TO-SPEECH models and
  are rejected here. The speech-to-text models are scribe_v1,
  scribe_v1_experimental and scribe_v2.

  On a small credit budget, do not label everything twice. Label with qwen,
  then audit a sample:
      crosscheck --backend elevenlabs --sample 25
  You get per-language agreement scores and a worst-first CSV to review.

AUDIO QUALITY METADATA
  Every captured clip stores voiced_ratio, dbfs, rms, peak, and clipping_ratio
  in metadata.jsonl, manifest.csv, Excel, and metadata.csv. The readable CSV
  shows friendly percentages and dBFS values.

  voiced_ratio is the fraction of 25 ms frames above an adaptive energy floor.
  It is a cheap activity estimate, not a true speech detector: music can also
  score high. dbfs is RMS loudness relative to digital full scale; rms and peak
  are 16-bit PCM amplitudes; clipping_ratio is the fraction of sampled values
  near full scale. These are useful for filtering silence/clipping, balancing
  batches, quality review, curriculum sampling, or sample weights. Normally
  they are input metadata, not transcript targets.

KEEPING THE DATASET CLEAN AND RECOVERING INTERRUPTED RUNS
  --silence-rms 120     drop near-silent clips before spending an ASR call
  --drop-empty          delete audio whose successful transcript is empty
  --max-backlog 250     stop recording while ASR falls behind, bounding disk
  Music stations mostly produce empty transcripts. Prefer news/talk, or run
  `discover --speech-only`.

  New WAVs are written as .part files, atomically promoted only when complete,
  and registered as status=pending before entering the ASR queue. One Ctrl+C,
  Stop, or closing the GUI stops recording and drains queued transcription.
  After a force termination, run:
    retry --retry-pending

  Cleanup is never automatic and cannot run while collection owns the dataset:
    cleanup                         preview orphan WAVs + partial files only
    cleanup --delete                preview, then require typing DELETE
    cleanup --delete --yes          explicit non-interactive confirmation
    cleanup --category pending      preview pending audio (no deletion)
    cleanup --category asr_error --category empty --delete
    cleanup --category asr_error --category empty --category excluded --delete

  pending, asr_error, successful-empty, and hand-excluded clips are retryable
  or deliberate states and are never included by default. The GUI Dataset page
  has the same scoped audit and a second confirmation, plus "Clean up" ->
  "Delete audio that cannot be used", covering asr_error + empty + excluded:
  everything that can never reach the training export, leaving pending clips
  and orphan/partial files alone. Deletion is refused if the exact previewed
  file set changes before confirmation. Retry first, delete second: a failed
  clip is usually a gateway problem, not a bad recording.

  MAKING FAILED / PENDING ENTRIES DISAPPEAR
  Audio cleanup deletes files but keeps the manifest row, so the Transcripts
  list still shows "(failed: ...)" and "(pending transcription - use Retry)".
  Removing the row is a separate action:

    purge                           preview the default classes
    purge --category pending        preview pending rows too
    purge --delete                  preview, then type REMOVE
    purge --category failed --category pending --delete --yes

  The Transcripts page has the same under "Clean up" -> "Remove failed and
  pending rows...". It previews every class at once, itemises
  the counts, says how many are still retryable, then removes the rows and
  their audio in one go. Row classes:
  failed, pending, empty, excluded, deleted. A row with a usable transcript is
  never touched. Default classes exclude pending, because those clips have
  simply not been transcribed yet.

  Every removed row is appended to dataset/removed_rows.jsonl before the
  manifest is rewritten, with removed_at_utc and removed_reason, so a purge can
  be reviewed or reconstructed afterwards. Removal is refused if the row set
  changes between preview and confirmation, and blocked while a run is active.

  FIXING A WRONG LANGUAGE
  The Transcripts page has a "Language" box. When the transcript is
  correct but the language was auto-detected wrongly, pick the right one and
  press "Save language": asr_lang, asr_lang_norm, and lang_match are rewritten,
  the machine's guess is kept in asr_lang_original, asr_lang_prob is cleared
  because it described that guess, and lang_edited records the correction. The
  transcript text is never touched.

  For legacy orphan WAVs you want to keep:
    adopt --dry-run
    adopt
    retry --retry-pending

RESUMING
  metadata.jsonl is append-only during collection and readers use the latest
  row for each clip id: pending is superseded by the final ASR result. Clip
  numbering continues automatically. Add --resume to count audio already on
  disk towards --hours.

CAVEAT
  Respect each broadcaster's terms of use and your local copyright law.
"""


def cmd_guide(args) -> int:                                # noqa: ARG001
    print(GUIDE)
    print(f"\n{'-' * 72}\n{APP_CREDIT}\nRun `about` for the full disclaimer.")
    return 0


def cmd_about(args) -> int:                                # noqa: ARG001
    print(DISCLAIMER)
    return 0


# ==========================================================================
# desktop app (tkinter, bundled with Python -- no extra install)
#
#   Home           what is still missing, and where to start
#   Radio          choose stations and length, then watch them live
#   My voice       record the microphone or import files
#   Transcripts    listen, correct, approve, compare models
#   Dataset        what there is, how balanced it is, exports
#   Train a model  speech to text, or a voice of one's own
#   Stations, Models, API keys, Activity log, About and terms
# ==========================================================================
STATION_FIELDS = [
    ("id", "Station ID", "lowercase, no spaces (used as the folder name)"),
    ("name", "Display name", ""),
    ("url", "Stream URL", "direct audio, .m3u8/HLS, .aac, .mp3 ..."),
    ("language", "Language", "english / mandarin / cantonese / malay / ..."),
    ("region", "Region", "e.g. Southeast Asia"),
    ("country", "Country", ""),
    ("country_code", "Country code", "2 letters, e.g. SG"),
    ("city", "City", "optional"),
    ("category", "Category", "news / talk / music / mixed / business ..."),
    ("notes", "Notes", "optional"),
]

# Friendly labels mapped to the station metadata keys. "Type" is
# the UI name users expect; it is stored as "category" in dataset metadata.
PICK_GROUP_FIELDS = {
    "Language": "language",
    "Country": "country",
    "Region": "region",
    "Type / category": "category",
}


class CleanupScopeDialog:
    """Choose exactly which audio classes a confirmed cleanup may delete."""

    def __init__(self, parent):
        import tkinter as tk
        from tkinter import messagebox, ttk

        self.result = None
        self.top = tk.Toplevel(parent)
        self.top.title("Audit interrupted / untranscribed audio")
        self.top.transient(parent)
        self.top.resizable(False, False)
        frame = ttk.Frame(self.top, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame, justify="left", wraplength=620,
            text="First choose what to audit. The next screen shows an exact "
                 "count and asks again before anything is permanently deleted. "
                 "Cleanup is blocked while collection is active."
        ).pack(anchor="w", pady=(0, 10))
        self.vars = {}
        labels = {
            "orphan": "Orphan WAV: complete audio with no manifest row (default)",
            "partial": "Partial file: interrupted .wav.part write (default)",
            "pending": "Pending transcription (retryable; not selected by default)",
            "asr_error": "ASR error (retryable; not selected by default)",
            "empty": "Successful but empty transcript (not selected by default)",
            "excluded": "Excluded from the dataset by hand (not selected by "
                        "default)",
        }
        for category in CLEANUP_CATEGORIES:
            var = tk.BooleanVar(value=category in ("orphan", "partial"))
            self.vars[category] = var
            ttk.Checkbutton(frame, text=labels[category], variable=var).pack(
                anchor="w", pady=2)
        ttk.Label(
            frame, style="Warn.TLabel", justify="left", wraplength=620,
            text="Recommended: retry pending/ASR-error clips instead of deleting "
                 "them. Existing dataset files are never removed automatically."
        ).pack(anchor="w", pady=(10, 4))
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(10, 0))
        ttk.Button(buttons, text="Cancel", command=self.top.destroy).pack(
            side="right", padx=(6, 0))

        def choose():
            selected = [name for name, var in self.vars.items() if var.get()]
            if not selected:
                messagebox.showerror("Nothing selected", "Choose at least one class.",
                                     parent=self.top)
                return
            self.result = selected
            self.top.destroy()

        ttk.Button(buttons, text="Preview selected...", command=choose).pack(
            side="right")
        self.top.bind("<Escape>", lambda event: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)


class ApiKeyDialog:
    """Paste an API key, say which model it belongs to, optionally its quota."""

    def __init__(self, parent, profiles: list, preset_profile: str = None):
        import tkinter as tk
        from tkinter import messagebox, ttk

        self.result = None
        self._profiles = profiles
        self.top = tk.Toplevel(parent)
        self.top.title("Add an API key")
        self.top.transient(parent)
        self.top.resizable(False, False)
        frame = ttk.Frame(self.top, padding=14)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, justify="left", wraplength=560,
                  text="Paste the key and press Add. Nothing else is needed: "
                       "the key joins the model's list and is used "
                       "automatically, and if a provider rejects it the next "
                       "key takes over without waiting."
                  ).grid(row=0, column=0, columnspan=3, sticky="w",
                         pady=(0, 10))

        ttk.Label(frame, text="API key:").grid(row=1, column=0, sticky="e",
                                               padx=(0, 8), pady=3)
        self.key = tk.StringVar()
        entry = ttk.Entry(frame, textvariable=self.key, width=54, show="*")
        entry.grid(row=1, column=1, sticky="w", pady=3)
        self.show = tk.BooleanVar(value=False)
        ttk.Checkbutton(frame, text="show", variable=self.show,
                        command=lambda: entry.configure(
                            show="" if self.show.get() else "*")
                        ).grid(row=1, column=2, sticky="w", padx=(6, 0))
        entry.focus_set()

        ttk.Label(frame, text="For model:").grid(row=2, column=0, sticky="e",
                                                 padx=(0, 8), pady=3)
        labels = [p["label"] for p in profiles]
        self.profile = tk.StringVar()
        current = profile_by_ref(profiles, preset_profile or "")
        self.profile.set(current["label"] if current else
                         (labels[0] if labels else ""))
        ttk.Combobox(frame, textvariable=self.profile, width=51,
                     state="readonly", values=labels).grid(row=2, column=1,
                                                           sticky="w", pady=3)

        ttk.Label(frame, text="Name (optional):").grid(row=3, column=0,
                                                       sticky="e",
                                                       padx=(0, 8), pady=3)
        self.name = tk.StringVar()
        ttk.Entry(frame, textvariable=self.name, width=54).grid(
            row=3, column=1, sticky="w", pady=3)

        box = ttk.LabelFrame(frame, text="Allowance for this key (optional)",
                             padding=8)
        box.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=(10, 0))
        ttk.Label(box, justify="left", wraplength=540,
                  text="If you know what this key is allowed to spend, enter "
                       "it and the key retires itself once used up -- before a "
                       "request is wasted on it. Leave the amount at 0 for an "
                       "unmetered key."
                  ).grid(row=0, column=0, columnspan=4, sticky="w",
                         pady=(0, 6))
        ttk.Label(box, text="Amount:").grid(row=1, column=0, sticky="e",
                                            padx=(0, 6))
        self.limit = tk.StringVar(value="0")
        ttk.Entry(box, textvariable=self.limit, width=14).grid(row=1, column=1,
                                                               sticky="w")
        ttk.Label(box, text="counted in:").grid(row=1, column=2, sticky="e",
                                                padx=(10, 6))
        self.unit = tk.StringVar(value="minutes")
        unit_box = ttk.Combobox(box, textvariable=self.unit, width=14,
                                state="readonly", values=list(KEY_UNITS))
        unit_box.grid(row=1, column=3, sticky="w")
        self.unit_hint = tk.StringVar(value=KEY_UNIT_HELP["minutes"])
        ttk.Label(box, textvariable=self.unit_hint, style="Muted.TLabel"
                  ).grid(row=2, column=0, columnspan=4, sticky="w",
                         pady=(6, 0))
        unit_box.bind("<<ComboboxSelected>>", lambda e: self.unit_hint.set(
            KEY_UNIT_HELP.get(self.unit.get(), "")))

        buttons = ttk.Frame(frame)
        buttons.grid(row=5, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="Cancel",
                   command=self.top.destroy).pack(side="right", padx=(6, 0))

        def save():
            keys = _split_keys(self.key.get())
            if not keys:
                messagebox.showerror("No key", "Paste an API key first.",
                                     parent=self.top)
                return
            profile = next((p for p in profiles
                            if p["label"] == self.profile.get()), None)
            if not profile:
                messagebox.showerror("No model", "Choose a model.",
                                     parent=self.top)
                return
            try:
                limit = max(0.0, float(self.limit.get() or 0))
            except ValueError:
                messagebox.showerror("Not a number",
                                     "The amount must be a number, or 0 for "
                                     "an unmetered key.", parent=self.top)
                return
            self.result = {"keys": keys, "profile_id": profile["id"],
                           "name": self.name.get().strip(),
                           "limit": limit, "unit": self.unit.get()}
            self.top.destroy()

        ttk.Button(buttons, text="Add", command=save).pack(side="right")
        self.top.bind("<Return>", lambda e: save())
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)


class KeyAllowanceDialog:
    """Edit one key: its name, its allowance, and the key itself."""

    def __init__(self, parent, row: dict, allow_replace: bool = False):
        import tkinter as tk
        from tkinter import messagebox, ttk

        self.result = None
        self.top = tk.Toplevel(parent)
        self.top.title(f"Edit key {row['digest']}")
        self.top.transient(parent)
        self.top.resizable(False, False)
        frame = ttk.Frame(self.top, padding=14)
        frame.pack(fill="both", expand=True)

        used = row["used"]
        ttk.Label(frame, justify="left", wraplength=520,
                  text=f"Key {row['digest']} on '{row['profile_label']}', read "
                       f"from {row['source']}.\nUsed so far: {used:,.2f} "
                       f"{row['unit']} over {row['requests']} clip(s), "
                       f"{fmt_hms(row['seconds'])} of audio."
                  ).grid(row=0, column=0, columnspan=4, sticky="w",
                         pady=(0, 10))

        ttk.Label(frame, text="Name:").grid(row=1, column=0, sticky="e",
                                            padx=(0, 6), pady=3)
        self.name = tk.StringVar(value=row.get("name") or "")
        ttk.Entry(frame, textvariable=self.name, width=34).grid(
            row=1, column=1, columnspan=3, sticky="w", pady=3)

        ttk.Label(frame, text="Allowance:").grid(row=2, column=0, sticky="e",
                                                 padx=(0, 6), pady=3)
        self.limit = tk.StringVar(value=f"{row['limit']:g}")
        ttk.Entry(frame, textvariable=self.limit, width=14).grid(row=2,
                                                                 column=1,
                                                                 sticky="w")
        ttk.Label(frame, text="counted in:").grid(row=2, column=2, sticky="e",
                                                  padx=(10, 6))
        self.unit = tk.StringVar(value=row.get("unit", "minutes"))
        unit_box = ttk.Combobox(frame, textvariable=self.unit, width=14,
                                state="readonly", values=list(KEY_UNITS))
        unit_box.grid(row=2, column=3, sticky="w")
        self.hint = tk.StringVar(value=KEY_UNIT_HELP.get(
            row.get("unit", "minutes"), ""))
        ttk.Label(frame, textvariable=self.hint,
                  style="Muted.TLabel").grid(
            row=3, column=0, columnspan=4, sticky="w", pady=(6, 0))
        unit_box.bind("<<ComboboxSelected>>", lambda e: self.hint.set(
            KEY_UNIT_HELP.get(self.unit.get(), "")))
        ttk.Label(frame, style="Muted.TLabel", justify="left", wraplength=520,
                  text="0 means unmetered. Changing the unit re-reads the same "
                       "counters, so nothing is lost."
                  ).grid(row=4, column=0, columnspan=4, sticky="w",
                         pady=(6, 0))

        self.replacement = tk.StringVar()
        if allow_replace:
            swap = ttk.LabelFrame(frame, text="Replace this key", padding=8)
            swap.grid(row=5, column=0, columnspan=4, sticky="nsew",
                      pady=(10, 0))
            ttk.Label(swap, justify="left", wraplength=520,
                      text="Renewed or rotated the key at the provider? Paste "
                           "the new one and it takes this slot on the model, "
                           "keeping the name and allowance above. Its usage "
                           "starts at zero, because the provider's quota did "
                           "too. Leave empty to keep the current key."
                      ).grid(row=0, column=0, columnspan=3, sticky="w",
                             pady=(0, 6))
            entry = ttk.Entry(swap, textvariable=self.replacement, width=44,
                              show="*")
            entry.grid(row=1, column=0, sticky="w")
            show = tk.BooleanVar(value=False)
            ttk.Checkbutton(swap, text="show", variable=show,
                            command=lambda: entry.configure(
                                show="" if show.get() else "*")
                            ).grid(row=1, column=1, sticky="w", padx=(6, 0))
        else:
            ttk.Label(frame, style="Muted.TLabel", justify="left", wraplength=520,
                      text=f"This key comes from {row['source']}. Change its "
                           f"value by editing that environment variable."
                      ).grid(row=5, column=0, columnspan=4, sticky="w",
                             pady=(10, 0))

        buttons = ttk.Frame(frame)
        buttons.grid(row=6, column=0, columnspan=4, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="Cancel",
                   command=self.top.destroy).pack(side="right", padx=(6, 0))

        def save():
            try:
                limit = max(0.0, float(self.limit.get() or 0))
            except ValueError:
                messagebox.showerror("Not a number",
                                     "The allowance must be a number, or 0 "
                                     "for unmetered.", parent=self.top)
                return
            replacement = _split_keys(self.replacement.get())
            if len(replacement) > 1:
                messagebox.showerror("One key at a time",
                                     "Paste a single replacement key here. Use "
                                     "'Add key...' to add more keys.",
                                     parent=self.top)
                return
            self.result = {"limit": limit, "unit": self.unit.get(),
                           "name": self.name.get().strip(),
                           "replacement": replacement[0] if replacement else ""}
            self.top.destroy()

        ttk.Button(buttons, text="Save", command=save).pack(side="right")
        self.top.bind("<Return>", lambda e: save())
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)


class ProfileDialog:
    """Modal add/edit form for one speech-to-text profile."""

    def __init__(self, parent, title: str, initial: dict = None,
                 others: list = None):
        import tkinter as tk
        from tkinter import ttk

        self.result = None
        initial = initial or {}
        self._used_labels = {
            _profile_text(profile.get("label")).casefold()
            for profile in (others or []) if isinstance(profile, dict)
        }
        self.top = tk.Toplevel(parent)
        self.top.title(title)
        self.top.transient(parent)
        self.top.resizable(False, False)
        f = ttk.Frame(self.top, padding=12)
        f.grid(sticky="nsew")

        def row(i, label, hint=""):
            ttk.Label(f, text=label + ":").grid(row=i, column=0, sticky="e",
                                               pady=4, padx=(0, 8))
            if hint:
                ttk.Label(f, text=hint, style="Muted.TLabel",
                          wraplength=330).grid(row=i, column=2, sticky="w",
                                               padx=(10, 0))

        self.label = tk.StringVar(value=initial.get("label", ""))
        row(0, "Name")
        ttk.Entry(f, textvariable=self.label, width=52).grid(row=0, column=1,
                                                            sticky="w")

        self.kind = tk.StringVar(value=initial.get("kind", "openai"))
        row(1, "Protocol", "openai = /v1/audio/transcriptions with a Bearer "
                           "token; elevenlabs = /v1/speech-to-text with "
                           "xi-api-key; revolab = RevoLab /v1/stt; deepgram = "
                           "audio as the body with a Token key; inworld = "
                           "base64 JSON with a Basic key. OpenRouter and "
                           "Telnyx use 'openai'.")
        kc = ttk.Combobox(f, textvariable=self.kind, width=20, state="readonly",
                          values=["openai", "elevenlabs", "revolab",
                                  "deepgram", "inworld"])
        kc.grid(row=1, column=1, sticky="w")
        kc.bind("<<ComboboxSelected>>", lambda e: self._on_kind())

        self.endpoint = tk.StringVar(value=initial.get("endpoint", DEFAULT_API))
        row(2, "API endpoint", "full URL the audio file is posted to")
        ttk.Entry(f, textvariable=self.endpoint, width=52).grid(row=2, column=1,
                                                               sticky="w")

        self.model = tk.StringVar(value=initial.get("model", DEFAULT_MODEL))
        row(3, "Model ID", "")
        self.model_entry = ttk.Entry(f, textvariable=self.model, width=52)
        self.model_entry.grid(row=3, column=1, sticky="w")
        self.model_hint = tk.StringVar()
        ttk.Label(f, textvariable=self.model_hint, style="Muted.TLabel",
                  wraplength=330).grid(row=3, column=2, sticky="w", padx=(10, 0))

        # Keys live in a list, not a text field: adding a second key to a
        # model you already have is "type it, press Add", never "edit a masked
        # comma-separated blob" or "make a duplicate model".
        self.keys = _split_keys(initial.get("token")) + _split_keys(
            initial.get("tokens"))
        self.token = tk.StringVar()
        row(4, "Add an API key", "leave empty if the endpoint needs no auth. "
                                 "Paste a key and press Add; repeat for as "
                                 "many keys as you have. A key that is "
                                 "rejected or rate-limited is parked and the "
                                 "next one is used automatically")
        keyrow = ttk.Frame(f)
        keyrow.grid(row=4, column=1, sticky="w")
        self.token_entry = ttk.Entry(keyrow, textvariable=self.token, width=38,
                                     show="*")
        self.token_entry.pack(side="left")
        self.token_entry.bind("<Return>", lambda e: self._add_key())
        ttk.Button(keyrow, text="Add", width=6,
                   command=self._add_key).pack(side="left", padx=(4, 0))
        self.show_token = tk.BooleanVar(value=False)
        ttk.Checkbutton(keyrow, text="show", variable=self.show_token,
                        command=self._toggle_token).pack(side="left", padx=4)

        keybox = ttk.Frame(f)
        keybox.grid(row=5, column=1, sticky="nsew", pady=(4, 0))
        self.key_list = tk.Listbox(keybox, height=3, width=44,
                                   exportselection=False,
                                   font="TkFixedFont")
        self.key_list.pack(side="left", fill="both", expand=True)
        keybtns = ttk.Frame(keybox)
        keybtns.pack(side="left", fill="y", padx=(6, 0))
        ttk.Button(keybtns, text="Remove", width=9,
                   command=self._remove_key).grid(row=0, column=0, pady=1)
        ttk.Button(keybtns, text="Move up", width=9,
                   command=lambda: self._move_key(-1)).grid(row=1, column=0,
                                                            pady=1)
        ttk.Button(keybtns, text="Move down", width=9,
                   command=lambda: self._move_key(1)).grid(row=2, column=0,
                                                           pady=1)
        self.key_hint = tk.StringVar()
        ttk.Label(f, textvariable=self.key_hint, style="Muted.TLabel",
                  wraplength=330).grid(row=5, column=2, sticky="w",
                                       padx=(10, 0))

        self.token_env = tk.StringVar(value=initial.get("token_env", ""))
        row(6, "or environment variable(s)",
            "recommended: keys are read from these variables at run time and "
            "never stored. List several to rotate, e.g. "
            "'REVOLAB_API_KEY, REVOLAB_API_KEY2'")
        env_entry = ttk.Entry(f, textvariable=self.token_env, width=52)
        env_entry.grid(row=6, column=1, sticky="w")
        self.token_env.trace_add("write", lambda *a: self._refresh_keys())
        self._refresh_keys()

        self.notes = tk.StringVar(value=initial.get("notes", ""))
        row(7, "Notes")
        ttk.Entry(f, textvariable=self.notes, width=52).grid(row=7, column=1,
                                                            sticky="w")

        # ---- fallback gateways ----
        self._others = {p["label"]: p["id"] for p in (others or [])}
        self._other_ids = {p["id"]: p["label"] for p in (others or [])}
        fb = ttk.LabelFrame(f, text="If this gateway errors or is overloaded, "
                                    "try these next (in order)", padding=6)
        fb.grid(row=8, column=0, columnspan=3, sticky="nsew", pady=(12, 0))
        left = ttk.Frame(fb)
        left.pack(side="left", fill="both", expand=True)
        self.fb_list = tk.Listbox(left, height=4, exportselection=False)
        self.fb_list.pack(side="left", fill="both", expand=True)
        fs = ttk.Scrollbar(left, orient="vertical", command=self.fb_list.yview)
        self.fb_list.configure(yscrollcommand=fs.set)
        fs.pack(side="right", fill="y")
        for ref in (initial.get("fallbacks") or []):
            label = self._other_ids.get(str(ref))
            if label:
                self.fb_list.insert("end", label)

        right = ttk.Frame(fb)
        right.pack(side="left", fill="y", padx=(8, 0))
        self.fb_pick = tk.StringVar()
        self.fb_combo = ttk.Combobox(right, textvariable=self.fb_pick, width=26,
                                     state="readonly",
                                     values=sorted(self._others))
        self.fb_combo.grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Button(right, text="Add", width=10,
                   command=self._fb_add).grid(row=1, column=0, pady=2)
        ttk.Button(right, text="Remove", width=10,
                   command=self._fb_remove).grid(row=1, column=1, pady=2)
        ttk.Button(right, text="Move up", width=10,
                   command=lambda: self._fb_move(-1)).grid(row=2, column=0)
        ttk.Button(right, text="Move down", width=10,
                   command=lambda: self._fb_move(1)).grid(row=2, column=1)
        ttk.Label(right, style="Muted.TLabel", wraplength=230, justify="left",
                  text="Point these at other gateways serving the same or an "
                       "equivalent model. A gateway that keeps failing is "
                       "paused for a while, then tried again."
                  ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))

        btns = ttk.Frame(f)
        btns.grid(row=9, column=1, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Cancel", command=self.top.destroy).pack(
            side="right", padx=4)
        ttk.Button(btns, text="Save", command=self._save).pack(side="right")
        self.top.bind("<Return>", lambda e: self._save())
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self._on_kind()
        self.top.grab_set()
        parent.wait_window(self.top)

    def _toggle_token(self):
        self.token_entry.configure(show="" if self.show_token.get() else "*")
        self._refresh_keys()

    def _mask_key(self, key: str) -> str:
        if self.show_token.get():
            return key
        if len(key) <= 10:
            return "*" * len(key)
        return f"{key[:4]}{'*' * 8}{key[-4:]}"

    def _refresh_keys(self):
        """Repaint the key list and say how many keys will actually be used."""
        self.key_list.delete(0, "end")
        for index, key in enumerate(self.keys, 1):
            self.key_list.insert(
                "end", f"{index}. {self._mask_key(key)}  ({len(key)} chars)")
        env_names = _split_keys(self.token_env.get())
        env_count = sum(len(_split_keys(os.environ.get(name, "")))
                        for name in env_names)
        parts = []
        if self.keys:
            parts.append(f"{len(self.keys)} key(s) typed here")
        if env_names:
            parts.append(f"{env_count} found in "
                         f"${', $'.join(env_names)}")
        total = len(self.keys) + env_count
        if not parts:
            self.key_hint.set("no key configured")
        elif total > 1:
            self.key_hint.set(", ".join(parts)
                              + f"\ntried in this order, {total} in total")
        else:
            self.key_hint.set(", ".join(parts))

    def _add_key(self):
        from tkinter import messagebox
        added = 0
        for key in _split_keys(self.token.get()):
            if key in self.keys:
                continue
            self.keys.append(key)
            added += 1
        if not added and self.token.get().strip():
            messagebox.showinfo("Already there",
                                "That key is already in the list.",
                                parent=self.top)
        self.token.set("")
        self._refresh_keys()
        if added:
            self.key_list.selection_clear(0, "end")
            self.key_list.selection_set(len(self.keys) - 1)

    def _remove_key(self):
        selection = self.key_list.curselection()
        if not selection:
            return
        index = int(selection[0])
        if 0 <= index < len(self.keys):
            self.keys.pop(index)
        self._refresh_keys()

    def _move_key(self, delta: int):
        selection = self.key_list.curselection()
        if not selection:
            return
        i = int(selection[0])
        j = i + delta
        if not (0 <= i < len(self.keys) and 0 <= j < len(self.keys)):
            return
        self.keys[i], self.keys[j] = self.keys[j], self.keys[i]
        self._refresh_keys()
        self.key_list.selection_set(j)

    def _fb_add(self):
        label = self.fb_pick.get()
        if not label:
            return
        if label in self.fb_list.get(0, "end"):
            return
        self.fb_list.insert("end", label)

    def _fb_remove(self):
        for i in reversed(self.fb_list.curselection()):
            self.fb_list.delete(i)

    def _fb_move(self, delta: int):
        sel = self.fb_list.curselection()
        if not sel:
            return
        i = sel[0]
        j = i + delta
        if j < 0 or j >= self.fb_list.size():
            return
        text = self.fb_list.get(i)
        self.fb_list.delete(i)
        self.fb_list.insert(j, text)
        self.fb_list.selection_set(j)

    def _on_kind(self):
        kind = self.kind.get()
        if kind == "elevenlabs":
            self.model_hint.set("must be one of: "
                                + ", ".join(ELEVEN_STT_MODELS)
                                + ". The eleven_* voices are text-to-speech "
                                  "models and are not accepted here.")
            if not self.endpoint.get() or self.endpoint.get() in (
                    DEFAULT_API, REVOLAB_STT_URL):
                self.endpoint.set(ELEVEN_STT_URL)
            if self.model.get() not in ELEVEN_STT_MODELS:
                self.model.set("scribe_v1")
            if not self.token_env.get() and not self.keys:
                self.token_env.set("ELEVENLABS_API_KEY")
        elif kind == "revolab":
            self.model_hint.set("must be one of: "
                                + ", ".join(REVOLAB_STT_MODELS)
                                + ". aisyah-1.0-pro is the accuracy-first "
                                  "model; aisyah-1.0-flash is the faster one.")
            current = self.endpoint.get()
            if not current or current in (DEFAULT_API, ELEVEN_STT_URL):
                self.endpoint.set(REVOLAB_STT_URL)
            else:
                # a docs link pasted here answers POSTs with HTTP 405
                self.endpoint.set(revolab_api_endpoint(current))
            if self.model.get() not in REVOLAB_STT_MODELS:
                self.model.set(REVOLAB_DEFAULT_MODEL)
            if not self.token_env.get() and not self.keys:
                self.token_env.set(REVOLAB_KEY_ENV)
        elif kind in PROTOCOL_DEFAULTS:
            default_url, default_model, default_env = PROTOCOL_DEFAULTS[kind]
            self.model_hint.set(
                "any Deepgram model id, e.g. nova-3 or nova-2"
                if kind == "deepgram" else
                "Inworld model id, e.g. inworld/inworld-stt-1")
            if not self.endpoint.get() or self.endpoint.get() in _NATIVE_STT_URLS:
                self.endpoint.set(default_url)
            if kind == "inworld" and not self.model.get().startswith("inworld/"):
                self.model.set(default_model)
            elif kind == "deepgram" and self.model.get() in (
                    "", DEFAULT_MODEL, INWORLD_DEFAULT_MODEL):
                self.model.set(default_model)
            if not self.token_env.get() and not self.keys:
                self.token_env.set(default_env)
        else:
            self.model_hint.set("whatever the server expects, e.g. qwen3-asr, "
                                "whisper-1, or openai/whisper-large-v3 for "
                                "OpenRouter and Telnyx")
            if self.endpoint.get() in _NATIVE_STT_URLS:
                self.endpoint.set(DEFAULT_API)

    def _save(self):
        from tkinter import messagebox
        endpoint = self.endpoint.get().strip()
        if not endpoint.startswith(("http://", "https://")):
            messagebox.showerror("Bad endpoint",
                                 "The endpoint must start with http:// or "
                                 "https://", parent=self.top)
            return
        kind = self.kind.get()
        model = self.model.get().strip()
        if kind == "elevenlabs" and model not in ELEVEN_STT_MODELS:
            messagebox.showerror(
                "Not a speech-to-text model",
                f"'{model}' is not an ElevenLabs speech-to-text model.\n\n"
                f"Valid: {', '.join(ELEVEN_STT_MODELS)}", parent=self.top)
            return
        if kind == "openai" and (is_revolab_url(endpoint)
                                 or model in REVOLAB_STT_MODELS):
            if not messagebox.askyesno(
                    "Use the RevoLab protocol?",
                    "This looks like RevoLab Aisyah, which needs protocol "
                    "'revolab' (native /v1/stt).\n\nSwitch the protocol and "
                    "endpoint for me?", parent=self.top):
                return
            kind = "revolab"
            self.kind.set(kind)
        if kind == "revolab":
            if model not in REVOLAB_STT_MODELS:
                messagebox.showerror(
                    "Not a speech-to-text model",
                    f"'{model}' is not a RevoLab speech-to-text model.\n\n"
                    f"Valid: {', '.join(REVOLAB_STT_MODELS)}", parent=self.top)
                return
            fixed = revolab_api_endpoint(endpoint)
            if fixed != endpoint:
                messagebox.showwarning(
                    "Endpoint corrected",
                    f"'{endpoint}' is not the RevoLab speech-to-text API "
                    f"(a documentation URL answers with HTTP 405).\n\n"
                    f"Using {fixed} instead.", parent=self.top)
                endpoint = fixed
                self.endpoint.set(endpoint)
        label = self.label.get().strip() or model or endpoint
        if label.casefold() in self._used_labels:
            messagebox.showerror(
                "Duplicate model name",
                f"Another speech-to-text profile is already named '{label}'.",
                parent=self.top)
            return
        # a key still sitting in the entry box counts as added
        keys = list(self.keys)
        for pending in _split_keys(self.token.get()):
            if pending not in keys:
                keys.append(pending)
        self.result = {
            "id": slugify(label, "stt"),
            "label": label,
            "kind": kind,
            "endpoint": endpoint,
            "token": keys[0] if keys else "",
            "tokens": keys[1:],
            "model": model,
            "token_env": self.token_env.get().strip(),
            "fallbacks": [self._others[name]
                          for name in self.fb_list.get(0, "end")
                          if name in self._others],
            "notes": self.notes.get().strip(),
        }
        self.top.destroy()


class StationDialog:
    """Modal add/edit form for one station."""

    def __init__(self, parent, title: str, initial: dict = None):
        import tkinter as tk
        from tkinter import ttk

        self.result = None
        self.top = tk.Toplevel(parent)
        self.top.title(title)
        self.top.transient(parent)
        self.top.resizable(False, False)
        self.vars = {}
        initial = initial or {}

        frame = ttk.Frame(self.top, padding=12)
        frame.grid(row=0, column=0, sticky="nsew")
        for i, (key, label, hint) in enumerate(STATION_FIELDS):
            ttk.Label(frame, text=label + ":").grid(row=i, column=0,
                                                    sticky="e", pady=3, padx=(0, 8))
            var = tk.StringVar(value=str(initial.get(key, "") or ""))
            self.vars[key] = var
            width = 68 if key == "url" else 40
            ttk.Entry(frame, textvariable=var, width=width).grid(
                row=i, column=1, sticky="w", pady=3)
            if hint:
                ttk.Label(frame, text=hint,
                          style="Muted.TLabel").grid(
                    row=i, column=2, sticky="w", padx=(8, 0))

        row = len(STATION_FIELDS)
        self.enabled = tk.BooleanVar(value=bool(initial.get("enabled", True)))
        ttk.Checkbutton(frame, text="Enabled (include in collection runs)",
                        variable=self.enabled).grid(row=row, column=1,
                                                    sticky="w", pady=(8, 4))
        btns = ttk.Frame(frame)
        btns.grid(row=row + 1, column=1, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Cancel", command=self.top.destroy).pack(
            side="right", padx=4)
        ttk.Button(btns, text="Save", command=self._save).pack(side="right")

        self.top.bind("<Return>", lambda e: self._save())
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)

    def _save(self):
        from tkinter import messagebox
        data = {k: v.get().strip() for k, v in self.vars.items()}
        if not data["url"]:
            messagebox.showerror("Missing URL", "A stream URL is required.",
                                 parent=self.top)
            return
        if not data["id"]:
            data["id"] = slugify(data["name"] or data["url"], "station")
        data["id"] = slugify(data["id"], "station")
        lang = (data["language"] or "unknown").lower()
        data["language"] = lang
        data["expected_langs"] = LANG_EXPECT.get(lang, [norm_lang(lang) or lang[:2]])
        data["country_code"] = data["country_code"].upper()[:2]
        data["category"] = (data["category"] or "unknown").lower()
        data["region"] = data["region"] or "unknown"
        data["country"] = data["country"] or "unknown"
        data["enabled"] = bool(self.enabled.get())
        self.result = data
        self.top.destroy()


class DiscoverDialog:
    """Pick languages and countries from lists - no typing required."""

    def __init__(self, parent, extra_languages=None):
        import tkinter as tk
        from tkinter import ttk

        self.result = None
        self.top = tk.Toplevel(parent)
        self.top.title("Find stations (radio-browser.info)")
        self.top.transient(parent)
        self.top.minsize(760, 470)
        outer = ttk.Frame(self.top, padding=12)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="Choose any combination. Each selection is one "
                              "search; results are tested before being added.",
                  style="Muted.TLabel").pack(anchor="w", pady=(0, 8))

        lists = ttk.Frame(outer)
        lists.pack(fill="both", expand=True)

        # ---- languages ----
        lang_box = ttk.LabelFrame(lists, text="Languages", padding=6)
        lang_box.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self.lang_list = tk.Listbox(lang_box, selectmode="extended",
                                    exportselection=False, height=14, width=22)
        names = sorted(set(LANG_PROFILES) | set(extra_languages or []))
        for name in names:
            self.lang_list.insert("end", name)
        self.lang_list.pack(side="left", fill="both", expand=True)
        ls = ttk.Scrollbar(lang_box, orient="vertical",
                           command=self.lang_list.yview)
        self.lang_list.configure(yscrollcommand=ls.set)
        ls.pack(side="right", fill="y")

        # ---- regions filter the country list ----
        reg_box = ttk.LabelFrame(lists, text="Region (filters countries)",
                                 padding=6)
        reg_box.grid(row=0, column=1, sticky="nsew", padx=(0, 8))
        self.by_region = countries_by_region()
        self.region_list = tk.Listbox(reg_box, selectmode="extended",
                                      exportselection=False, height=14,
                                      width=20)
        self.region_list.insert("end", "(all regions)")
        for region in self.by_region:
            self.region_list.insert("end", region)
        self.region_list.selection_set(0)
        self.region_list.bind("<<ListboxSelect>>",
                              lambda e: self._fill_countries())
        self.region_list.pack(side="left", fill="both", expand=True)
        rs = ttk.Scrollbar(reg_box, orient="vertical",
                           command=self.region_list.yview)
        self.region_list.configure(yscrollcommand=rs.set)
        rs.pack(side="right", fill="y")

        # ---- countries ----
        cty_box = ttk.LabelFrame(lists, text="Countries", padding=6)
        cty_box.grid(row=0, column=2, sticky="nsew")
        self.country_list = tk.Listbox(cty_box, selectmode="extended",
                                       exportselection=False, height=14,
                                       width=30)
        self.country_list.pack(side="left", fill="both", expand=True)
        cs = ttk.Scrollbar(cty_box, orient="vertical",
                           command=self.country_list.yview)
        self.country_list.configure(yscrollcommand=cs.set)
        cs.pack(side="right", fill="y")
        lists.columnconfigure(0, weight=1)
        lists.columnconfigure(1, weight=1)
        lists.columnconfigure(2, weight=2)
        lists.rowconfigure(0, weight=1)
        self._country_codes = []
        self._fill_countries()

        ttk.Label(outer, style="Muted.TLabel",
                  text="Ctrl+click for several, Shift+click for a range. "
                       "Leave a list empty to ignore it.").pack(anchor="w",
                                                                pady=(6, 0))

        opts = ttk.Frame(outer)
        opts.pack(fill="x", pady=(8, 0))
        ttk.Label(opts, text="Keep up to").pack(side="left")
        self.per = tk.StringVar(value="5")
        ttk.Spinbox(opts, from_=1, to=50, width=5,
                    textvariable=self.per).pack(side="left", padx=4)
        ttk.Label(opts, text="stations per selection").pack(side="left",
                                                            padx=(0, 16))
        self.speech = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="speech stations only",
                        variable=self.speech).pack(side="left")
        self.verify = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="confirm the language with the ASR model "
                                   "(slower)",
                        variable=self.verify).pack(side="left", padx=(12, 0))

        mode = ttk.Frame(outer)
        mode.pack(fill="x", pady=(6, 0))
        self.combine = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            mode, variable=self.combine, command=self._update_mode_hint,
            text="match language AND country together").pack(side="left")
        self.mode_hint = tk.StringVar()
        ttk.Label(mode, textvariable=self.mode_hint,
                  style="Muted.TLabel").pack(side="left", padx=(10, 0))
        self._update_mode_hint()

        btns = ttk.Frame(outer)
        btns.pack(fill="x", pady=(12, 0))
        self.warn = tk.StringVar()
        ttk.Label(btns, textvariable=self.warn,
                  style="Warn.TLabel").pack(side="left")
        ttk.Button(btns, text="Cancel", command=self.top.destroy).pack(
            side="right", padx=4)
        ttk.Button(btns, text="Search", command=self._go).pack(side="right")
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)

    def _update_mode_hint(self):
        if self.combine.get():
            self.mode_hint.set("e.g. Tamil + Malaysia finds Tamil stations "
                               "in Malaysia")
        else:
            self.mode_hint.set("e.g. Tamil + Malaysia finds every Tamil "
                               "station and every Malaysian station")

    def _fill_countries(self):
        chosen = [self.region_list.get(i)
                  for i in self.region_list.curselection()]
        if not chosen or "(all regions)" in chosen:
            regions = list(self.by_region)
        else:
            regions = chosen
        self.country_list.delete(0, "end")
        self._country_codes = []
        for region in regions:
            for name, cc in self.by_region.get(region, []):
                self.country_list.insert("end", f"{name}  ({cc})")
                self._country_codes.append(cc)

    def _go(self):
        langs = [self.lang_list.get(i) for i in self.lang_list.curselection()]
        codes = [self._country_codes[i]
                 for i in self.country_list.curselection()]
        if not langs and not codes:
            self.warn.set("pick at least one language or country")
            return
        try:
            per = max(1, int(self.per.get()))
        except ValueError:
            per = 5
        self.result = {
            "languages": langs,
            "countrycodes": codes,
            "per_query": per,
            "speech_only": bool(self.speech.get()),
            "verify_asr": bool(self.verify.get()),
            "combine": bool(self.combine.get()) and bool(langs) and bool(codes),
        }
        self.top.destroy()


# --------------------------------------------------------------------------
# look and feel, shared by the window and every dialog
# --------------------------------------------------------------------------
THEMES = {
    "dark": {
        "page": "#0e1115", "bg": "#171b21", "side": "#12151a",
        "soft": "#1d232b", "hover": "#262d36", "border": "#2b323b",
        "line": "#3d4651", "text": "#e8ecf0", "muted": "#9ba6b2",
        "faint": "#6d7884", "accent": "#34c3a3", "accent_hover": "#4dd3b5",
        "on_accent": "#05241d", "accent_soft": "#15332d",
        "accent_ink": "#5fd6bb", "record": "#cf3d36",
        "record_hover": "#dd544d", "ok": "#4cc38a", "warn": "#e5ac45",
        "row_bad": "#3b2023", "row_good": "#17332a", "row_busy": "#392f1a",
        "row_info": "#1b2d3f", "select": "#1f4a42",
        # what a clip's state looks like in charts and lists
        "approved": "#35b86a", "ready": "#4f93e6", "check": "#c48a1a",
        "empty": "#7f8b97", "failed": "#ee5f6c", "excluded": "#4a545f",
    },
    "light": {
        "page": "#f3f5f7", "bg": "#ffffff", "side": "#ffffff",
        "soft": "#f4f6f8", "hover": "#e8ecef", "border": "#dfe4e9",
        "line": "#c3ccd5", "text": "#1b1f24", "muted": "#5a6673",
        "faint": "#7d8894", "accent": "#0f766e", "accent_hover": "#0b5a54",
        "on_accent": "#ffffff", "accent_soft": "#dff1ee",
        "accent_ink": "#0b5a54", "record": "#c22f28",
        "record_hover": "#9c231d", "ok": "#1a7f4b", "warn": "#9a5b00",
        "row_bad": "#fde8e7", "row_good": "#e6f5ec", "row_busy": "#fff5d9",
        "row_info": "#e4f1fb", "select": "#cfe9e5",
        "approved": "#1a9e4b", "ready": "#3a7fc8", "check": "#e8a013",
        "empty": "#9aa4af", "failed": "#d23c3c", "excluded": "#cdd4db",
    },
}
UI = dict(THEMES["dark"])                  # the colours in use


def sharp_on_windows() -> None:
    """Draw at the real resolution instead of a blurry stretched one."""
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
            # a taskbar button of its own, not one shared with Python
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "dkly.RaDUO")
        except (AttributeError, OSError):
            pass


# the states a clip can be in; each has a colour of the same name in THEMES
STATES = {
    "approved": "Approved", "ready": "Transcribed", "check": "Needs checking",
    "empty": "No speech", "excluded": "Excluded", "failed": "Failed or waiting",
}


def clip_state(row: dict) -> str:
    """Which of STATES a dataset row is in."""
    if row.get("status") != "ok":
        return "failed"
    if row.get("keep") is False and row.get("text"):
        return "excluded"
    if row.get("reviewed"):
        return "approved" if row.get("text") else "empty"
    if not row.get("text"):
        return "empty"
    return "check" if needs_check(row) else "ready"


def picture(root, wide: int, high: int, shapes: list, grid: float = 24):
    """Draw simple shapes into a smooth, transparent image.

    Tk cannot draw smooth lines itself and image files would only be sharp at
    one screen scale. Coordinates run from 0 to `grid` over the height.
    Shapes: ("line", colour, width, points), ("disc", colour, x, y, radius),
    ("ring", colour, width, x, y, radius) and
    ("box", colour, width or 0 to fill, x0, y0, x1, y1, radius).
    """
    import struct
    import tkinter as tk
    import zlib

    unit = grid / high

    def distance(shape, x, y):
        kind = shape[0]
        if kind == "disc":
            return math.hypot(x - shape[2], y - shape[3]) - shape[4]
        if kind == "ring":
            return abs(math.hypot(x - shape[3], y - shape[4]) - shape[5]) \
                - shape[2] / 2
        if kind == "box":
            _, _, width, x0, y0, x1, y1, r = shape
            dx = abs(x - (x0 + x1) / 2) - (x1 - x0) / 2 + r
            dy = abs(y - (y0 + y1) / 2) - (y1 - y0) / 2 + r
            d = (math.hypot(max(dx, 0), max(dy, 0)) + min(max(dx, dy), 0) - r)
            return abs(d) - width / 2 if width else d
        best = 1e9
        for (ax, ay), (bx, by) in zip(shape[3], shape[3][1:]):
            vx, vy = bx - ax, by - ay
            t = ((x - ax) * vx + (y - ay) * vy) / ((vx * vx + vy * vy) or 1)
            t = min(1, max(0, t))
            best = min(best, math.hypot(x - ax - t * vx, y - ay - t * vy))
        return best - shape[2] / 2

    inks = [tuple(int(s[1][i:i + 2], 16) for i in (1, 3, 5)) for s in shapes]
    lines = bytearray()
    for py in range(high):
        lines.append(0)
        for px in range(wide):
            x, y = (px + .5) * unit, (py + .5) * unit
            red = green = blue = alpha = 0.0
            for shape, ink in zip(shapes, inks):
                a = min(1.0, max(0.0, .5 - distance(shape, x, y) / unit))
                if a:
                    red, green, blue = (a * c + (1 - a) * old for c, old
                                        in zip(ink, (red, green, blue)))
                    alpha = a + (1 - a) * alpha
            lines += bytes(round(c / alpha) if alpha else 0
                           for c in (red, green, blue))
            lines.append(round(alpha * 255))

    def chunk(name, data):
        return (struct.pack(">I", len(data)) + name + data
                + struct.pack(">I", zlib.crc32(name + data)))

    png = (b"\x89PNG\r\n\x1a\n"
           + chunk(b"IHDR", struct.pack(">IIBBBBB", wide, high, 8, 6, 0, 0, 0))
           + chunk(b"IDAT", zlib.compress(bytes(lines)))
           + chunk(b"IEND", b""))
    return tk.PhotoImage(master=root, data=base64.b64encode(png))


def _arc(x, y, radius, start, end):
    """Points on a circle, in degrees clockwise from three o'clock."""
    return [(x + radius * math.cos(math.radians(a)),
             y + radius * math.sin(math.radians(a)))
            for a in (start + (end - start) * i / 10 for i in range(11))]


# sidebar icons on a 24 x 24 grid: polylines, plus ("disc" | "ring" | "box", ...)
ICONS = {
    "home": [[(3.5, 11.5), (12, 4), (20.5, 11.5)],
             [(6, 10), (6, 20), (18, 20), (18, 10)]],
    "radio": [("disc", 12, 12, 2.2), _arc(12, 12, 5.8, 130, 230),
              _arc(12, 12, 5.8, -50, 50), _arc(12, 12, 9.6, 130, 230),
              _arc(12, 12, 9.6, -50, 50)],
    "voice": [("box", 9, 3, 15, 14, 3), _arc(12, 11, 6.6, 0, 180),
              [(12, 17.6), (12, 21)]],
    "transcripts": [("box", 5, 3, 19, 21, 2), [(8.5, 8), (15.5, 8)],
                    [(8.5, 12), (15.5, 12)], [(8.5, 16), (12.5, 16)]],
    "dataset": [("box", 3.5, 4, 20.5, 20, 2), [(3.5, 9.5), (20.5, 9.5)],
                [(3.5, 14.8), (20.5, 14.8)], [(9.5, 9.5), (9.5, 20)]],
    "train": [[(5, 12), (12, 5.5), (19, 12), (12, 18.5), (5, 12), (19, 12)],
              ("disc", 5, 12, 2.4), ("disc", 12, 5.5, 2.4),
              ("disc", 19, 12, 2.4), ("disc", 12, 18.5, 2.4)],
    "stations": [("disc", 12, 8, 1.9), [(12, 9), (8, 21)], [(12, 9), (16, 21)],
                 [(9.4, 17), (14.6, 17)], _arc(12, 8, 5.4, 140, 220),
                 _arc(12, 8, 5.4, -40, 40)],
    "models": [[(12, 3.5), (20.5, 8), (12, 12.5), (3.5, 8), (12, 3.5)],
               [(3.5, 12.3), (12, 16.8), (20.5, 12.3)],
               [(3.5, 16.4), (12, 20.9), (20.5, 16.4)]],
    "keys": [("ring", 7.5, 12, 4), [(11.5, 12), (21, 12), (21, 15.5)],
             [(17, 12), (17, 15)]],
    "log": [[(2.5, 12), (7, 12), (10, 4.5), (14, 19.5), (17, 12), (21.5, 12)]],
    "about": [("ring", 12, 12, 9), [(12, 11), (12, 16.5)],
              ("disc", 12, 7.6, 1.2)],
    "light": [("ring", 12, 12, 4)] + [
        [(12 + 7 * math.cos(a), 12 + 7 * math.sin(a)),
         (12 + 9.6 * math.cos(a), 12 + 9.6 * math.sin(a))]
        for a in (math.pi * n / 4 for n in range(8))],
    "dark": [_arc(12, 12, 8.6, 20, 250) + _arc(16.5, 8, 7, 205, 55)
             + _arc(12, 12, 8.6, 20, 21)],
    "clock": [("ring", 12, 12, 8.8), [(12, 7), (12, 12), (15.5, 14)]],
    "tick": [("ring", 12, 12, 8.8), [(8, 12.4), (11, 15.2), (16, 9.4)]],
    "alert": [[(12, 3.8), (21.2, 20), (2.8, 20), (12, 3.8)],
              [(12, 9.8), (12, 14.4)], ("disc", 12, 17, 1.1)],
}


def icon(root, name: str, size: int, colour: str, gap: int = 0):
    """One of ICONS; `gap` leaves room before the text that follows."""
    shapes = []
    for part in ICONS[name]:
        if isinstance(part, list):
            shapes.append(("line", colour, 1.7, part))
        elif part[0] == "disc":
            shapes.append(("disc", colour) + part[1:])
        else:
            shapes.append((part[0], colour, 1.7) + part[1:])
    return picture(root, size + gap, size, shapes)


class Chart:
    """A small bar chart that explains itself when the mouse is over a bar."""

    def __init__(self, parent, look: Look, height: int):
        import tkinter as tk
        import tkinter.font as tkfont

        self.look, self.paint, self.spots = look, None, []
        self.canvas = tk.Canvas(parent, height=look.px(height), width=10,
                                highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.font = tkfont.Font(root=look.root, font=look.font(-1))
        self.canvas.bind("<Configure>", lambda e: self.redraw())
        self.canvas.bind("<Motion>", self._hover)
        self.canvas.bind("<Leave>", lambda e: self.canvas.delete("tip"))
        look.paint(lambda: (self.canvas.configure(background=UI["bg"]),
                            self.redraw()))

    def show(self, paint) -> None:
        self.paint = paint
        self.redraw()

    def redraw(self) -> None:
        self.canvas.delete("all")
        self.spots = []
        wide, high = self.canvas.winfo_width(), self.canvas.winfo_height()
        if self.paint and wide > 40:
            self.paint(wide, high)

    def text(self, x, y, text, anchor="w", colour="text", room=0):
        """Text that is shortened when it does not fit into `room` pixels."""
        text = str(text)
        if room and self.font.measure(text) > room:
            while text and self.font.measure(text + "\u2026") > room:
                text = text[:-1]
            text = text.rstrip() + "\u2026"
        self.canvas.create_text(x, y, text=text, anchor=anchor, font=self.font,
                                fill=UI[colour])

    def bar(self, x0, y0, x1, y1, colour, tip, area=None):
        self.canvas.create_rectangle(x0, y0, x1, y1, fill=colour, width=0)
        self.spots.append((area or (x0, y0, x1, y1), tip))

    def _hover(self, event) -> None:
        self.canvas.delete("tip")
        tip = next((t for (x0, y0, x1, y1), t in self.spots
                    if x0 <= event.x <= x1 and y0 <= event.y <= y1), None)
        if not tip:
            return
        pad, px = self.look.px(7), self.look.px
        item = self.canvas.create_text(0, 0, text=tip, anchor="nw",
                                       font=self.font, fill=UI["bg"],
                                       tags="tip")
        _, _, w, h = self.canvas.bbox(item)
        x = min(event.x + px(12), self.canvas.winfo_width() - w - 2 * pad)
        y = event.y - h - 2 * pad - px(4)
        if y < 0:
            y = min(event.y + px(16),
                    self.canvas.winfo_height() - h - 2 * pad)
        x, y = max(0, x), max(0, y)
        self.canvas.coords(item, x + pad, y + pad)
        box = self.canvas.create_rectangle(x, y, x + w + 2 * pad,
                                           y + h + 2 * pad, fill=UI["text"],
                                           width=0, tags="tip")
        self.canvas.tag_lower(box, item)

    def ranking(self, items: list, even: float = 0, fit=False) -> None:
        """Horizontal bars. items: (name, value, value as text, tip).

        `even` draws a reference line, `fit` makes the chart just high enough.
        """
        if fit:
            self.canvas.configure(height=self.look.px(
                27 * max(1, len(items)) + (20 if even else 0)))

        def paint(wide, high):
            px = self.look.px
            if not items:
                self.text(0, high / 2, "Nothing recorded yet", colour="muted")
                return
            top = max(max(i[1] for i in items), even) or 1
            names = min(px(130), max(self.font.measure(i[0]) for i in items)
                        + px(10))
            values = max(self.font.measure(i[2]) for i in items) + px(8)
            room = max(px(30), wide - names - values)
            foot = px(18) if even else 0
            step = min(px(27), (high - foot) / len(items))
            thick = min(px(16), step * .62)
            for n, (name, value, said, tip) in enumerate(items):
                y = step * n + step / 2
                self.text(names - px(8), y, name, "e", room=names - px(8))
                end = names + max(2, room * value / top)
                self.bar(names, y - thick / 2, end, y + thick / 2,
                         UI["accent"], tip, (0, y - step / 2, wide,
                                             y + step / 2))
                self.text(end + px(6), y, said)
            bottom = step * len(items)
            self.canvas.create_line(names, 0, names, bottom, fill=UI["border"])
            if even:
                x = names + room * even / top
                self.canvas.create_line(x, 0, x, bottom, fill=UI["muted"],
                                        dash=(6, 4), width=1.5)
                label = f"even share, {fmt_time(even)}"
                half = self.font.measure(label) / 2
                self.text(min(max(x, half), wide - half), bottom + px(9),
                          label, "center", "muted")
        self.show(paint)

    def days(self, items: list) -> None:
        """Columns over time. items: (day, seconds, tip)."""
        def paint(wide, high):
            px = self.look.px
            top = max((i[1] for i in items), default=0)
            if not top:
                self.text(0, high / 2, "Nothing recorded in this period",
                          colour="muted")
                return
            foot, head = px(20), px(18)
            floor = high - foot
            step = wide / len(items)
            thick = min(px(22), step - 2)
            best = max(range(len(items)), key=lambda n: items[n][1])
            self.canvas.create_line(0, floor, wide, floor, fill=UI["border"])
            for n, (day, value, tip) in enumerate(items):
                x = step * n + step / 2
                if value:
                    tall = max(2, (floor - head) * value / top)
                    self.bar(x - thick / 2, floor - tall, x + thick / 2, floor,
                             UI["accent"], tip, (x - step / 2, 0, x + step / 2,
                                                 high))
                if n == best:
                    said = fmt_time(value)
                    half = self.font.measure(said) / 2
                    self.text(min(max(x, half), wide - half),
                              floor - tall - px(9), said, "center")
            self.text(0, high - px(8), items[0][0], colour="muted")
            self.text(wide, high - px(8), items[-1][0], "e", "muted")
        self.show(paint)

    def parts(self, items: list) -> None:
        """One bar divided into states. items: (state, count)."""
        def paint(wide, high):
            px = self.look.px
            total = sum(i[1] for i in items)
            if not total:
                self.text(0, high / 2, "Nothing recorded yet", colour="muted")
                return
            x, thick = 0.0, px(16)
            shown = [i for i in items if i[1]]
            free = wide - 2 * (len(shown) - 1)
            for state, count in shown:
                w = max(px(3), free * count / total)
                self.bar(x, 0, min(wide, x + w), thick, UI[state],
                         f"{STATES[state]}: {count:,} clips, "
                         f"{count / total:.0%}")
                x += w + 2
            y = thick + px(20)
            for state, count in items:
                self.canvas.create_rectangle(0, y - px(5), px(10), y + px(5),
                                             fill=UI[state], width=0)
                self.text(px(18), y, STATES[state])
                self.text(wide, y, f"{count:,}", "e")
                y += px(21)
        self.show(paint)


class Look:
    """Fonts, colours and sizes, the same on Windows, macOS and Linux."""

    def __init__(self, root):
        import tkinter.font as tkfont

        self.root = root
        self.scale = max(1.0, root.winfo_fpixels("1i") / 96)
        have = {name.lower(): name for name in tkfont.families(root)}

        def first(*names):
            return next((have[n.lower()] for n in names if n.lower() in have),
                        "TkDefaultFont")

        self.family = first("Segoe UI", "SF Pro Text", "Helvetica Neue",
                            "Inter", "Noto Sans", "Ubuntu", "Cantarell",
                            "DejaVu Sans", "Arial")
        self.mono = first("Cascadia Mono", "Consolas", "Menlo",
                          "DejaVu Sans Mono", "Liberation Mono", "Courier New")
        self.size = 13 if sys.platform == "darwin" else 10
        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont",
                     "TkHeadingFont", "TkCaptionFont", "TkTooltipFont"):
            tkfont.nametofont(name, root).configure(family=self.family,
                                                    size=self.size,
                                                    weight="normal")
        tkfont.nametofont("TkFixedFont", root).configure(family=self.mono,
                                                         size=self.size - 1)
        self.line = tkfont.nametofont("TkDefaultFont",
                                      root).metrics("linespace")
        self.painters = []
        self.marks = 0
        self.theme("dark")

    def paint(self, painter) -> None:
        """Run a function that sets colours, now and after every change."""
        self.painters.append(painter)
        painter()

    def theme(self, name: str) -> None:
        """Switch every colour in the open window."""
        from tkinter import ttk

        UI.update(THEMES[name])
        self.name = name
        self._styles(ttk.Style(self.root), self.line)
        for painter in self.painters:
            painter()
        self.title_bar()

    def title_bar(self) -> None:
        """Windows draws the title bar; ask it to match."""
        if sys.platform.startswith("win"):
            try:
                import ctypes
                self.root.update_idletasks()
                on = ctypes.c_int(self.name == "dark")
                ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    ctypes.windll.user32.GetParent(self.root.winfo_id()), 20,
                    ctypes.byref(on), ctypes.sizeof(on))
            except (AttributeError, OSError):
                pass

    def px(self, n: float) -> int:
        return round(n * self.scale)

    def font(self, bigger: int = 0, weight: str = "normal", mono=False):
        return (self.mono if mono else self.family, self.size + bigger, weight)

    def _styles(self, st, line: int) -> None:
        c, px = UI, self.px
        st.theme_use("clam")
        self.root.configure(background=c["page"])
        for option, colour in (
                ("*Toplevel.background", "bg"), ("*Text.background", "bg"),
                ("*Text.foreground", "text"),
                ("*Text.insertBackground", "text"),
                ("*Listbox.background", "bg"), ("*Listbox.foreground", "text"),
                ("*Listbox.selectBackground", "accent"),
                ("*Listbox.selectForeground", "on_accent"),
                ("*Listbox.highlightBackground", "line"),
                ("*TCombobox*Listbox.background", "bg"),
                ("*TCombobox*Listbox.foreground", "text"),
                ("*TCombobox*Listbox.selectBackground", "accent"),
                ("*TCombobox*Listbox.selectForeground", "on_accent"),
                ("*Menu.background", "bg"), ("*Menu.foreground", "text"),
                ("*Menu.activeBackground", "accent"),
                ("*Menu.activeForeground", "on_accent"),
                ("*Menu.selectColor", "accent")):
            self.root.option_add(option, c[colour])
        self.root.option_add("*TCombobox*Listbox.font", "TkDefaultFont")
        self.root.option_add("*Listbox.relief", "flat")
        self.root.option_add("*Menu.relief", "flat")
        st.configure(".", background=c["bg"], foreground=c["text"],
                     bordercolor=c["border"], lightcolor=c["bg"],
                     darkcolor=c["bg"], troughcolor=c["soft"],
                     focuscolor=c["accent"], font="TkDefaultFont",
                     selectbackground=c["accent"],
                     selectforeground=c["on_accent"], insertcolor=c["text"])
        st.map(".", foreground=[("disabled", c["faint"])])
        st.configure("TSeparator", background=c["border"])
        st.configure("Muted.TLabel", foreground=c["muted"])
        st.configure("Head.TLabel", font=self.font(1, "bold"))
        st.configure("Big.TLabel", font=self.font(16, "bold"))
        st.configure("Ok.TLabel", foreground=c["ok"], font=self.font(1, "bold"))
        st.configure("Good.TLabel", foreground=c["ok"])
        st.configure("Warn.TLabel", foreground=c["warn"],
                     font=self.font(1, "bold"))
        st.configure("Page.TFrame", background=c["page"])
        st.configure("Page.TLabel", background=c["page"],
                     foreground=c["muted"])
        st.configure("Title.TLabel", background=c["page"],
                     font=self.font(7, "bold"))
        st.configure("Side.TLabel", background=c["side"],
                     foreground=c["accent_ink"])
        st.configure("SideHead.TLabel", background=c["side"],
                     foreground=c["muted"], font=self.font(-1, "bold"))
        st.configure("SideBrand.TLabel", background=c["side"],
                     font=self.font(4, "bold"))
        st.configure("Card.TFrame", bordercolor=c["border"], borderwidth=1,
                     relief="raised")
        st.configure("TileValue.TLabel", font=self.font(6, "bold"))
        st.configure("Hero.TLabel", font=self.font(18, "bold"))
        st.configure("Read.TLabel", font=self.font(8))
        st.configure("TLabelframe", bordercolor=c["border"], borderwidth=1,
                     relief="solid")
        st.configure("TLabelframe.Label", foreground=c["text"],
                     font=self.font(0, "bold"))

        def button(name, back, fore, over, edge, **more):
            """One kind of button in all its states."""
            st.configure(name, background=c[back], foreground=c[fore],
                         bordercolor=c[edge], lightcolor=c[back],
                         darkcolor=c[back], **more)
            st.map(name,
                   background=[("disabled", c["soft"]), ("active", c[over])],
                   lightcolor=[("disabled", c["soft"]), ("active", c[over])],
                   darkcolor=[("disabled", c["soft"]), ("active", c[over])],
                   foreground=[("disabled", c["faint"])],
                   bordercolor=[("disabled", c["border"]),
                                ("focus", c["accent"]),
                                ("active", c[edge])])

        pad = (px(12), px(5))
        button("TButton", "bg", "text", "hover", "line", padding=pad,
               relief="raised", anchor="center", width=0)
        button("TMenubutton", "bg", "text", "hover", "line", padding=pad,
               relief="raised", arrowcolor=c["muted"], arrowsize=px(5), width=0)
        strong = {"font": self.font(0, "bold"), "padding": (px(16), px(6))}
        button("Accent.TButton", "accent", "on_accent", "accent_hover",
               "accent", **strong)
        button("Record.TButton", "record", "on_accent", "record_hover",
               "record", **strong)
        st.configure("Record.TButton", foreground="#ffffff")
        button("Page.TButton", "bg", "muted", "hover", "border",
               padding=(px(9), px(4)))
        button("PageOn.TButton", "accent", "on_accent", "accent", "accent",
               padding=(px(9), px(4)), font=self.font(0, "bold"))
        button("Nav.TButton", "side", "text", "hover", "side", anchor="w",
               padding=(px(10), px(6)), relief="flat", font=self.font())
        button("NavOn.TButton", "accent_soft", "accent_ink", "accent_soft",
               "accent_soft", anchor="w", padding=(px(10), px(6)),
               relief="flat", font=self.font(0, "bold"))
        button("Link.TButton", "bg", "accent_ink", "bg", "bg", borderwidth=0,
               padding=(0, px(2)), anchor="w", relief="flat")
        st.configure("Switch.Toolbutton", background=c["soft"],
                     padding=(px(16), px(5)), bordercolor=c["border"],
                     lightcolor=c["soft"], darkcolor=c["soft"],
                     relief="flat", anchor="center")
        st.map("Switch.Toolbutton",
               background=[("selected", c["accent"]), ("active", c["hover"])],
               foreground=[("selected", c["on_accent"])])
        self.marks += 1                # element names can only be used once
        for name in ("Checkbutton", "Radiobutton"):
            self._indicator(st, name)
            st.configure(f"T{name}", padding=(0, px(2)))
            st.map(f"T{name}", background=[("active", c["bg"])],
                   foreground=[("disabled", c["faint"])])
        for name in ("TEntry", "TCombobox", "TSpinbox"):
            st.configure(name, fieldbackground=c["bg"], bordercolor=c["line"],
                         foreground=c["text"], padding=px(4),
                         arrowcolor=c["muted"], background=c["bg"],
                         arrowsize=px(13))
            st.map(name, bordercolor=[("focus", c["accent"])],
                   background=[("active", c["hover"])],
                   fieldbackground=[("disabled", c["soft"]),
                                    ("readonly", c["bg"])],
                   selectbackground=[("readonly", c["bg"])],
                   selectforeground=[("readonly", c["text"])],
                   foreground=[("disabled", c["faint"])])
        st.configure("Treeview", background=c["bg"], fieldbackground=c["bg"],
                     foreground=c["text"], bordercolor=c["border"],
                     rowheight=line + px(10))
        st.map("Treeview", background=[("selected", c["select"])],
               foreground=[("selected", c["text"])])
        # a list that keeps its own headings in view and has no tree lines
        st.configure("Treeview.Heading", background=c["soft"], relief="flat",
                     foreground=c["muted"], padding=(px(4), px(6)),
                     bordercolor=c["border"], lightcolor=c["soft"],
                     darkcolor=c["soft"], font=self.font(-1, "bold"))
        st.map("Treeview.Heading", background=[("active", c["hover"])])
        for way in ("Vertical", "Horizontal"):
            st.configure(f"{way}.TScrollbar", background=c["line"],
                         troughcolor=c["bg"], bordercolor=c["bg"],
                         lightcolor=c["line"], darkcolor=c["line"],
                         arrowcolor=c["muted"], arrowsize=px(12), relief="flat",
                         gripcount=0)
            st.map(f"{way}.TScrollbar", background=[("active", c["faint"]),
                                                    ("disabled", c["bg"])])
        st.configure("Horizontal.TProgressbar", background=c["accent"],
                     troughcolor=c["soft"], bordercolor=c["border"],
                     lightcolor=c["accent"], darkcolor=c["accent"],
                     thickness=px(10))

    def _indicator(self, st, name: str) -> None:
        """Draw a real tick; the theme's own mark is an X, which reads as no."""
        c, size, gap = UI, self.px(16), self.px(7)

        def draw(on, edge, mark):
            if name == "Radiobutton":
                shapes = [("disc", c["bg"], 12, 12, 11),
                          ("ring", edge, 2, 12, 12, 10.3)]
                shapes += [("disc", mark, 12, 12, 5.4)] * on
            else:
                shapes = [("box", edge if on else c["bg"], 0, 1, 1, 23, 23, 4),
                          ("box", edge, 2, 1.8, 1.8, 22.2, 22.2, 4)]
                shapes += [("line", mark, 3, [(6.3, 12.6), (10.4, 16.7),
                                              (17.8, 8)])] * on
            return picture(self.root, size + gap, size, shapes)

        round_one = name == "Radiobutton"
        off = draw(False, c["faint"], "")
        on = draw(True, c["accent"], c["accent" if round_one else "on_accent"])
        off_grey = draw(False, c["border"], "")
        on_grey = draw(True, c["line"], c["line" if round_one else "bg"])
        self.images = getattr(self, "images", []) + [off, on, off_grey, on_grey]
        element = f"RaDUO{self.marks}.{name}"
        st.element_create(element, "image", off,
                          ("disabled", "selected", on_grey),
                          ("disabled", off_grey), ("selected", on), sticky="w")
        st.layout(f"T{name}", [(f"{name}.padding", {
            "sticky": "nswe", "children": [
                (element, {"side": "left", "sticky": ""}),
                (f"{name}.focus", {"side": "left", "sticky": "w", "children": [
                    (f"{name}.label", {"sticky": "nswe"})]})]})])


def rule(parent, look: Look, **pack):
    """A thin vertical line between two halves of a page."""
    import tkinter as tk
    line = tk.Frame(parent, width=look.px(1))
    look.paint(lambda: line.configure(background=UI["border"]))
    line.pack(side="left", fill="y", **pack)


class ScrollArea:
    """A frame that scrolls when the window is too small for it."""

    def __init__(self, parent, look: Look, width: int = 0, back: str = "bg"):
        import tkinter as tk
        from tkinter import ttk

        style = "Page.TFrame" if back == "page" else "TFrame"
        self.outer = ttk.Frame(parent, style=style)
        self.canvas = tk.Canvas(self.outer, highlightthickness=0,
                                borderwidth=0)
        look.paint(lambda: self.canvas.configure(background=UI[back]))
        if width:
            self.canvas.configure(width=look.px(width))
        self.bar = ttk.Scrollbar(self.outer, orient="vertical",
                                 command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self._moved)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = ttk.Frame(self.canvas, style=style)
        self.window = self.canvas.create_window(0, 0, anchor="nw",
                                                window=self.inner)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(
            scrollregion=(0, 0, e.width, e.height)))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(
            self.window, width=e.width))
        self.shown = False
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.winfo_toplevel().bind(sequence, self._wheel, add="+")

    def _moved(self, lo, hi):
        needed = float(lo) > 0 or float(hi) < 1
        if needed != self.shown:
            self.shown = needed
            if needed:
                self.bar.pack(side="right", fill="y")
            else:
                self.bar.pack_forget()
        self.bar.set(lo, hi)

    def _wheel(self, event):
        # only when the pointer is over this area, and not over a list in it
        if not self.shown or not str(event.widget).startswith(str(self.inner)):
            return
        if event.widget.winfo_class() in ("Treeview", "Text", "Listbox"):
            return
        step = (-1 if getattr(event, "num", 0) == 4 or event.delta > 0 else 1)
        self.canvas.yview_scroll(step * 2, "units")


class Pages:
    """The sidebar and the page it shows."""

    def __init__(self, parent, look: Look):
        import tkinter as tk
        from tkinter import ttk

        self.ttk, self.look, self.tk = ttk, look, tk
        px = look.px
        self.side = tk.Frame(parent, width=px(200))
        self.side.pack(side="left", fill="y")
        self.side.pack_propagate(False)
        rule(parent, look)
        self.area = ttk.Frame(parent, style="Page.TFrame",
                              padding=(px(20), px(14), px(20), px(16)))
        self.area.pack(side="left", fill="both", expand=True)
        self.pages, self.buttons, self.names, self.on_show = {}, {}, {}, {}
        self.icons, self.current = {}, ""
        self.marker = tk.Frame(self.side, width=px(3))
        look.paint(self._paint)

    def _paint(self):
        self.side.configure(background=UI["side"])
        self.marker.configure(background=UI["accent"])
        for key in self.pages:
            self._draw_icon(key)

    def _draw_icon(self, key):
        size = self.look.px(18)
        self.icons[key] = [icon(self.look.root, key, size, UI[colour],
                                self.look.px(10))
                           for colour in ("muted", "accent_ink")]
        self.buttons[key].configure(
            image=self.icons[key][key == self.current], compound="left")

    def section(self, text: str) -> None:
        self.ttk.Label(self.side, text=text.upper(),
                       style="SideHead.TLabel").pack(
            anchor="w", padx=self.look.px(18),
            pady=(self.look.px(12), self.look.px(2)))

    def add(self, key: str, name: str, title: str = "", subtitle: str = "",
            on_show=None, parent=None, card=True):
        """(page body, frame for buttons to the right of the title).

        With card=False the body is the bare page, for pages that consist of
        several cards.
        """
        ttk, px = self.ttk, self.look.px
        button = ttk.Button(parent or self.side, text=name, style="Nav.TButton",
                            command=lambda: self.select(key))
        button.pack(fill="x", padx=px(8), pady=1)
        page = ttk.Frame(self.area, style="Page.TFrame")
        head = ttk.Frame(page, style="Page.TFrame")
        head.pack(fill="x", pady=(0, px(12)))
        actions = ttk.Frame(head, style="Page.TFrame")
        actions.pack(side="right")
        ttk.Label(head, text=title or name, style="Title.TLabel").pack(
            anchor="w")
        if subtitle:
            ttk.Label(head, text=subtitle, style="Page.TLabel").pack(anchor="w")
        body = ttk.Frame(page, style="Card.TFrame" if card else "Page.TFrame",
                         padding=(px(16), px(14)) if card else 0)
        body.pack(fill="both", expand=True)
        self.pages[key], self.buttons[key] = page, button
        self.names[key], self.on_show[key] = name, on_show
        self._draw_icon(key)
        return body, actions

    def select(self, key: str) -> None:
        if key == self.current:
            return
        old, self.current = self.current, key
        if old:
            self.pages[old].pack_forget()
            self.buttons[old].configure(style="Nav.TButton",
                                        image=self.icons[old][0])
        self.pages[key].pack(fill="both", expand=True)
        self.buttons[key].configure(style="NavOn.TButton",
                                    image=self.icons[key][1])
        self.marker.place(in_=self.buttons[key], x=0, y=0, relheight=1)
        self.marker.lift()
        if self.on_show[key]:
            self.on_show[key]()

    def badge(self, key: str, count: int) -> None:
        self.buttons[key].configure(
            text=self.names[key] + (f"  ({count:,})" if count else ""))


AUTO_LANGUAGE = "detect it"
PAGE_SIZE = 100             # clips per page on Transcripts
MANY_STATIONS = 60          # warn above this many streams at once

# Whisper models offered as a starting point: name -> (id, what to expect)
STT_BASES = {
    "Whisper tiny (quick try-out)": (
        "openai/whisper-tiny", "Smallest and quickest, also without a graphics "
        "card. Makes the most mistakes."),
    "Whisper small (good start)": (
        "openai/whisper-small", "A good balance for one graphics card. "
        "Cantonese counts as Chinese in this size."),
    "Whisper medium": (
        "openai/whisper-medium", "More accurate, slower, and needs a graphics "
        "card with plenty of memory."),
    "Whisper large v3 turbo (best)": (
        "openai/whisper-large-v3-turbo", "The most accurate choice here and "
        "the only one that knows Cantonese. Needs a strong graphics card."),
}


# what the Dataset page can be grouped by
DATASET_GROUPS = {"Language": "station_language", "Region": "region",
                  "Country": "country", "Type": "category",
                  "Station": "station_name"}


def group_name(value) -> str:
    """"english" is stored in lower case but reads better as "English"."""
    text = str(value or "unknown")
    return text[:1].upper() + text[1:]


def station_words(station: dict) -> str:
    """Everything about a station that the search boxes look at."""
    return " ".join(str(station.get(key, "")) for key in (
        "id", "name", "language", "country", "region", "category",
        "city")).lower()


def models_disagree(row: dict) -> bool:
    agreement = _finite(row.get("model_agreement"))
    return agreement is not None and agreement < AGREEMENT_REVIEW


# the "Show" list on the Transcripts page
TRANSCRIPT_VIEWS = {
    "All clips": lambda r: True,
    "Needs checking": lambda r: bool(needs_check(r)),
    "Cut off": lambda r: r.get("transcript_issue") == "cut_off",
    "No speech or no audio": lambda r: (r.get("status") == "ok"
                                        and not r.get("text")),
    "Models disagree": models_disagree,
    "Failed or waiting": lambda r: r.get("status") != "ok",
    "Approved": lambda r: bool(r.get("reviewed")),
    "My own recordings": is_own_voice,
}


def transcript_line(row: dict) -> str:
    """The transcript on one line, or why there is none."""
    text = re.sub(r"\s+", " ", str(row.get("text") or "")).strip()
    if row.get("status") == "pending":
        return "(waiting to be transcribed)"
    if row.get("status") != "ok":
        return f"(failed: {str(row.get('error') or '')[:80]})"
    if text:
        return text[:200]
    return ("(no usable audio)" if row.get("transcript_issue") == "no_audio"
            else "(no speech)")


class Player:
    """Plays a clip from any point with what the computer already has."""

    def __init__(self, ffmpeg: str = "ffmpeg"):
        self.ffmpeg = ffmpeg
        self.pcm, self.at, self.speed = b"", 0.0, 1.0
        self.started = None                   # when the sound began, or None
        self.proc, self.folder, self.count = None, None, 0

    @property
    def length(self) -> float:
        return len(self.pcm) / BYTES_PER_SEC

    @property
    def playing(self) -> bool:
        return self.started is not None

    @property
    def position(self) -> float:
        if self.started is None:
            return self.at
        return min(self.length, self.at + self.speed
                   * (time.monotonic() - self.started))

    def load(self, pcm: bytes) -> None:
        self.pause()
        self.pcm, self.at = pcm, 0.0

    def play(self) -> None:
        self.pause()
        if self.at >= self.length - 0.05:
            self.at = 0.0
        piece = self.pcm[int(self.at * SAMPLE_RATE) * SAMPLE_WIDTH:]
        if self.speed != 1:
            piece = self._at_speed(piece)
        if self.folder is None:
            self.folder = Path(tempfile.mkdtemp(prefix="raduo-"))
        self.count += 1
        path = self.folder / f"{self.count}.wav"
        write_wav(path, piece)
        self._start(path)
        self.started = time.monotonic()

    def pause(self) -> None:
        if self.started is not None:
            self.at, self.started = self.position, None
            self._stop()

    def seek(self, seconds: float) -> None:
        going = self.playing
        self.pause()
        self.at = max(0.0, min(self.length, seconds))
        if going:
            self.play()

    def close(self) -> None:
        self.pause()
        if self.folder:
            shutil.rmtree(self.folder, ignore_errors=True)
            self.folder = None

    def _at_speed(self, pcm: bytes) -> bytes:
        """Faster or slower without changing the pitch."""
        raw = ["-f", "s16le", "-ar", str(SAMPLE_RATE), "-ac", str(CHANNELS)]
        options = {k: v for k, v in HIDDEN.items() if k != "stdin"}
        done = subprocess.run(
            [self.ffmpeg, "-hide_banner", "-loglevel", "error", *raw, "-i", "-",
             "-filter:a", f"atempo={self.speed}", *raw, "-"], input=pcm,
            capture_output=True, **options)
        if done.returncode or not done.stdout:
            raise RuntimeError("FFmpeg could not change the speed")
        return done.stdout

    def _start(self, path: Path) -> None:
        if sys.platform.startswith("win"):
            import winsound
            winsound.PlaySound(str(path), winsound.SND_FILENAME
                               | winsound.SND_ASYNC | winsound.SND_NODEFAULT)
            return
        for command in (["afplay"], ["paplay"], ["pw-play"], ["aplay", "-q"],
                        ["ffplay", "-nodisp", "-autoexit", "-loglevel", "quiet"]):
            if shutil.which(command[0]):
                self.proc = subprocess.Popen(
                    [*command, str(path)], stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL, env=outside_env(), **HIDDEN)
                return
        raise RuntimeError("no program that plays sound was found")

    def _stop(self) -> None:
        if sys.platform.startswith("win"):
            import winsound
            winsound.PlaySound(None, 0)
        elif self.proc:
            _kill(self.proc)
            self.proc = None
        for old in self.folder.glob("*.wav") if self.folder else ():
            try:
                old.unlink()
            except OSError:
                pass                          # Windows lets go of it later


class Waveform:
    """The sound of a clip as a picture; click it to hear that part."""

    def __init__(self, parent, look: Look, height: int, on_seek):
        import tkinter as tk
        self.look, self.on_seek = look, on_seek
        self.levels, self.length, self.at, self.message = [], 0.0, 0.0, ""
        self.canvas = tk.Canvas(parent, height=look.px(height), width=10,
                                highlightthickness=0, cursor="hand2")
        self.canvas.bind("<Configure>", lambda e: self.redraw())
        for event in ("<Button-1>", "<B1-Motion>"):
            self.canvas.bind(event, self._click)
        look.paint(lambda: (self.canvas.configure(background=UI["soft"]),
                            self.redraw()))

    def show(self, pcm: bytes, message: str = "") -> None:
        samples = array.array("h")
        samples.frombytes(pcm[:len(pcm) // SAMPLE_WIDTH * SAMPLE_WIDTH])
        if sys.byteorder != "little":
            samples.byteswap()
        step = max(1, len(samples) // 1200)
        peaks = [max(max(part), -min(part)) for part in (
            samples[n:n + step] for n in range(0, len(samples), step))]
        top = max(max(peaks, default=1), 1500)      # do not blow up silence
        self.levels = [(peak / top) ** 0.7 for peak in peaks]
        self.length, self.at = len(pcm) / BYTES_PER_SEC, 0.0
        self.message = message
        self.redraw()

    def redraw(self) -> None:
        c = self.canvas
        c.delete("all")
        wide, high = c.winfo_width(), c.winfo_height()
        if wide < 20:
            return
        if not self.levels:
            c.create_text(wide / 2, high / 2, text=self.message,
                          fill=UI["muted"], font=self.look.font(-1))
            return
        bar, gap = self.look.px(2), max(1, self.look.px(1))
        count = max(1, wide // (bar + gap))
        middle, most = high / 2, high / 2 - self.look.px(3)
        self.bars = []
        for n in range(count):
            lo = n * len(self.levels) // count
            hi = max(lo + 1, (n + 1) * len(self.levels) // count)
            tall = max(1.0, max(self.levels[lo:hi]) * most)
            x = n * (bar + gap)
            self.bars.append(c.create_rectangle(
                x, middle - tall, x + bar, middle + tall, width=0))
        self.lit = None
        self.line = c.create_line(0, 0, 0, high, fill=UI["text"], width=gap)
        self.move(self.at)

    def move(self, seconds: float) -> None:
        """Show how far the clip has been played."""
        self.at = seconds
        if not self.levels or self.canvas.winfo_width() < 20:
            return
        share = min(1.0, seconds / self.length) if self.length else 0.0
        lit = round(share * len(self.bars))
        if self.lit is None:
            for n, item in enumerate(self.bars):
                self.canvas.itemconfigure(
                    item, fill=UI["accent" if n < lit else "faint"])
        else:
            for n in range(min(lit, self.lit), max(lit, self.lit)):
                self.canvas.itemconfigure(
                    self.bars[n], fill=UI["accent" if n < lit else "faint"])
        self.lit = lit
        x = share * self.canvas.winfo_width()
        self.canvas.coords(self.line, x, 0, x, self.canvas.winfo_height())

    def _click(self, event) -> None:
        if self.levels:
            share = min(1.0, max(0.0, event.x / self.canvas.winfo_width()))
            self.on_seek(share * self.length)


class FreeModelDialog:
    """Choose which size of the free model to download."""

    def __init__(self, parent, look: Look, current: str):
        import tkinter as tk
        from tkinter import ttk
        self.result, px = None, look.px
        self.top = tk.Toplevel(parent)
        self.top.title("Free model on this computer")
        self.top.transient(parent)
        self.top.resizable(False, False)
        frame = ttk.Frame(self.top, padding=px(18))
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Transcribe for free on this computer",
                  style="Head.TLabel").pack(anchor="w")
        ttk.Label(frame, style="Muted.TLabel", justify="left",
                  wraplength=px(470), text=(
                      "This downloads OpenAI's open Whisper model once. After "
                      "that it needs no API key and no internet, and your audio "
                      "is not sent to any service.")).pack(
            anchor="w", pady=(px(4), px(12)))
        self.size = tk.StringVar(value=current)
        for name, info in LOCAL_MODELS.items():
            there = local_model_downloaded(name)
            ttk.Radiobutton(
                frame, value=name, variable=self.size, command=self._named,
                text=f"{info['title']}  ({'downloaded' if there else ''}"
                     f"{'' if there else f'{local_model_size(name) / 1e6:,.0f} MB'}"
                     ")").pack(anchor="w")
            ttk.Label(frame, text=info["note"], style="Muted.TLabel",
                      wraplength=px(440), justify="left").pack(
                anchor="w", padx=(px(24), 0), pady=(0, px(8)))
        row = ttk.Frame(frame)
        row.pack(fill="x", pady=(px(8), 0))
        self.button = ttk.Button(row, style="Accent.TButton", command=self._take)
        self.button.pack(side="right")
        ttk.Button(row, text="Cancel", command=self.top.destroy).pack(
            side="right", padx=px(8))
        self._named()
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        parent.wait_window(self.top)

    def _named(self):
        self.button.configure(text="Use it" if local_model_downloaded(
            self.size.get()) else "Download and use")

    def _take(self):
        self.result = self.size.get()
        self.top.destroy()


class DownloadWindow:
    """A progress bar for work(progress, stop), which runs in the background."""

    def __init__(self, app, title: str, work, done):
        tk, ttk, px = app.tk, app.ttk, app.look.px
        self.app, self.done, self.stop = app, done, threading.Event()
        self.state, self.began = (0, 1), None
        self.top = tk.Toplevel(app.root)
        self.top.title(title)
        self.top.transient(app.root)
        self.top.resizable(False, False)
        frame = ttk.Frame(self.top, padding=px(18))
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=title, style="Head.TLabel").pack(anchor="w")
        self.bar = ttk.Progressbar(frame, maximum=1000, length=px(380))
        self.bar.pack(fill="x", pady=px(10))
        self.text = tk.StringVar(value="Getting ready...")
        ttk.Label(frame, textvariable=self.text, style="Muted.TLabel").pack(
            anchor="w")
        ttk.Button(frame, text="Cancel", command=self.cancel).pack(
            anchor="e", pady=(px(8), 0))
        self.top.protocol("WM_DELETE_WINDOW", self.cancel)
        self.top.grab_set()

        def run():
            error = None
            try:
                work(self.progress, self.stop)
            except Cancelled as exc:
                error = exc
            except Exception as exc:                        # noqa: BLE001
                error = exc
                log(f"{title}: {exc}")
            app.post(lambda: self.finish(error))

        app._thread(run)
        self._tick()

    def progress(self, done: int, total: int) -> None:
        if self.began is None:
            self.began = (time.monotonic(), done)
        self.state = (done, total)

    def cancel(self):
        self.stop.set()
        self.text.set("Stopping...")

    def _tick(self):
        if not self.top.winfo_exists():
            return
        done, total = self.state
        if self.began and not self.stop.is_set():
            self.bar.configure(value=1000 * done / total)
            spent = time.monotonic() - self.began[0]
            rate = (done - self.began[1]) / spent if spent > 2 else 0
            left = (total - done) / rate if rate else 0
            self.text.set(f"{done / 1e6:,.0f} of {total / 1e6:,.0f} MB"
                          + (f", about {fmt_time(max(1, left))} left"
                             if left else ""))
        self.next = self.top.after(200, self._tick)

    def finish(self, error):
        self.top.after_cancel(self.next)
        self.top.grab_release()
        self.top.destroy()
        self.done(error)


class MoreModelsDialog:
    """Which models to ask, and about how many clips."""

    def __init__(self, parent, look: Look, models: list, chosen: int = 0):
        import tkinter as tk
        from tkinter import messagebox, ttk

        self.result = None
        self.top = top = tk.Toplevel(parent)
        top.title("Ask more models")
        top.transient(parent)
        top.resizable(False, False)
        frame = ttk.Frame(top, padding=look.px(18))
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Which models should hear your clips?",
                  style="Head.TLabel").pack(anchor="w")
        ttk.Label(frame, style="Muted.TLabel", wraplength=look.px(440),
                  justify="left",
                  text="Each clip keeps every answer. The one most models agree "
                       "on becomes the transcript, except where you already "
                       "corrected or approved it.").pack(
            anchor="w", pady=(look.px(2), look.px(10)))
        ticks = []
        for profile, ready in models:
            var = tk.BooleanVar(value=False)
            ttk.Checkbutton(
                frame, variable=var, state="normal" if ready else "disabled",
                text=profile["label"] + ("" if ready else "  (needs a key)")
            ).pack(anchor="w", pady=1)
            ticks.append((profile, var))
        row = ttk.Frame(frame)
        if chosen:
            ttk.Label(frame, text=f"{chosen:,} selected clips").pack(
                anchor="w", pady=(look.px(12), 0))
        else:
            row.pack(anchor="w", pady=(look.px(12), 0))
        everything = tk.BooleanVar(value=bool(chosen))
        count = tk.StringVar(value="50")
        ttk.Radiobutton(row, text="Try", variable=everything,
                        value=False).pack(side="left")
        ttk.Spinbox(row, from_=1, to=100000, width=6, textvariable=count,
                    increment=10).pack(side="left", padx=look.px(6))
        ttk.Label(row, text="clips first").pack(side="left")
        ttk.Radiobutton(row, text="All clips", variable=everything,
                        value=True).pack(side="left", padx=look.px(18))

        def choose():
            chosen = [p for p, var in ticks if var.get()]
            try:
                sample = 0 if everything.get() else max(1, int(count.get()))
            except ValueError:
                sample = 50
            if not chosen:
                messagebox.showinfo("No model ticked", "Tick at least one "
                                    "model.", parent=top)
                return
            self.result = {"models": chosen, "sample": sample}
            top.destroy()

        end = ttk.Frame(frame)
        end.pack(fill="x", pady=(look.px(16), 0))
        ttk.Button(end, text="Continue", command=choose,
                   style="Accent.TButton").pack(side="right")
        ttk.Button(end, text="Cancel", command=top.destroy).pack(
            side="right", padx=look.px(6))
        top.bind("<Escape>", lambda e: top.destroy())
        top.grab_set()
        parent.wait_window(top)


class CompareDialog:
    """Every model's answer for one clip, side by side."""

    def __init__(self, parent, look: Look, row: dict):
        import tkinter as tk
        from tkinter import ttk

        self.result = None
        self.top = top = tk.Toplevel(parent)
        top.title("Compare models")
        top.transient(parent)
        top.geometry(f"{look.px(820)}x{look.px(560)}")
        area = ScrollArea(top, look)
        area.outer.pack(fill="both", expand=True, padx=look.px(16),
                        pady=(look.px(14), 0))
        frame = area.inner
        agreement = _finite(row.get("model_agreement"))
        ttk.Label(frame, style="Head.TLabel",
                  text=f"{len(row['transcripts'])} models heard this clip"
                  + (f" and agree {agreement:.0%}" if agreement is not None
                     else "")).pack(anchor="w", pady=(0, look.px(8)))

        def use(entry):
            self.result = entry
            top.destroy()

        for entry in row["transcripts"]:
            used = (not row.get("edited") and not entry.get("error")
                    and same_model(entry, {"endpoint": row.get("stt_endpoint"),
                                           "model": row.get("asr_model")}))
            card = ttk.Frame(frame, style="Card.TFrame", padding=look.px(12))
            card.pack(fill="x", pady=(0, look.px(10)))
            head = ttk.Frame(card)
            head.pack(fill="x")
            ttk.Label(head, text=entry.get("gateway") or entry.get("model"),
                      style="Head.TLabel").pack(side="left")
            facts = [entry.get("model"), pretty_lang(entry.get("lang")),
                     TRANSCRIPT_ISSUES.get(entry.get("transcript_issue")),
                     "in use" if used else ""]
            ttk.Label(head, text="   ".join(str(f) for f in facts if f),
                      style="Muted.TLabel").pack(side="left", padx=look.px(10))
            text = entry.get("text") or ""
            if text and not used:
                ttk.Button(head, text="Use this one",
                           command=lambda e=entry: use(e)).pack(side="right")
            box = tk.Text(card, wrap="word", relief="flat",
                          height=min(9, 1 + len(text) // 95),
                          highlightthickness=0, font=look.font(1))
            box.insert("1.0", text or f"({entry.get('error') or 'no speech'})")
            box.configure(state="disabled")
            box.pack(fill="x", pady=(look.px(6), 0))
        ttk.Button(top, text="Close", command=top.destroy).pack(
            side="right", padx=look.px(16), pady=look.px(12))
        top.bind("<Escape>", lambda e: top.destroy())
        top.grab_set()
        parent.wait_window(top)


class RadioDatasetApp:
    """The whole thing in one window."""

    POLL_MS = 400

    def __init__(self, base_args):
        import tkinter as tk
        from tkinter import ttk

        self.tk = tk
        self.ttk = ttk
        self.base_args = base_args
        self.config_path = resolve_config(base_args.config)
        self.outdir = Path(base_args.outdir)

        self.stations = self._load_station_dicts()
        self.test_results = {}
        self.models_path = Path(getattr(base_args, "models_file",
                                        DEFAULT_MODELS_FILE))
        set_key_state_path(self.models_path)
        loaded_profiles = (getattr(base_args, "_profiles", None)
                           or load_profiles(self.models_path))
        self.profiles = copy.deepcopy(loaded_profiles)
        self.routes = load_routes(self.models_path, self.profiles)
        for lang, profile in (getattr(base_args, "_route_table", None)
                              or {}).items():
            self.routes[str(lang).lower()] = profile.get("id", "")
        self.routes = normalize_routes(self.profiles, self.routes,
                                       "GUI routes")
        self._initial_profile_id = getattr(base_args, "_profile_id", "")
        self.profile_tests = {}
        self.editing_iid = None
        self.engine = None            # dict: state, queue, threads, stations
        self.launching = False        # a start is being prepared (preflight)
        self.launch_cancel = threading.Event()
        self._closing = False         # window teardown: stop the refresh loop
        self._tick_id = None
        self.close_when_idle = False  # a window close waits for queue draining
        self.log_lines = deque(maxlen=4000)
        self.transcript_rows = {}     # tree iid -> row
        self.picked = set()           # station ids ticked on the Radio page
        self.known_picker_ids = set() # distinguish new rows from unchecked rows
        self.also_vars = {}           # profile id -> ticked under "Also ask"
        self.mic = None               # the take being recorded
        self.jobs = {}                # "train" / "serve" -> running process
        self.train_plan = ([], {})
        self.any_clips = False
        self.busy = False
        # Tk is not thread-safe and root.after() cannot be called from a
        # worker thread. Background work posts callables here instead, and
        # _tick (which runs on the main thread) executes them.
        self.ui_queue: "queue.Queue" = queue.Queue()

        sharp_on_windows()
        self.root = tk.Tk()
        self.root.withdraw()          # shown when it is complete, see below
        self.root.title(f"{APP_SHORT_NAME} - {APP_NAME}")
        # before the window is seen: the taskbar keeps the first icon it gets
        self.icon = None
        try:
            self.icon = tk.PhotoImage(
                file=str(resource_path("assets/raduo.png")))
            if sys.platform.startswith("win"):
                ico = str(resource_path("assets/raduo.ico"))
                self.root.iconbitmap(default=ico)     # dialogs
                self.root.iconbitmap(ico)             # this window
            else:
                self.root.iconphoto(True, self.icon)
        except tk.TclError:
            pass
        self.look = Look(self.root)
        self.settings_path = self.models_path.parent / "settings.json"
        try:
            self.settings = dict(json.loads(
                self.settings_path.read_text(encoding="utf-8")))
        except (OSError, ValueError, TypeError):
            self.settings = {}
        if self.settings.get("theme") in THEMES:
            self.look.theme(self.settings["theme"])
        px = self.look.px
        wide = min(px(1320), int(self.root.winfo_screenwidth() * 0.96))
        high = min(px(860), int(self.root.winfo_screenheight() * 0.88))
        self.root.geometry(f"{wide}x{high}")
        self.root.minsize(min(px(1130), wide), min(px(620), high))
        # one dot per state a clip can be in
        self.dots = {}

        def dots():
            for state in STATES:
                dot = picture(self.root, px(18), px(12),
                              [("disc", UI[state], 10, 12, 9)])
                if state in self.dots:        # repaint it where it is in use
                    self.root.tk.call(self.dots[state], "copy", dot,
                                      "-compositingrule", "set")
                else:
                    self.dots[state] = dot
        self.look.paint(dots)
        self.nb = Pages(self.root, self.look)
        self._build_brand()
        self._build_home_page()
        self.nb.section("Record")
        self._build_radio_page()
        self._build_voice_page()
        self.nb.section("Dataset")
        self._build_transcripts_page()
        self._build_dataset_page()
        self._build_train_page()
        self.nb.section("Set up")
        self._build_sources_page()
        self._build_models_page()
        self._build_keys_page()
        self._build_side_foot()
        for n, key in enumerate(list(self.nb.pages)[:9], 1):
            self.root.bind(f"<Control-Key-{n}>",
                           lambda e, k=key: self.nb.select(k))
        self.root.bind("<Control-s>", self._shortcut(self.save_transcript))
        self.root.bind("<Control-Return>",
                       self._shortcut(self.approve_transcript))
        self.root.bind("<F5>", self._shortcut(self.play_selected))

        add_log_sink(self.log_lines.append)
        log(APP_CREDIT)
        log("for learning and dataset research only - streams are public or "
            "from third-party APIs, not owned or hosted here - see About")
        log(f"ready | stations: {self.config_path} | models: {self.models_path} "
            f"| output: {self.outdir}")
        self.refresh_sources()
        initial_profile = (
            profile_by_ref(self.profiles, self._initial_profile_id)
            or next((p for p in self.profiles if self._ready(p)), None))
        if initial_profile:
            self.profile_var.set(initial_profile["label"])
        self.refresh_profiles()
        self._update_target_hint()
        self._update_clip_hint()
        self.refresh_dataset()
        self.reload_transcripts()
        self.nb.select("home")
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.deiconify()
        self.look.title_bar()
        self._tick_id = self.root.after(self.POLL_MS, self._tick)

    # -- small building blocks -----------------------------------------
    def _shortcut(self, action):
        """A key that only works on the Transcripts page."""
        def run(_event):
            if self.nb.current == "transcripts":
                action()
                return "break"
            return None
        return run

    def _buttons(self, parent, *items, side="left"):
        """Buttons in a row: (text, command) or (text, command, style)."""
        made = []
        for text, command, *style in items:
            button = self.ttk.Button(parent, text=text, command=command,
                                     style=style[0] if style else "TButton")
            button.pack(side=side, padx=(0, self.look.px(6))
                        if side == "left" else (self.look.px(6), 0))
            made.append(button)
        return made

    def _menu(self, parent, text, items):
        """A button that opens a menu; None draws a line between entries."""
        button = self.ttk.Menubutton(parent, text=text)
        menu = self.tk.Menu(button, tearoff=False)
        for item in items:
            if item is None:
                menu.add_separator()
            else:
                menu.add_command(label=item[0], command=item[1])
        button.configure(menu=menu)
        return button

    def _note(self, parent, text="", variable=None, style="Muted.TLabel"):
        """Text that wraps to the width it is given."""
        label = self.ttk.Label(parent, style=style, justify="left")
        label.configure(**({"textvariable": variable} if variable is not None
                           else {"text": text}))
        label.bind("<Configure>", lambda e: label.configure(
            wraplength=max(120, e.width - 4)))
        return label

    def _help(self, parent, text, title="How this works"):
        """Longer explanations stay out of the way until asked for."""
        box = self.ttk.Frame(parent)
        body = self._note(box, text)

        def toggle():
            if body.winfo_manager():
                body.pack_forget()
                button.configure(text=f"\u25b8 {title}")
            else:
                body.pack(fill="x", pady=(0, self.look.px(4)))
                button.configure(text=f"\u25be {title}")

        button = self.ttk.Button(box, text=f"\u25b8 {title}", command=toggle,
                                 style="Link.TButton")
        button.pack(anchor="w")
        return box

    def _table(self, parent, columns, height=None, first=None, **options):
        """A list with a scroll bar. columns: (id, heading, width[, anchor]).

        The column with width 0 takes the space that is left. `first` is
        (heading, width) of an extra first column that can show a picture.
        """
        px = self.look.px
        wrap = self.ttk.Frame(parent)
        wrap.pack(fill="both", expand=True)
        tree = self.ttk.Treeview(wrap, columns=[c[0] for c in columns],
                                 show="tree headings" if first else "headings",
                                 **options)
        if first:
            tree.heading("#0", text=first[0], anchor="w")
            tree.column("#0", width=px(first[1]), minwidth=px(40),
                        stretch=False)
        if height:
            tree.configure(height=height)
        for name, heading, width, *anchor in columns:
            where = anchor[0] if anchor else "w"
            tree.heading(name, text=heading, anchor=where)
            tree.column(name, width=px(width or 170), minwidth=px(40),
                        anchor=where, stretch=not width)
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        for way, view, place in (
                ("vertical", tree.yview, {"row": 0, "column": 1,
                                          "sticky": "ns"}),
                ("horizontal", tree.xview, {"row": 1, "column": 0,
                                            "sticky": "ew"})):
            bar = self.ttk.Scrollbar(wrap, orient=way, command=view)

            def moved(lo, hi, bar=bar, place=place):
                """Show the bar only when there is something to scroll."""
                if float(lo) > 0 or float(hi) < 1:
                    bar.grid(**place)
                else:
                    bar.grid_remove()
                bar.set(lo, hi)

            tree.configure(**{"yscrollcommand" if way == "vertical"
                              else "xscrollcommand": moved})
        self._tags(tree, bad="row_bad", good="row_good", off="-faint")
        return tree

    def _tags(self, tree, **colours):
        """Colour rows by tag: a background, or with "-" the text."""
        def paint():
            for tag, name in colours.items():
                what = "foreground" if name[0] == "-" else "background"
                tree.tag_configure(tag, **{what: UI[name.lstrip("-")]})
        self.look.paint(paint)

    def _tiles(self, parent, items) -> dict:
        """Cards with a caption and a big number: {key: variable}."""
        px, out = self.look.px, {}
        row = self.ttk.Frame(parent, style="Page.TFrame")
        row.pack(fill="x")
        for n, (key, caption) in enumerate(items):
            tile = self._card(row)
            tile.grid(row=0, column=n, sticky="nsew",
                      padx=(0 if n == 0 else px(10), 0))
            row.columnconfigure(n, weight=1, uniform="tiles")
            out[key] = self.tk.StringVar(value="-")
            self.ttk.Label(tile, text=caption, style="Muted.TLabel").pack(
                anchor="w")
            self.ttk.Label(tile, textvariable=out[key],
                           style="TileValue.TLabel").pack(anchor="w",
                                                          pady=(px(2), 0))
        return out

    def _card(self, parent, title=""):
        px = self.look.px
        card = self.ttk.Frame(parent, style="Card.TFrame",
                              padding=(px(14), px(11)))
        if title:
            self.ttk.Label(card, text=title, style="Head.TLabel").pack(
                anchor="w", pady=(0, px(6)))
        return card

    # -- sidebar -------------------------------------------------------
    def _build_brand(self):
        px = self.look.px
        brand = self.tk.Frame(self.nb.side)
        self.look.paint(lambda: brand.configure(background=UI["side"]))
        brand.pack(fill="x", padx=px(14), pady=(px(14), px(8)))
        if self.icon:
            # the icon file is 256 px; show it at about 30
            self.logo = self.icon.subsample(max(1, round(256 / px(30))))
            self.ttk.Label(brand, image=self.logo, style="Side.TLabel").pack(
                side="left", padx=(0, px(8)))
        self.ttk.Label(brand, text=APP_SHORT_NAME,
                       style="SideBrand.TLabel").pack(side="left")

    def _build_side_foot(self):
        px, side = self.look.px, self.nb.side
        foot = self.tk.Frame(side)
        self.look.paint(lambda: foot.configure(background=UI["side"]))
        foot.pack(side="bottom", fill="x", pady=(0, px(10)))
        self._build_log_page(foot)
        self._build_about_page(foot)
        switch = self.ttk.Button(foot, style="Nav.TButton",
                                 command=self.switch_theme)
        switch.pack(fill="x", padx=px(8), pady=1)

        def paint():
            other = "light" if self.look.name == "dark" else "dark"
            self.theme_icon = icon(self.root, other, px(18), UI["muted"],
                                   px(10))
            switch.configure(image=self.theme_icon, compound="left",
                             text=f"{other.capitalize()} colours")

        self.look.paint(paint)
        self.header_status = self.tk.StringVar(value="Ready")
        self.ttk.Label(foot, textvariable=self.header_status,
                       style="Side.TLabel", wraplength=px(168)).pack(
            anchor="w", padx=px(18), pady=(px(8), 0))

    def switch_theme(self):
        self.look.theme("light" if self.look.name == "dark" else "dark")
        self._remember(theme=self.look.name)

    def _remember(self, **choices) -> None:
        """Keep choices made in the window for the next start."""
        self.settings.update(choices)
        try:
            self.settings_path.parent.mkdir(parents=True, exist_ok=True)
            self.settings_path.write_text(json.dumps(self.settings, indent=2),
                                          encoding="utf-8")
        except OSError as exc:
            log(f"could not save the settings: {exc}")

    # -- home ----------------------------------------------------------
    def _build_home_page(self):
        ttk = self.ttk
        page, actions = self.nb.add(
            "home", "Home", "Overview",
            "Record speech, get it transcribed, build a dataset and train "
            "your own model.", on_show=self.refresh_home, card=False)
        self._buttons(actions, ("Record radio", lambda: self.nb.select("radio"),
                                "Accent.TButton"),
                      ("Record my voice", lambda: self.nb.select("voice")),
                      side="right")
        area = ScrollArea(page, self.look, back="page")
        area.outer.pack(fill="both", expand=True)
        self.setup_card = self._card(area.inner, "Set-up")
        self.setup_rows = ttk.Frame(self.setup_card)
        self.setup_rows.pack(fill="x")
        self.home_notes = {key: self.tk.StringVar()
                           for key in ("audio", "audio_note")}
        self.home_start = ttk.Frame(area.inner, style="Page.TFrame")
        self.home_board = ttk.Frame(area.inner, style="Page.TFrame")
        self._build_home_start(self.home_start)
        self._build_home_board(self.home_board)

    def _build_home_start(self, grid):
        """What a newcomer sees: the ways to begin."""
        px, go = self.look.px, self.nb.select
        cards = (
            ("radio", "Record radio",
             "Pick stations, set how much audio you want and press Start.",
             "Choose stations", lambda: go("radio")),
            ("voice", "Record my own voice",
             "Speak into your microphone and get the transcript right away.",
             "Open recorder", lambda: go("voice")),
            ("dataset", "Import audio files",
             "Transcribe recordings, podcasts or videos you already have.",
             "Choose files", lambda: (go("voice"), self.import_audio())),
            ("models", "Choose a model",
             "The free one on this computer, or ElevenLabs, Deepgram, "
             "OpenRouter and others.", "Open models", lambda: go("models")),
            ("transcripts", "Check transcripts",
             "Listen, correct and approve. Doubtful clips are marked.",
             "Open transcripts", lambda: go("transcripts")),
            ("train", "Train a model",
             "Teach a model your speech, or give it your voice.",
             "Set up training", lambda: go("train")),
        )
        for n, (picture_name, title, text, label, command) in enumerate(cards):
            card = self._card(grid)
            card.grid(row=n // 3, column=n % 3, sticky="nsew",
                      padx=(0 if n % 3 == 0 else px(12), 0), pady=(0, px(12)))
            grid.columnconfigure(n % 3, weight=1, uniform="cards")
            self._icon_label(card, picture_name, 26).pack(anchor="w")
            self.ttk.Label(card, text=title, style="Head.TLabel").pack(
                anchor="w", pady=(px(8), px(2)))
            self._note(card, text).pack(fill="x")
            self.ttk.Button(card, text=label, command=command,
                            style="Accent.TButton" if n < 2 else "TButton"
                            ).pack(anchor="w", side="bottom",
                                   pady=(px(12), 0))

    def _build_home_board(self, board):
        """What there is so far, and what needs attention."""
        ttk, px = self.ttk, self.look.px
        for column in range(12):
            board.columnconfigure(column, weight=1, uniform="board")

        def place(card, row, column, span):
            card.grid(row=row, column=column, columnspan=span, sticky="nsew",
                      padx=(px(12) if column else 0, 0), pady=(0, px(12)))
            return card

        hero = place(self._card(board), 0, 0, 7)
        words = ttk.Frame(hero)
        words.pack(side="left", fill="y", padx=(0, px(22)))
        ttk.Label(words, text="Recorded audio", style="Muted.TLabel").pack(
            anchor="w")
        ttk.Label(words, textvariable=self.home_notes["audio"],
                  style="Hero.TLabel").pack(anchor="w", pady=(px(4), px(4)))
        ttk.Label(words, textvariable=self.home_notes["audio_note"],
                  style="Muted.TLabel", justify="left").pack(anchor="w")
        plot = ttk.Frame(hero)
        plot.pack(side="left", fill="both", expand=True)
        ttk.Label(plot, text="Last 14 days", style="Muted.TLabel").pack(
            anchor="w")
        self.days_chart = Chart(plot, self.look, 112)

        four = place(ttk.Frame(board, style="Page.TFrame"), 0, 7, 5)
        self.home_tiles = {}
        for n, (key, caption, sign, ink, page) in enumerate((
                ("check", "Need checking", "alert", "warn", "check"),
                ("approved", "Approved", "tick", "ok", "transcripts"),
                ("clips", "Clips", "dataset", "muted", "dataset"),
                ("stations", "Stations switched on", "radio", "muted",
                 "stations"))):
            tile = self._card(four)
            tile.grid(row=n // 2, column=n % 2, sticky="nsew",
                      padx=(px(12) if n % 2 else 0, 0),
                      pady=(px(12) if n > 1 else 0, 0))
            four.columnconfigure(n % 2, weight=1, uniform="four")
            four.rowconfigure(n // 2, weight=1, uniform="four")
            self._icon_label(tile, sign, 20, ink).pack(side="right",
                                                       anchor="n")
            ttk.Label(tile, text=caption, style="Muted.TLabel").pack(
                anchor="w")
            self.home_tiles[key] = self.tk.StringVar(value="0")
            ttk.Label(tile, textvariable=self.home_tiles[key],
                      style="TileValue.TLabel").pack(anchor="w",
                                                     pady=(px(2), 0))
            go = (self._open_check_list if page == "check"
                  else lambda p=page: self.nb.select(p))
            for part in (tile, *tile.winfo_children()):
                part.bind("<Button-1>", lambda e, go=go: go())
                part.configure(cursor="hand2")

        state = place(self._card(board, "Clips by status"), 1, 0, 5)
        self.state_chart = Chart(state, self.look, 164)
        spoken = place(self._card(board, "Usable audio by language"), 1, 5, 7)
        self.language_chart = Chart(spoken, self.look, 164)

        todo = place(self._card(board), 2, 0, 12)
        head = ttk.Frame(todo)
        head.pack(fill="x", pady=(0, px(8)))
        self.todo_title = self.tk.StringVar()
        ttk.Label(head, textvariable=self.todo_title,
                  style="Head.TLabel").pack(side="left")
        self._buttons(head, ("Show all", self._open_check_list,
                             "Link.TButton"), side="right")
        self.todo_tree = self._table(todo, (
            ("station", "Station", 170), ("lang", "Heard", 144),
            ("dur", "Length", 60, "center"), ("text", "Transcript", 0)),
            height=8, first=("Status", 170))
        self.todo_tree.bind("<Double-1>", self._open_clip_from)

    def _icon_label(self, parent, name, size, ink="accent_ink"):
        """An icon that follows the theme."""
        label = self.ttk.Label(parent)

        def paint():
            label.image = icon(self.root, name, self.look.px(size), UI[ink])
            label.configure(image=label.image)
        self.look.paint(paint)
        return label

    def _ready(self, profile) -> bool:
        return bool(profile) and profile_ready(self.base_args, profile)

    def refresh_home(self):
        ttk, px = self.ttk, self.look.px
        for child in self.setup_rows.winfo_children():
            child.destroy()
        found = find_ffmpeg(self.base_args.ffmpeg)
        if found:
            self.base_args.ffmpeg = found
        active = self._active_profile()
        ready = [p for p in self.profiles if self._ready(p)]
        on = sum(1 for s in self.stations if s.get("enabled", True))
        lines = [
            (bool(found), "FFmpeg is installed" if found else
             "FFmpeg is missing. RaDUO needs this free tool to record and "
             "convert audio.", None if found else
             ("Install FFmpeg", self.install_ffmpeg)),
            (self._ready(active),
             f"Transcribing with {active['label']}" if self._ready(active) else
             f"{active['label']} is not ready yet, but {ready[0]['label']} is"
             if ready and active else
             "No speech-to-text model is ready. Get the free one, or add an API "
             "key from any provider.",
             ("Change", lambda: self.nb.select("models"))
             if self._ready(active) or ready else
             ("Get the free model", self.get_free_model)),
            (on > 0, f"{on:,} radio stations are switched on",
             ("Manage", lambda: self.nb.select("stations"))),
        ]
        for n, (good, text, button) in enumerate(lines):
            ttk.Label(self.setup_rows, text="\u2713" if good else "!",
                      style="Ok.TLabel" if good else "Warn.TLabel",
                      width=2).grid(row=n, column=0, sticky="w")
            ttk.Label(self.setup_rows, text=text).grid(row=n, column=1,
                                                       sticky="w", pady=px(3))
            if button:
                ttk.Button(self.setup_rows, text=button[0], command=button[1],
                           style="Link.TButton" if good else "Accent.TButton"
                           ).grid(row=n, column=2, sticky="e", padx=(px(12), 0))
        self.setup_rows.columnconfigure(1, weight=1)
        # a newcomer sees how to begin; later only what is wrong is shown
        space = {"fill": "x", "pady": (0, px(12))}
        for part in (self.setup_card, self.home_start, self.home_board):
            part.pack_forget()
        if not self.any_clips or not all(good for good, _, _ in lines):
            self.setup_card.pack(**space)
        (self.home_board if self.any_clips else self.home_start).pack(fill="x")

    def _show_board(self, rows: list) -> None:
        """Fill the numbers, charts and list of the Home page."""
        states = {state: 0 for state in STATES}
        for row in rows:
            states[clip_state(row)] += 1
        total = sum(float(r.get("duration_sec") or 0) for r in rows)
        usable = sum(float(r.get("duration_sec") or 0) for r in rows
                     if r.get("keep") and r.get("text"))
        self.home_notes["audio"].set(fmt_time(total))
        self.home_notes["audio_note"].set(
            f"{fmt_time(usable)} usable for training\n"
            f"{len(rows):,} clips from "
            f"{len({r.get('station_id') for r in rows}):,} sources")
        for key, value in (
                ("check", states["check"]), ("approved", states["approved"]),
                ("clips", len(rows)),
                ("stations", sum(1 for s in self.stations
                                 if s.get("enabled", True)))):
            self.home_tiles[key].set(f"{value:,}")
        self.state_chart.parts(list(states.items()))
        self.language_chart.ranking(self._shares(rows, "station_language", 6))

        today = datetime.now(timezone.utc).date()
        days = {}
        for row in rows:
            day = str(row.get("recorded_at_utc") or "")[:10]
            length, count = days.get(day, (0.0, 0))
            days[day] = (length + float(row.get("duration_sec") or 0),
                         count + 1)
        columns = []
        for back in range(13, -1, -1):
            day = today - timedelta(days=back)
            length, count = days.get(day.isoformat(), (0.0, 0))
            name = f"{day.day} {day:%b}"
            columns.append((name, length, f"{name}: {fmt_time(length)}, "
                                          f"{count:,} clips"))
        self.days_chart.days(columns)

        doubtful = [r for r in rows if clip_state(r) in ("check", "failed")]
        self.todo_title.set("Clips to check" if doubtful else "Latest clips")
        self.todo_tree.delete(*self.todo_tree.get_children())
        for row in list(reversed(doubtful or rows))[:8]:
            text, picture_, values, _ = self._transcript_view(row)
            self.todo_tree.insert("", "end", iid=row["id"], text=text,
                                  image=picture_, values=(
                values["station"], values["lang"], values["dur"],
                values["text"]))

    @staticmethod
    def _shares(rows: list, key: str, most: int) -> list:
        """Bars for Chart.ranking: usable audio per group, largest first."""
        groups = sorted((g for g in _agg(rows, key) if g["usable_hours"] > 0),
                        key=lambda g: -g["usable_hours"])
        total = sum(g["usable_hours"] for g in groups) or 1
        # folding a single group into "others" would only hide its name
        cut = most if len(groups) <= most else most - 1
        bars = [(group_name(g[key]), g["usable_hours"] * 3600, g["segments"])
                for g in groups[:cut]]
        rest = groups[cut:]
        if rest:
            bars.append((f"{len(rest)} others",
                         sum(g["usable_hours"] for g in rest) * 3600,
                         sum(g["segments"] for g in rest)))
        return [(name, sec, fmt_time(sec),
                 f"{name}: {fmt_time(sec)}, {sec / 36 / total:.0f}% of the "
                 f"usable audio, {count:,} clips") for name, sec, count in bars]

    def _open_check_list(self):
        self.tr_filter.set("")
        self.tr_language.set("All languages")
        self.tr_view.set("Needs checking")
        self.nb.select("transcripts")
        self.reload_transcripts()

    def _open_clip_from(self, event):
        """Open the double-clicked clip of another list on Transcripts."""
        chosen = event.widget.selection()
        if not chosen:
            return
        self.tr_filter.set("")
        self.tr_language.set("All languages")
        self.tr_view.set("All clips")
        self.nb.select("transcripts")
        self.reload_transcripts(show=chosen[0])

    def install_ffmpeg(self):
        """Fetch FFmpeg with one click; nothing is installed system-wide."""
        import webbrowser
        from tkinter import messagebox
        build = ffmpeg_build()
        if self.busy:
            return
        if not build:
            if messagebox.askokcancel(
                    "Install FFmpeg", "There is no ready-made FFmpeg for this "
                    "computer. Open the FFmpeg download page?",
                    parent=self.root):
                webbrowser.open("https://ffmpeg.org/download.html")
            return
        if not messagebox.askyesno(
                "Install FFmpeg",
                f"FFmpeg is the free tool that records and converts audio.\n\n"
                f"Download it now ({build[1] / 1e6:,.0f} MB)? It is kept in your "
                f"own user folder:\n{user_data_dir() / 'ffmpeg'}",
                parent=self.root):
            return

        def done(error):
            self.refresh_home()
            if error and not isinstance(error, Cancelled):
                messagebox.showwarning(
                    "FFmpeg is not ready", f"{error}\n\nPress the button again "
                    "to continue where it stopped.", parent=self.root)

        DownloadWindow(self, "Downloading FFmpeg", get_ffmpeg, done)

    # -- the free model ------------------------------------------------
    def get_free_model(self):
        """Download the free local model, or switch to another size of it."""
        from tkinter import messagebox
        if self.busy or self.engine or self.launching:
            messagebox.showinfo("One moment", "Wait until the current work has "
                                "finished.", parent=self.root)
            return
        mine = next((p for p in self.profiles if p["kind"] == "local"), None)
        size = FreeModelDialog(
            self.root, self.look, mine["model"] if mine
            and mine["model"] in LOCAL_MODELS else "small").result
        if not size:
            return

        def work(progress, stop):
            install_local_engine()
            get_local_model(size, progress, stop)

        def done(error):
            if error:
                self.refresh_profiles()
                if not isinstance(error, Cancelled):
                    messagebox.showwarning(
                        "The free model is not ready", f"{error}\n\nTry again "
                        "to continue where it stopped.", parent=self.root)
                return
            self._use_free_model(size)

        if local_model_problem(size):
            DownloadWindow(self, "Downloading the free model", work, done)
        else:
            self._use_free_model(size)

    def _use_free_model(self, size: str):
        had_one = any(self._ready(p) for p in self.profiles
                      if p["kind"] != "local")
        mine = next((p for p in self.profiles if p["kind"] == "local"), None)
        if mine:
            mine["model"] = size
        else:
            mine = local_profile(size)
            # the first model that is ready is the one RaDUO starts with
            self.profiles.insert(len(self.profiles) if had_one else 0, mine)
            self.profiles = normalize_profiles(self.profiles, "free model")
            mine = next(p for p in self.profiles if p["kind"] == "local")
        self.profile_var.set(mine["label"])
        self.profile_tests.pop(mine["id"], None)
        self._autosave_models(f"model '{mine['label']}'")
        self.refresh_profiles()
        self.refresh_home()
        log(f"transcribing with '{mine['label']}', size {size}")

    # -- radio ---------------------------------------------------------
    def _build_radio_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "radio", "Radio", "Record radio",
            "Every clip is saved first and transcribed while recording goes on.",
            card=False)
        self.stop_btn, self.start_btn = self._buttons(
            actions, ("Stop", self.stop_collection),
            ("Start recording", self.start_collection, "Record.TButton"),
            side="right")
        self.stop_btn.configure(state="disabled")

        bar = ttk.Frame(page, style="Page.TFrame")
        bar.pack(fill="x", pady=(0, px(12)))
        self.radio_view = tk.StringVar(value="setup")
        for value, text in (("setup", "Set up"), ("live", "Live")):
            ttk.Radiobutton(bar, text=text, value=value,
                            variable=self.radio_view,
                            style="Switch.Toolbutton",
                            command=self._show_radio_view).pack(side="left")
        self.progress = ttk.Progressbar(bar, mode="determinate",
                                        length=px(240))
        self.progress.pack(side="left", padx=px(16))
        self.run_status = tk.StringVar(value="not running")
        ttk.Label(bar, textvariable=self.run_status,
                  style="Page.TLabel").pack(side="left")

        self.radio_setup = ttk.Frame(page, style="Page.TFrame")
        self.radio_live = ttk.Frame(page, style="Page.TFrame")
        self._build_radio_setup(self.radio_setup)
        self._build_radio_live(self.radio_live)
        self._show_radio_view()

    def _show_radio_view(self):
        show, hide = self.radio_setup, self.radio_live
        if self.radio_view.get() == "live":
            show, hide = hide, show
        hide.pack_forget()
        show.pack(fill="both", expand=True)

    def _build_radio_setup(self, parent):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        card = self._card(parent)
        card.pack(side="left", fill="y")
        area = ScrollArea(card, self.look, width=366)
        area.outer.pack(fill="both", expand=True)
        left = ttk.Frame(area.inner)
        left.pack(fill="both", expand=True, padx=(0, px(6)))

        ttk.Label(left, text="How much audio", style="Head.TLabel").pack(
            anchor="w")
        dur = ttk.Frame(left)
        dur.pack(anchor="w", pady=(px(4), 0))
        self.hours_var = tk.StringVar(value="1")
        self.minutes_var = tk.StringVar(value="0")
        ttk.Spinbox(dur, from_=0, to=999, width=5, textvariable=self.hours_var,
                    command=self._update_target_hint).pack(side="left")
        ttk.Label(dur, text="hours").pack(side="left", padx=(px(4), px(10)))
        ttk.Spinbox(dur, from_=0, to=59, width=4, textvariable=self.minutes_var,
                    increment=5,
                    command=self._update_target_hint).pack(side="left")
        ttk.Label(dur, text="minutes").pack(side="left", padx=(px(4), 0))
        self.unlimited = tk.BooleanVar(value=False)
        ttk.Checkbutton(left, text="Keep going until I press Stop",
                        variable=self.unlimited,
                        command=self._update_target_hint).pack(
            anchor="w", pady=(px(4), 0))
        for var in (self.hours_var, self.minutes_var):
            var.trace_add("write", lambda *a: self._update_target_hint())
        self.target_hint = tk.StringVar()
        self._note(left, variable=self.target_hint).pack(fill="x")

        ttk.Label(left, text="Clip length", style="Head.TLabel").pack(
            anchor="w", pady=(px(14), px(2)))
        self.clip_mode = tk.StringVar(value="auto")
        for value, text in (("auto", "Mixed: mostly 20 to 40 s, some up to "
                                     "3 min"),
                            ("training", "Short: 8 to 22 s, best for training "
                                         "a model")):
            ttk.Radiobutton(left, variable=self.clip_mode, value=value,
                            text=text, command=self._update_clip_hint).pack(
                anchor="w", pady=1)
        rnd = ttk.Frame(left)
        rnd.pack(anchor="w")
        ttk.Radiobutton(rnd, text="Between", variable=self.clip_mode,
                        value="random",
                        command=self._update_clip_hint).pack(side="left")
        self.min_sec = tk.StringVar(value="20")
        self.max_sec = tk.StringVar(value="180")
        ttk.Spinbox(rnd, from_=5, to=600, width=4, increment=5,
                    textvariable=self.min_sec,
                    command=self._update_clip_hint).pack(side="left",
                                                         padx=px(6))
        ttk.Label(rnd, text="and").pack(side="left")
        ttk.Spinbox(rnd, from_=5, to=600, width=4, increment=5,
                    textvariable=self.max_sec,
                    command=self._update_clip_hint).pack(side="left",
                                                         padx=px(6))
        ttk.Label(rnd, text="seconds").pack(side="left")
        for var in (self.min_sec, self.max_sec):
            var.trace_add("write", lambda *a: self._update_clip_hint())
        self.clip_hint = tk.StringVar()
        self._note(left, variable=self.clip_hint).pack(fill="x")

        ttk.Label(left, text="Transcribe with", style="Head.TLabel").pack(
            anchor="w", pady=(px(14), px(4)))
        self.profile_var = tk.StringVar()
        self.profile_combo = ttk.Combobox(left, textvariable=self.profile_var,
                                          state="readonly")
        self.profile_combo.pack(fill="x")
        self.profile_combo.bind("<<ComboboxSelected>>",
                                lambda e: self.refresh_profiles())
        self.profile_hint = tk.StringVar()
        self._note(left, variable=self.profile_hint).pack(fill="x")
        row = ttk.Frame(left)
        row.pack(fill="x", pady=(px(4), 0))
        self._buttons(row, ("Test this model", self.test_active_profile),
                      ("Manage models", lambda: self.nb.select("models")))

        ttk.Label(left, text="Ask more models about the same clip",
                  style="Head.TLabel").pack(anchor="w", pady=(px(14), px(4)))
        self.also_button = ttk.Menubutton(left, text="None")
        self.also_button.pack(anchor="w")
        self.also_menu = tk.Menu(self.also_button, tearoff=False)
        self.also_button.configure(menu=self.also_menu)
        self._note(left, "RaDUO keeps every answer, picks the one most models "
                         "agree on and marks clips where they disagree. Each "
                         "extra model costs one more request per clip.").pack(
            fill="x", pady=(px(2), 0))

        more = ttk.Frame(left)

        def toggle():
            shown = bool(more.winfo_manager())
            if shown:
                more.pack_forget()
            else:
                more.pack(fill="x")
            button.configure(text="\u25b8 More options" if shown
                             else "\u25be More options")

        button = ttk.Button(left, text="\u25b8 More options", command=toggle,
                            style="Link.TButton")
        button.pack(anchor="w", pady=(px(12), px(2)))
        self.recover_var = tk.BooleanVar(value=True)
        self.preflight_var = tk.BooleanVar(value=True)
        self.drop_empty_var = tk.BooleanVar(value=False)
        self.resume_var = tk.BooleanVar(value=False)
        for var, text in (
                (self.recover_var, "Repair empty and cut-off transcripts"),
                (self.preflight_var, "Check every stream before starting"),
                (self.drop_empty_var, "Delete clips without speech"),
                (self.resume_var, "Count audio I already have towards the "
                                  "target")):
            ttk.Checkbutton(more, text=text, variable=var).pack(anchor="w",
                                                                pady=1)
        stamp = ttk.Frame(more)
        stamp.pack(anchor="w", pady=(px(4), 0))
        ttk.Label(stamp, text="Word timings").pack(side="left")
        self.word_timestamps_var = tk.StringVar(
            value=str(getattr(self.base_args, "word_timestamps", "auto")))
        ttk.Combobox(stamp, textvariable=self.word_timestamps_var, width=10,
                     state="readonly", values=WORD_TIMESTAMP_MODES).pack(
            side="left", padx=px(8))
        self._note(more, "auto asks for them and carries on without if the "
                         "model cannot; openai insists; off never asks.").pack(
            fill="x")

        self._build_station_picker(parent)

    def _build_station_picker(self, parent):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        pick = self._card(parent)
        pick.pack(side="left", fill="both", expand=True, padx=(px(12), 0))
        head = ttk.Frame(pick)
        head.pack(fill="x")
        ttk.Label(head, text="Stations", style="Head.TLabel").pack(side="left")
        self.pick_summary = tk.StringVar(value="0 selected")
        ttk.Label(head, textvariable=self.pick_summary,
                  style="Muted.TLabel").pack(side="left", padx=px(10))

        find = ttk.Frame(pick)
        find.pack(fill="x", pady=(px(6), px(6)))
        ttk.Label(find, text="Search").pack(side="left")
        self.pick_filter = tk.StringVar()
        self.pick_filter.trace_add("write", lambda *a: self.refresh_picker())
        # packed first, so that the search box gives way in a small window
        self._buttons(find, ("Untick all shown",
                             lambda: self._pick_set_all(False)),
                      ("Tick all shown", lambda: self._pick_set_all(True)),
                      side="right")
        ttk.Entry(find, textvariable=self.pick_filter, width=10).pack(
            side="left", fill="x", expand=True, padx=px(8))

        groups = ttk.Frame(pick)
        groups.pack(fill="x", pady=(0, px(8)))
        self.group_by = tk.StringVar(value="Language")
        gcombo = ttk.Combobox(groups, textvariable=self.group_by, width=9,
                              state="readonly", values=list(PICK_GROUP_FIELDS))
        gcombo.pack(side="left")
        gcombo.bind("<<ComboboxSelected>>",
                    lambda e: self._refresh_group_values())
        self.group_value = tk.StringVar()
        self.group_combo = ttk.Combobox(groups, textvariable=self.group_value,
                                        width=8, state="readonly")
        self._buttons(groups, ("Remove", lambda: self._pick_group("remove")),
                      ("Add", lambda: self._pick_group("add")),
                      ("Only these", lambda: self._pick_group("only")),
                      side="right")
        self.group_combo.pack(side="left", fill="x", expand=True, padx=px(8))

        self.pick_tree = self._table(pick, (
            ("pick", "", 34, "center"), ("name", "Name", 0),
            ("language", "Language", 88), ("country", "Country", 100),
            ("category", "Type", 70), ("test", "Last test", 106)),
            selectmode="extended")
        self.pick_tree.bind("<Button-1>", self._on_pick_click)
        self.pick_tree.bind("<space>", lambda e: self._toggle_pick_selection())
        self._tags(self.pick_tree, unpicked="-muted")
        self._note(pick, "Click a box to tick a station, or select rows and "
                         "press Space.").pack(fill="x", pady=(px(4), 0))

    def _build_radio_live(self, parent):
        px = self.look.px
        self.stat_vars = self._tiles(parent, (
            ("audio", "Recorded"), ("labelled", "Transcribed"),
            ("clips", "Clips"), ("queue", "Waiting"), ("empty", "No speech"),
            ("failed", "Failed"), ("eta", "Time left")))
        self.stat_vars["rate"] = self.tk.StringVar()
        self.stat_vars["disk"] = self.tk.StringVar()
        listing = self._card(parent)
        listing.pack(fill="both", expand=True, pady=(px(12), 0))
        small = self.ttk.Frame(listing)
        small.pack(fill="x", pady=(0, px(10)))
        for text, key in (("Speed", "rate"), ("On disk", "disk")):
            self.ttk.Label(small, text=text, style="Muted.TLabel").pack(
                side="left")
            self.ttk.Label(small, textvariable=self.stat_vars[key]).pack(
                side="left", padx=(px(5), px(18)))
        self._buttons(small, ("Watch the transcripts",
                              lambda: self.nb.select("transcripts")),
                      side="right")
        self.live_tree = self._table(listing, (
            ("station", "Station", 230), ("language", "Language", 95),
            ("cc", "", 44, "center"), ("phase", "Doing", 120),
            ("now", "Progress", 0), ("clips", "Clips", 60, "center"),
            ("labelled", "Transcribed", 90, "center"),
            ("last", "Last heard", 110)))
        self._tags(self.live_tree, rec="row_info", warn="row_busy")

    # -- own voice -----------------------------------------------------
    def _build_voice_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "voice", "My voice", "Record my voice",
            "Speak, stop, read the transcript. Clips join the same dataset as "
            "the radio recordings.", on_show=self._voice_shown, card=False)
        self._buttons(actions, ("Import audio files...", self.import_audio),
                      side="right")

        bar = ttk.Frame(page, style="Page.TFrame")
        bar.pack(fill="x", pady=(0, px(12)))
        self.voice_view = tk.StringVar(value="free")
        for value, text in (("free", "Speak freely"),
                            ("read", "Read sentences aloud")):
            ttk.Radiobutton(bar, text=text, value=value,
                            variable=self.voice_view,
                            style="Switch.Toolbutton",
                            command=self._show_voice_view).pack(side="left")
        self.voice_about = tk.StringVar()
        ttk.Label(bar, textvariable=self.voice_about, style="Page.TLabel").pack(
            side="left", padx=px(14))
        self.reading = self._card(page)
        self._build_reading(self.reading)

        form = self.voice_form = self._card(page)
        form.pack(fill="x")
        self.voice_name = tk.StringVar(value=self.settings.get(
            "speaker") or "My voice")
        self.voice_lang = tk.StringVar(value=AUTO_LANGUAGE)
        self.voice_mic = tk.StringVar()
        self.mics = []
        fields = ttk.Frame(form)
        fields.pack(fill="x")
        for n, text in enumerate(("Who is speaking", "Language", "Microphone")):
            ttk.Label(fields, text=text, style="Muted.TLabel").grid(
                row=0, column=n, sticky="w")
        ttk.Entry(fields, textvariable=self.voice_name, width=22).grid(
            row=1, column=0, sticky="w", padx=(0, px(14)))
        names = sorted({name for name, _ in LANG_PROFILES.values()}
                       | set(LANG_EXPECT))
        ttk.Combobox(fields, textvariable=self.voice_lang, width=18,
                     values=[AUTO_LANGUAGE] + names).grid(
            row=1, column=1, sticky="w", padx=(0, px(14)))
        self.mic_combo = ttk.Combobox(fields, textvariable=self.voice_mic,
                                      width=20, state="readonly")
        self.mic_combo.grid(row=1, column=2, sticky="ew")
        fields.columnconfigure(2, weight=1)
        ttk.Button(fields, text="Look again", command=self.find_mics).grid(
            row=1, column=3, padx=(px(8), 0))

        run = ttk.Frame(form)
        run.pack(fill="x", pady=(px(14), 0))
        self.mic_btn = ttk.Button(run, text="Record", style="Record.TButton",
                                  command=self.toggle_mic, width=20)
        self.mic_btn.pack(side="left")
        self.mic_time = tk.StringVar(value="0:00")
        ttk.Label(run, textvariable=self.mic_time, style="Big.TLabel",
                  width=6, anchor="e").pack(side="left", padx=px(12))
        meter = ttk.Frame(run)
        meter.pack(side="left", fill="x", expand=True)
        self.mic_level = ttk.Progressbar(meter, mode="determinate", maximum=100)
        self.mic_level.pack(fill="x")
        self.mic_status = tk.StringVar(value="Press Record and speak normally.")
        self._note(meter, variable=self.mic_status).pack(fill="x",
                                                         pady=(px(3), 0))

        listing = self._card(page, "Your recordings")
        listing.pack(fill="both", expand=True, pady=(px(12), 0))
        self.voice_tree = self._table(listing, (
            ("time", "Recorded (UTC)", 130), ("who", "Speaker", 130),
            ("lang", "Language", 90), ("dur", "Length", 60, "center"),
            ("text", "Transcript", 0)))
        self.voice_tree.bind("<Double-1>", self._open_clip_from)
        self._note(listing, "Double-click a recording to listen, correct or "
                         "approve it.").pack(fill="x", pady=(px(4), 0))
        self._show_voice_view()

    def _build_reading(self, card):
        """One sentence at a time in large type."""
        ttk, tk, px = self.ttk, self.tk, self.look.px
        self.sentence_sets = {
            group_name(path.stem): path for path in sorted(
                resource_path("assets/sentences").glob("*.txt"))}
        self.sentences, self.read_already = [], set()
        self.sentence_at, self.export_later = 0, None
        head = ttk.Frame(card)
        head.pack(fill="x")
        ttk.Label(head, text="Sentences", style="Muted.TLabel").pack(
            side="left", padx=(0, px(8)))
        self.sentence_set = tk.StringVar(
            value=next(iter(self.sentence_sets), ""))
        self.sentence_combo = ttk.Combobox(
            head, textvariable=self.sentence_set, width=22, state="readonly",
            values=[*self.sentence_sets, "My own text file..."])
        self.sentence_combo.pack(side="left")
        self.sentence_combo.bind("<<ComboboxSelected>>",
                                 lambda e: self._choose_sentences())
        self._buttons(head, ("Skip", lambda: self._next_sentence(1)),
                      ("Back", lambda: self._next_sentence(-1)), side="right")
        self.sentence_count = tk.StringVar()
        ttk.Label(head, textvariable=self.sentence_count,
                  style="Muted.TLabel").pack(side="right", padx=px(12))
        self.sentence = tk.StringVar()
        label = ttk.Label(card, textvariable=self.sentence, justify="center",
                          anchor="center", style="Read.TLabel",
                          padding=(px(20), px(16)))
        label.bind("<Configure>", lambda e: label.configure(
            wraplength=max(200, e.width - px(44))))
        label.pack(fill="x")

    def _show_voice_view(self):
        if self.mic:                          # finish the take first
            self.voice_view.set("free" if self.voice_view.get() == "read"
                                else "read")
            return
        reading = self.voice_view.get() == "read"
        self.reading.pack_forget()
        if reading:
            self.reading.pack(fill="x", pady=(0, self.look.px(12)),
                              before=self.voice_form)
            self.voice_about.set("Best for training: the text is already right, "
                                 "so no model is needed")
            if not self.sentences:
                self._choose_sentences()
        else:
            self.voice_about.set("Say anything, a model writes it down")
        if not self.mic:
            self.mic_status.set(
                "Press Record, read the sentence, then stop." if reading else
                "Press Record and speak normally.")

    def _choose_sentences(self):
        from tkinter import filedialog, messagebox
        name, path = self.sentence_set.get(), None
        if name in self.sentence_sets:
            path = self.sentence_sets[name]
        else:
            chosen = filedialog.askopenfilename(
                parent=self.root, title="A text file with one sentence per line",
                filetypes=[("Text", "*.txt"), ("All files", "*.*")])
            if chosen:
                path = Path(chosen)
        try:
            found = read_sentence_file(path) if path else []
        except OSError as exc:
            messagebox.showwarning("Cannot open it", str(exc), parent=self.root)
            found, path = [], None
        if path and not found:
            messagebox.showinfo("No sentences", "The file needs one sentence per "
                                "line, each up to 300 characters.",
                                parent=self.root)
        if not found:
            # go back to the list that was shown before
            shown = getattr(self, "sentences_from", "")
            self.sentence_set.set(shown)
            return
        if name not in self.sentence_sets:
            name = path.name
            self.sentence_sets[name] = path
            self.sentence_combo.configure(values=[
                *self.sentence_sets, "My own text file..."])
            self.sentence_set.set(name)
        elif path.parent == resource_path("assets/sentences"):
            self.voice_lang.set(path.stem)
        self.sentences, self.sentences_from = found, name
        self._sentences_read()
        self.sentence_at = -1
        self._next_sentence(1)

    def _sentences_read(self):
        """Which sentences this speaker has recorded before."""
        mine = own_station(self.voice_name.get()).id
        self.read_already = {
            r.get("text_original") or r.get("text") for r in dedupe_rows(
                read_manifest(self.outdir / "metadata.jsonl"))
            if r.get("source") == READ_ALOUD and r.get("station_id") == mine
            and r.get("keep")}

    def _next_sentence(self, step: int):
        """Go forward to the next unread sentence, or simply one back."""
        if not self.sentences or self.mic:
            return
        total, at = len(self.sentences), self.sentence_at
        for _ in range(total):
            at = (at + step) % total
            if step < 0 or self.sentences[at] not in self.read_already:
                break
        self.sentence_at = at
        done = sum(text in self.read_already for text in self.sentences)
        self.sentence_count.set(f"{done} of {total} read")
        self.sentence.set("All sentences are read. Choose another list, or your "
                          "own text file." if done == total and step > 0
                          else self.sentences[at])

    def _save_sentence(self, pcm: bytes):
        """Keep what was just read, then show the next sentence."""
        problem = take_problem(pcm)
        text = self.sentences[self.sentence_at]
        if problem:
            self.mic_status.set(problem)
            return
        language = self.voice_lang.get().strip()
        station = own_station(self.voice_name.get(),
                              "unknown" if language in ("", AUTO_LANGUAGE)
                              else language)
        args = self._collect_args("record")
        self._set_busy(True, "Saving")

        def work():
            error = None
            try:
                add_read_sentence(args, pcm, station, text)
            except Exception as exc:                        # noqa: BLE001
                error = exc
                log(f"could not save the sentence: {exc}")

            def finish():
                self._set_busy(False)
                if error:
                    self.mic_status.set(f"Not saved: {error}")
                    return
                self.read_already.add(text)
                self._next_sentence(1)
                self.mic_status.set("Saved. Read the next one, or press Back to "
                                    "read the last one again.")
                self.refresh_voice()
                self.refresh_dataset()
                # the table files can wait until the reading pauses
                if self.export_later:
                    self.root.after_cancel(self.export_later)
                self.export_later = self.root.after(20000, self._export_now)
            self.post(finish)

        self._thread(work)

    def _export_now(self):
        self.export_later = None
        self._thread(self._export_quietly)

    # -- transcripts ---------------------------------------------------
    def _build_transcripts_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "transcripts", "Transcripts", "Transcripts",
            "Select a clip, listen, correct the text and approve it.",
            on_show=self.reload_transcripts, card=False)
        self._menu(actions, "Clean up", (
            ("Remove failed and pending rows...", self.purge_unusable_rows),
        )).pack(side="right")
        self.ttk.Button(actions, text="Export now",
                        command=self.rebuild_exports).pack(
            side="right", padx=px(6))

        # the editor is packed first so a small window shrinks the list instead
        detail = self._card(page)
        detail.pack(side="bottom", fill="x", pady=(px(12), 0))
        self.detail_title = tk.StringVar(value="Select a clip above")
        head = ttk.Frame(detail)
        head.pack(fill="x")
        ttk.Label(head, textvariable=self.detail_title,
                  style="Head.TLabel").pack(side="left")
        self.edit_status = tk.StringVar(value="")
        self._buttons(head, ("Save language", self.save_language),
                      side="right")
        self._lang_choices = language_choices()
        self.detail_lang = tk.StringVar()
        self.detail_lang_combo = ttk.Combobox(
            head, textvariable=self.detail_lang, width=20, state="readonly",
            values=[display for display, _ in self._lang_choices])
        self.detail_lang_combo.pack(side="right")
        ttk.Label(head, text="Language", style="Muted.TLabel").pack(
            side="right", padx=px(6))
        ttk.Label(head, textvariable=self.edit_status,
                  style="Good.TLabel").pack(side="right", padx=px(12))
        self.detail_meta = tk.StringVar(value="")
        self._note(detail, variable=self.detail_meta).pack(fill="x")
        self.player = Player(self.base_args.ffmpeg)
        self.heard, self.word_spots = {}, []      # clip in the player, its words
        self.play_later = None
        row = ttk.Frame(detail)
        row.pack(fill="x", pady=(px(6), 0))
        self.play_btn = ttk.Button(row, text="Play", command=self.toggle_play,
                                   width=7, state="disabled")
        self.play_btn.pack(side="left", padx=(0, px(10)))
        self.play_speed = tk.StringVar(value="1x")
        speed = ttk.Combobox(row, textvariable=self.play_speed, width=5,
                             state="readonly",
                             values=["0.75x", "1x", "1.25x", "1.5x", "2x"])
        speed.pack(side="right")
        speed.bind("<<ComboboxSelected>>", self._speed_chosen)
        self.play_time = tk.StringVar(value="0:00 / 0:00")
        ttk.Label(row, textvariable=self.play_time, style="Muted.TLabel",
                  width=11, anchor="center").pack(side="right", padx=px(6))
        self.wave = Waveform(row, self.look, 38, self._seek)
        self.wave.message = "Select a clip to see and hear it"
        self.wave.canvas.pack(side="left", fill="x", expand=True)
        self.detail_text = tk.Text(
            detail, height=4, wrap="word", font=self.look.font(1), undo=True,
            relief="flat", highlightthickness=1, padx=px(8), pady=px(6))
        self._paper(self.detail_text)
        self.detail_text.pack(fill="x", pady=(px(6), px(8)))
        self.detail_text.bind("<<Modified>>", self._on_detail_modified)
        self.look.paint(lambda: self.detail_text.tag_configure(
            "now", background=UI["accent"], foreground=UI["on_accent"]))
        for keys, action in (("<Control-space>", self.toggle_play),
                             ("<Control-Return>", self.approve_transcript)):
            self.detail_text.bind(keys, lambda e, do=action: (do(), "break")[1])

        btns = ttk.Frame(detail)
        btns.pack(fill="x")
        self.save_btn, _, _ = self._buttons(
            btns, ("Save correction", self.save_transcript),
            ("Approve, next", self.approve_transcript, "Accent.TButton"),
            ("Exclude", lambda: self.set_keep(False)))
        self.save_btn.configure(state="disabled")
        self.compare_btn = ttk.Button(btns, text="Compare models",
                                      command=self.compare_models,
                                      state="disabled")
        self.compare_btn.pack(side="left", padx=(0, px(6)))
        self._menu(btns, "More", (
            ("Undo my typing", self.revert_transcript),
            ("Restore the model's text", self.restore_machine_transcript),
            ("Include in the dataset again", lambda: self.set_keep(True)),
            ("Copy the text", self.copy_selected), None,
            ("Open the audio in another program", self.play_selected))).pack(
            side="left")
        self.auto_play = tk.BooleanVar(value=bool(
            self.settings.get("auto_play")))
        ttk.Checkbutton(btns, text="Play a clip when I select it",
                        variable=self.auto_play, command=lambda: self._remember(
                            auto_play=self.auto_play.get())).pack(side="right")

        listing = self._card(page)
        listing.pack(fill="both", expand=True)
        bar = ttk.Frame(listing)
        bar.pack(fill="x", pady=(0, px(10)))
        self.bulk_button = self._menu(bar, "Bulk actions", (
            ("Approve", lambda: self.bulk("approve")),
            ("Exclude from the dataset", lambda: self.bulk("exclude")),
            ("Include in the dataset", lambda: self.bulk("include")), None,
            ("Ask more models about these clips...", self.ask_more_models),
            None,
            ("Select every clip on this page", self._select_page)))
        self.bulk_button.pack(side="left", padx=(0, px(14)))
        self.tr_view = tk.StringVar(value="All clips")
        self.tr_language = tk.StringVar(value="All languages")
        view = ttk.Combobox(bar, textvariable=self.tr_view, width=21,
                            state="readonly", values=list(TRANSCRIPT_VIEWS))
        self.tr_language_combo = ttk.Combobox(
            bar, textvariable=self.tr_language, width=15, state="readonly")
        for combo in (view, self.tr_language_combo):
            combo.pack(side="left", padx=(0, px(8)))
            combo.bind("<<ComboboxSelected>>",
                       lambda e: self.reload_transcripts())
        ttk.Label(bar, text="Search").pack(side="left", padx=(px(6), px(6)))
        self.tr_filter = tk.StringVar()
        ent = ttk.Entry(bar, textvariable=self.tr_filter, width=26)
        ent.pack(side="left")
        self.search_later = None

        def typed(*_):
            # wait for a pause in the typing; large datasets take a moment
            self._drop_search()
            self.search_later = self.root.after(300, self.reload_transcripts)

        self.tr_filter.trace_add("write", typed)
        foot = ttk.Frame(listing)
        foot.pack(side="bottom", fill="x", pady=(px(8), 0))
        self.tr_count = tk.StringVar(value="No clips")
        self.page_bar = ttk.Frame(foot)
        self.page_bar.pack(side="right")
        ttk.Label(foot, textvariable=self.tr_count,
                  style="Muted.TLabel").pack(side="right", padx=px(12))
        ttk.Label(foot, text="Space plays, Enter approves, Delete excludes. "
                             "Ctrl or Shift and click selects several.",
                  style="Muted.TLabel").pack(side="left")

        self.tr_page, self.tr_sort, self.tr_rows = 0, ("time", True), []
        self.tr_tree = self._table(listing, (
            ("time", "Recorded (UTC)", 126), ("station", "Station", 160),
            ("lang", "Heard", 144), ("dur", "Length", 62, "center"),
            ("models", "Models", 80, "center"), ("text", "Transcript", 0)),
            first=("Status", 178), selectmode="extended")
        for column in ("#0", "time", "station", "lang", "dur", "models",
                       "text"):
            self.tr_tree.heading(column, command=lambda c=column:
                                 self._sort_transcripts(c))
        self.tr_tree.bind("<Control-a>", lambda e: self._select_page())
        for keys, action in (
                ("<space>", self.toggle_play),
                ("<Return>", lambda: self._key_on_clips("approve")),
                ("<Delete>", lambda: self._key_on_clips("exclude"))):
            self.tr_tree.bind(keys, lambda e, do=action: (do(), "break")[1])
        self._tags(self.tr_tree, empty="-muted", dropped="-faint")
        self.tr_tree.bind("<<TreeviewSelect>>", self._show_transcript)

    # -- dataset -------------------------------------------------------
    def _build_dataset_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "dataset", "Dataset", "Dataset",
            "What you have so far, and how well it is balanced.",
            on_show=self.refresh_dataset, card=False)
        self._menu(actions, "Clean up", (
            ("Delete audio that cannot be used...",
             self.cleanup_unusable_audio),
            ("Look for interrupted recordings...",
             self.cleanup_interrupted_audio))).pack(side="right")
        self._menu(actions, "Open", (
            ("Dataset folder", self.open_outdir),
            ("Excel workbook", lambda: self.open_file("dataset.xlsx")),
            ("Readable CSV", lambda: self.open_file("dataset_readable.csv")),
            ("All models' answers", lambda: self.open_file("transcripts.csv")),
        )).pack(side="right", padx=px(6))
        self._buttons(actions, ("Export now", self.rebuild_exports,
                                "Accent.TButton"), side="right")
        self.ds_tiles = self._tiles(page, (
            ("clips", "Clips"), ("audio", "Audio"), ("usable", "Usable"),
            ("check", "Need checking"), ("empty", "No speech"),
            ("failed", "Failed or waiting")))
        card = self._card(page)
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        bar = ttk.Frame(card)
        bar.pack(fill="x", pady=(0, px(10)))
        self.ds_group = tk.StringVar(value="Language")
        for name in DATASET_GROUPS:
            ttk.Radiobutton(bar, text=name, value=name,
                            variable=self.ds_group, style="Switch.Toolbutton",
                            command=self.refresh_dataset).pack(side="left")
        self._buttons(bar,
                      ("Fix failed, empty and cut-off clips", self.run_retry),
                      ("Ask more models...", self.ask_more_models),
                      side="right")
        self.ds_verdict = tk.StringVar()
        ttk.Label(card, textvariable=self.ds_verdict,
                  style="Head.TLabel").pack(anchor="w", pady=(0, px(6)))
        plot = ttk.Frame(card)
        plot.pack(fill="x", pady=(0, px(12)))
        self.ds_chart = Chart(plot, self.look, 196)
        self.ds_summary = tk.StringVar(value="No dataset yet")
        self._note(card, variable=self.ds_summary).pack(
            side="bottom", fill="x", pady=(px(8), 0))
        self.ds_tree = self._table(card, (
            ("value", "Group", 0), ("clips", "Clips", 64, "center"),
            ("audio", "Audio", 100, "center"),
            ("usable", "Usable", 100, "center"),
            ("share", "Share", 62, "center"),
            ("parity", "Still needed", 100, "center"),
            ("labelled", "Transcribed", 90, "center"),
            ("empty", "No speech", 80, "center"),
            ("failed", "Failed", 62, "center"),
            ("detected", "Languages heard", 160)))
        self._tags(self.ds_tree, under="row_busy")

    # -- train ---------------------------------------------------------
    def _build_train_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "train", "Train a model", "Train a model",
            "Fine-tune an existing model on your dataset, or build your own.",
            on_show=self.refresh_train, card=False)
        self.train_stop, self.train_btn = self._buttons(
            actions, ("Stop", lambda: self._stop_job("train")),
            ("Start training", self.start_training, "Accent.TButton"),
            side="right")
        self.train_stop.configure(state="disabled")
        self._menu(actions, "More ways to train", (
            ("Train for free on Google Colab...", self.cloud_training),
            ("Bring in a finished model...", self.bring_model), None,
            ("Only make the training folder", self.prepare_training))).pack(
            side="right", padx=(px(6), 0))

        card = self._card(page)
        card.pack(side="left", fill="y")
        area = ScrollArea(card, self.look, width=400)
        area.outer.pack(fill="both", expand=True)
        left = ttk.Frame(area.inner)
        left.pack(fill="both", expand=True, padx=(0, px(8)))
        self.train_kind = tk.StringVar(value="stt")
        ttk.Label(left, text="What to build", style="Head.TLabel").pack(
            anchor="w")
        for value, text in (
                ("stt", "Speech to text: writes down what people say"),
                ("tts", "Text to speech: speaks with your own voice")):
            ttk.Radiobutton(left, text=text, value=value,
                            variable=self.train_kind,
                            command=self.refresh_train).pack(anchor="w", pady=1)

        ttk.Label(left, text="Clips to learn from", style="Head.TLabel").pack(
            anchor="w", pady=(px(14), px(4)))
        self.train_summary = tk.StringVar()
        self._note(left, variable=self.train_summary, style="TLabel").pack(
            fill="x")
        self.train_checked = tk.BooleanVar(value=False)
        ttk.Checkbutton(left, text="Only transcripts I approved",
                        variable=self.train_checked,
                        command=self.refresh_train).pack(anchor="w",
                                                         pady=(px(4), 0))
        self.train_language = tk.StringVar(value="All languages")
        self.train_language_combo = ttk.Combobox(
            left, textvariable=self.train_language, state="readonly", width=26)
        self.train_language_combo.bind("<<ComboboxSelected>>",
                                       lambda e: self.refresh_train())
        self.voice_box = ttk.Frame(left)
        ttk.Label(self.voice_box, text="Voice").grid(row=0, column=0,
                                                     sticky="w")
        self.train_voice = tk.StringVar()
        self.train_voice_combo = ttk.Combobox(
            self.voice_box, textvariable=self.train_voice, state="readonly",
            width=24)
        self.train_voice_combo.grid(row=0, column=1, sticky="w", padx=px(8))
        self.train_voice_combo.bind("<<ComboboxSelected>>",
                                    lambda e: self.refresh_train())
        self.voice_ok = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.voice_box, variable=self.voice_ok,
                        text="This is my voice, or the speaker agreed to have\n"
                             "a synthetic copy of it made").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(px(6), 0))

        self.train_start_label = ttk.Label(left, text="Starting point",
                                           style="Head.TLabel")
        self.train_start_label.pack(anchor="w", pady=(px(14), px(4)))
        self.train_scratch = tk.BooleanVar(value=False)
        ttk.Radiobutton(left, value=False, variable=self.train_scratch,
                        text="Fine-tune an existing model (recommended)",
                        command=self._update_train_hint).pack(anchor="w")
        self.train_base = tk.StringVar(value=list(STT_BASES)[1])
        self.train_base_combo = ttk.Combobox(
            left, textvariable=self.train_base, state="readonly",
            values=list(STT_BASES), width=44)
        self.train_base_combo.pack(anchor="w", padx=(px(20), 0), pady=px(4))
        ttk.Radiobutton(left, value=True, variable=self.train_scratch,
                        text="Build my own from zero",
                        command=self._update_train_hint).pack(anchor="w")
        self.train_hint = tk.StringVar()
        self._note(left, variable=self.train_hint).pack(fill="x",
                                                        pady=(px(4), 0))
        self.train_azure = tk.BooleanVar(value=False)
        ttk.Checkbutton(left, variable=self.train_azure,
                        text="Also make upload files for Azure").pack(
            anchor="w", pady=(px(12), 0))
        self._note(left, "For Azure Custom Speech or custom voice, if you "
                         "would rather train there.").pack(fill="x")

        right = self._card(page)
        right.pack(side="left", fill="both", expand=True, padx=(px(12), 0))
        row = ttk.Frame(right)
        row.pack(fill="x")
        self.train_state = tk.StringVar(value="Not started")
        ttk.Label(row, textvariable=self.train_state,
                  style="Head.TLabel").pack(side="left")
        self._buttons(row, ("Open folder", self.open_training_folder),
                      side="right")
        self.use_btn = ttk.Button(row, command=self.use_my_model,
                                  text="Use my model", state="disabled")
        self.use_btn.pack(side="right")
        self.train_log = self._console(right)
        self._train_print("What happens, and the training's progress, is shown "
                          "here.\n")
        self._help(right,
                   "Start training makes a folder with your clips, their "
                   "transcripts and the training program, installs PyTorch "
                   "into it on the first run (2 to 6 GB) and starts. Clips the "
                   "model never saw measure the result. An NVIDIA graphics "
                   "card makes this many times faster. No such card? Choose "
                   "More ways to train, then Google Colab.").pack(
            fill="x", pady=(px(6), 0))

    def _paper(self, text, back="bg", edge="line"):
        """Let a text box follow the theme."""
        self.look.paint(lambda: text.configure(
            background=UI[back], foreground=UI["text"],
            insertbackground=UI["text"], highlightbackground=UI[edge],
            highlightcolor=UI["accent"], selectbackground=UI["select"],
            selectforeground=UI["text"]))

    def _console(self, parent):
        """A read-only box for output."""
        px = self.look.px
        wrap = self.ttk.Frame(parent)
        wrap.pack(fill="both", expand=True, pady=(px(8), 0))
        text = self.tk.Text(wrap, wrap="word", font=self.look.font(-1, mono=True),
                            relief="flat", highlightthickness=1,
                            padx=px(10), pady=px(8), state="disabled",
                            width=20, height=8)
        self._paper(text, "soft", "border")
        bar = self.ttk.Scrollbar(wrap, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)
        return text

    # -- stations ------------------------------------------------------
    def _build_sources_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "stations", "Stations", "Radio stations",
            "Find, add and test the streams you can record from.")
        self._buttons(actions, ("Save changes", self.save_sources),
                      ("Add station", self.add_station),
                      ("Find stations...", self.discover_stations,
                       "Accent.TButton"), side="right")
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, px(6)))
        ttk.Label(bar, text="Search").pack(side="left")
        self.src_filter = tk.StringVar()
        self.src_filter.trace_add("write", lambda *a: self._fill_sources())
        ttk.Entry(bar, textvariable=self.src_filter, width=24).pack(
            side="left", padx=(px(6), px(12)))
        self._buttons(bar, ("Edit", self.edit_station),
                      ("Switch on / off", self.toggle_station),
                      ("Remove", self.remove_station))
        self._menu(bar, "Test streams", (
            ("Test selected", self.test_selected),
            ("Test all", self.test_all),
            ("Test untested", self.test_untested),
            ("Test failed again", self.test_failed), None,
            ("Clear results", self.clear_test_results))).pack(side="left")
        ttk.Button(bar, text="Undo changes",
                   command=self.reload_sources).pack(side="right")

        testbar = ttk.Frame(page)
        testbar.pack(fill="x", pady=(0, px(6)))
        self.test_progress = ttk.Progressbar(testbar, mode="determinate",
                                             length=px(200))
        self.test_progress.pack(side="left")
        self.test_status = tk.StringVar(value="no stream was tested yet")
        ttk.Label(testbar, textvariable=self.test_status,
                  style="Muted.TLabel").pack(side="left", padx=px(10))

        self.src_tree = self._table(page, (
            ("on", "On", 40, "center"), ("name", "Name", 210),
            ("language", "Language", 90), ("country", "Country", 110),
            ("region", "Region", 110), ("category", "Type", 76),
            ("test", "Last test", 170), ("url", "Stream address", 0)),
            selectmode="extended")
        for col in self.src_tree["columns"]:
            self.src_tree.heading(col,
                                  command=lambda c=col: self._sort_sources(c))
        self.src_tree.bind("<Button-1>", self._on_source_click)
        self.src_tree.bind("<Double-1>", self._on_source_double)
        self.sources_summary = tk.StringVar()
        self._note(page, variable=self.sources_summary).pack(
            fill="x", pady=(px(4), 0))

    # -- models --------------------------------------------------------
    def _build_models_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "models", "Models", "Speech-to-text models",
            "The free model on this computer, or an online service with your API "
            "key.", on_show=self.refresh_profiles,
            card=False)
        self._buttons(actions, ("Get the free model", self.get_free_model,
                                "Accent.TButton"),
                      ("Add model", self.add_profile), side="right")
        whole, page = page, self._card(page)
        page.pack(fill="both", expand=True)
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, px(6)))
        self._buttons(bar, ("Use this model", self.use_profile),
                      ("Test", self.test_selected_profile),
                      ("Edit", self.edit_profile),
                      ("Add API key", self.add_key_to_profile))
        self._menu(bar, "More", (
            ("Remove", self.remove_profile), None,
            ("Reload from file", self.reload_profiles),
            ("Save to file", self.save_profiles_to_disk))).pack(side="left")
        self.models_status = tk.StringVar(value="")
        self.model_tree = self._table(page, (
            ("use", "In use", 54, "center"), ("label", "Name", 222),
            ("ready", "Key", 165), ("model", "Model ID", 208),
            ("fallbacks", "If it fails, try", 106), ("test", "Last test", 96),
            ("endpoint", "Address", 0)), height=8)
        self.model_tree.bind("<Double-1>", lambda e: self.edit_profile())
        self.model_tree.tag_configure("active", font=self.look.font(0, "bold"))
        self._tags(self.model_tree, warning="row_busy")
        self._note(page, variable=self.models_status).pack(fill="x",
                                                           pady=(px(4), 0))

        page = self._card(whole, "Use a different model for one language")
        page.pack(fill="both", expand=True, pady=(px(12), 0))
        rbar = ttk.Frame(page)
        rbar.pack(fill="x", pady=(0, px(6)))
        self.route_lang = tk.StringVar()
        self.route_lang_combo = ttk.Combobox(rbar, textvariable=self.route_lang,
                                             width=16, state="readonly")
        self.route_lang_combo.pack(side="left")
        ttk.Label(rbar, text="goes to").pack(side="left", padx=px(8))
        self.route_model = tk.StringVar()
        self.route_model_combo = ttk.Combobox(rbar, textvariable=self.route_model,
                                              width=30, state="readonly")
        self.route_model_combo.pack(side="left", padx=(0, px(10)))
        self._buttons(rbar, ("Set", self.set_route),
                      ("Clear", self.clear_route),
                      ("Clear all", self.clear_all_routes))
        self.route_tree = self._table(page, (
            ("language", "Language", 130), ("stations", "Stations", 70,
                                            "center"),
            ("model", "Model used", 320), ("fallbacks", "If it fails, try", 0)),
            height=5)
        self._tags(self.route_tree, routed="row_info", default="-muted")
        self._help(page,
                   "Models and language rules are saved in source/models.json "
                   "as you change them. A typed API key is different: you are "
                   "asked once whether to write it into that plain-text file. "
                   "Naming an environment variable keeps the key off the disk. "
                   "\"Test\" records a few seconds from a live station and "
                   "sends them to the model, which can cost a little. For a "
                   "provider that is not listed, add a model and choose "
                   "'openai' if it offers /v1/audio/transcriptions.").pack(
            fill="x", pady=(px(6), 0))

    # -- API keys ------------------------------------------------------
    def _build_keys_page(self):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "keys", "API keys", "API keys",
            "Several keys per model take turns; a rejected key is skipped.")
        self._buttons(actions, ("Add key...", self.add_key_to_profile,
                                "Accent.TButton"), side="right")
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, px(6)))
        self._buttons(bar, ("Edit...", self.set_key_allowance_dialog),
                      ("Switch on again", self.enable_selected_key),
                      ("Reset usage", self.reset_selected_key),
                      ("Remove", self.remove_selected_key))
        self.keys_summary = tk.StringVar(value="no keys configured")
        ttk.Label(bar, textvariable=self.keys_summary,
                  style="Muted.TLabel").pack(side="right")
        self.keys_tree = self._table(page, (
            ("model", "Model", 190), ("key", "Key", 88),
            ("source", "From", 155), ("status", "Status", 70),
            ("doing", "Working on", 90), ("used", "Used", 86, "center"),
            ("limit", "Allowance", 82, "center"),
            ("left", "Left", 82, "center"), ("clips", "Clips", 48, "center"),
            ("audio", "Audio", 78, "center"), ("last", "Last used", 100),
            ("error", "Last error", 0)))
        self.keys_tree.bind("<Double-1>", self.set_key_allowance_dialog)
        self._tags(self.keys_tree, quota="row_busy", invalid="row_bad",
                   exhausted="row_bad")
        self._help(page,
                   "Set an allowance to match what you bought (minutes, audio "
                   "hours, clips, characters or estimated tokens) and the key "
                   "is retired once it is used up. A key that a provider "
                   "rejects is switched off at once; one that is over its "
                   "limit rests for a moment and is tried again. Usage is "
                   f"stored in {KEY_STATE_FILE} by a fingerprint of the key, "
                   "never the key itself.").pack(fill="x", pady=(px(6), 0))
        self.refresh_keys()

    # -- log and about -------------------------------------------------
    def _build_log_page(self, parent):
        ttk, px = self.ttk, self.look.px
        page, actions = self.nb.add("log", "Activity log", parent=parent)
        self.level_var = self.tk.StringVar(value="normal")
        self._buttons(actions, ("Clear", self._clear_log), side="right")
        cb = ttk.Combobox(actions, textvariable=self.level_var, width=10,
                          state="readonly", values=list(LOG_LEVELS))
        cb.pack(side="right", padx=px(6))
        cb.bind("<<ComboboxSelected>>",
                lambda e: set_log_level(self.level_var.get()))
        ttk.Label(actions, text="Detail").pack(side="right")
        self.log_text = self._console(page)
        self.log_text.configure(wrap="none")

    def _build_about_page(self, parent):
        ttk, tk, px = self.ttk, self.tk, self.look.px
        page, actions = self.nb.add(
            "about", "About and terms", APP_NAME,
            f"{APP_VERSION}, made by {APP_AUTHOR}", parent=parent)
        self._buttons(actions, (APP_WEBSITE, self._open_website), side="right")
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, px(8)))
        self.about_view = tk.StringVar(value="Disclaimer")
        for name in LEGAL_FILES:
            ttk.Radiobutton(bar, text=name, value=name,
                            variable=self.about_view,
                            style="Switch.Toolbutton",
                            command=self._show_about).pack(side="left")
        self._buttons(bar, ("Copy", self._copy_disclaimer), side="right")
        wrap = ttk.Frame(page)
        wrap.pack(fill="both", expand=True)
        self.about_text = tk.Text(
            wrap, wrap="word", font=self.look.font(), relief="flat",
            padx=px(18), pady=px(14), spacing1=px(2), spacing3=px(2),
            highlightthickness=1)
        self._paper(self.about_text, "bg", "bg")
        bar = ttk.Scrollbar(wrap, orient="vertical",
                            command=self.about_text.yview)
        self.about_text.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.about_text.pack(side="left", fill="both", expand=True)
        self.about_text.tag_configure("h", font=self.look.font(2, "bold"),
                                      spacing1=px(12))
        self.about_text.tag_configure("b", font=self.look.font(0, "bold"))
        self._show_about()

    def _show_about(self):
        box = self.about_text
        box.configure(state="normal")
        box.delete("1.0", "end")
        for line in legal_text(self.about_view.get()).splitlines():
            if line.startswith("#"):
                box.insert("end", line.lstrip("# ") + "\n", "h")
                continue
            # [text](link) -> text (link), **bold** -> bold, *note* -> note
            line = re.sub(r"\[([^\]]+)\]\(https?://\1/?\)", r"\1", line)
            line = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", line)
            line = re.sub(r"^\*([^* ][^*]*)\*$", r"\1", line)
            line = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", line)
            line = re.sub(r"^(\s*)[-*] ", "\\1\u2022 ", line).replace("`", "")
            for n, part in enumerate(line.split("**")):
                box.insert("end", part, "b" if n % 2 else "")
            box.insert("end", "\n")
        box.configure(state="disabled")

    def _open_website(self):
        try:
            import webbrowser
            webbrowser.open(f"https://{APP_WEBSITE}")
        except Exception as exc:                            # noqa: BLE001
            log(f"could not open {APP_WEBSITE}: {exc!r}")

    def _copy_disclaimer(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(legal_text(self.about_view.get()))
        log(f"{self.about_view.get()} copied to the clipboard")

    # -- API keys ------------------------------------------------------
    def _fmt_amount(self, value, unit: str) -> str:
        if value is None:
            return "unmetered"
        if unit in ("requests", "characters", "tokens"):
            return f"{value:,.0f} {unit}"
        return f"{value:,.1f} {unit}"

    def refresh_keys(self):
        if not hasattr(self, "keys_tree"):
            return
        selected = self.keys_tree.selection()
        self.keys_tree.delete(*self.keys_tree.get_children())
        rows = key_report(self.profiles)
        counts: dict = {}
        for row in rows:
            counts[row["status"]] = counts.get(row["status"], 0) + 1
            tag = row["status"] if row["status"] != "active" else ""
            if row["doing"]:
                tag = "busy"
            self.keys_tree.insert(
                "", "end", iid=f"{row['profile_id']}|{row['digest']}",
                tags=(tag,) if tag else (),
                values=(row["profile_label"],
                        row["name"] or row["digest"],
                        row["source"],
                        row["status"] + (f" ({row['detail']})"
                                         if row["status"] == "quota" else ""),
                        row["doing"] or "-",
                        self._fmt_amount(row["used"], row["unit"]),
                        self._fmt_amount(row["limit"] or None, row["unit"]),
                        self._fmt_amount(row["remaining"], row["unit"]),
                        row["requests"],
                        fmt_hms(row["seconds"]),
                        (row["last_used_utc"] or "-").replace("T", " ")[:16],
                        row["last_error"][:80] or "-"))
        for iid in selected:
            if self.keys_tree.exists(iid):
                self.keys_tree.selection_set(iid)
        if not rows:
            self.keys_summary.set("no keys configured - press 'Add key...'")
        else:
            parts = [f"{count} {status}" for status, count
                     in sorted(counts.items())]
            self.keys_summary.set(f"{len(rows)} key(s): " + ", ".join(parts))

    def _selected_key_row(self):
        from tkinter import messagebox
        selection = self.keys_tree.selection()
        rows = {f"{r['profile_id']}|{r['digest']}": r
                for r in key_report(self.profiles)}
        row = rows.get(selection[0]) if selection else None
        if not row:
            messagebox.showinfo("Nothing selected",
                                "Pick a key in the list first.",
                                parent=self.root)
        return row

    def add_key_to_profile(self):
        """Paste a key, pick which model it belongs to, done."""
        from tkinter import messagebox
        services = [p for p in self.profiles if p["kind"] != "local"]
        if not services:
            messagebox.showinfo("No model",
                                "Add a speech-to-text model first.",
                                parent=self.root)
            return
        selection = self.keys_tree.selection()
        preset = selection[0].split("|")[0] if selection else None
        dialog = ApiKeyDialog(self.root, services, preset_profile=preset)
        if not dialog.result:
            return
        profile = profile_by_ref(self.profiles, dialog.result["profile_id"])
        if not profile:
            return
        keys = _split_keys(profile.get("token")) + _split_keys(
            profile.get("tokens"))
        added = [k for k in dialog.result["keys"] if k not in keys]
        if not added:
            messagebox.showinfo("Already there",
                                "That key is already on this model.",
                                parent=self.root)
            return
        keys.extend(added)
        profile["token"] = keys[0]
        profile["tokens"] = keys[1:]
        if dialog.result["limit"] > 0 or dialog.result["name"]:
            for key in added:
                set_key_allowance(key_digest(key), dialog.result["limit"],
                                  dialog.result["unit"],
                                  dialog.result["name"] or None)
        self.refresh_profiles()
        self.refresh_keys()
        log(f"added {len(added)} key(s) to '{profile['label']}' "
            f"({len(keys)} total)")
        self._autosave_models(f"keys for '{profile['label']}'")
        self._offer_token_persistence(profile)

    def set_key_allowance_dialog(self, _event=None):
        """Rename a key, change its allowance, or swap in a renewed key."""
        row = self._selected_key_row()
        if not row:
            return
        typed = not row["source"].startswith("$")
        dialog = KeyAllowanceDialog(self.root, row, allow_replace=typed)
        if not dialog.result:
            return
        set_key_allowance(row["digest"], dialog.result["limit"],
                          dialog.result["unit"], dialog.result["name"])
        log(f"key {row['digest']}: allowance {dialog.result['limit']:g} "
            f"{dialog.result['unit']}"
            + (f", named '{dialog.result['name']}'"
               if dialog.result["name"] else ""))
        replacement = dialog.result.get("replacement")
        if replacement:
            self._replace_key(row, replacement, dialog.result)
        self.refresh_keys()

    def _replace_key(self, row: dict, replacement: str, settings: dict) -> None:
        """Swap a key in place, carrying its name and allowance to the new one."""
        from tkinter import messagebox
        profile = profile_by_ref(self.profiles, row["profile_id"])
        if not profile:
            return
        keys = _split_keys(profile.get("token")) + _split_keys(
            profile.get("tokens"))
        if replacement in keys:
            messagebox.showinfo("Already there",
                                "That key is already on this model.",
                                parent=self.root)
            return
        swapped = [replacement if key_digest(key) == row["digest"] else key
                   for key in keys]
        profile["token"] = swapped[0] if swapped else replacement
        profile["tokens"] = swapped[1:]
        # a renewed key has its own fresh quota, so it starts from zero
        set_key_allowance(key_digest(replacement), settings["limit"],
                          settings["unit"], settings["name"] or row["name"])
        self.refresh_profiles()
        log(f"key {row['digest']} replaced by {key_digest(replacement)} on "
            f"'{profile['label']}'; usage starts at zero")
        self._autosave_models(f"keys for '{profile['label']}'")
        self._offer_token_persistence(profile)

    def reset_selected_key(self):
        from tkinter import messagebox
        row = self._selected_key_row()
        if not row:
            return
        if not messagebox.askyesno(
                "Reset usage",
                f"Set the counters for key {row['digest']} back to zero?\n\n"
                f"Do this when the provider's billing period has rolled over.",
                parent=self.root):
            return
        reset_key_usage(row["digest"])
        self.refresh_keys()
        log(f"key {row['digest']}: usage reset")

    def enable_selected_key(self):
        row = self._selected_key_row()
        if not row:
            return
        enable_key_digest(row["digest"])
        self.refresh_keys()
        log(f"key {row['digest']}: re-enabled")

    def remove_selected_key(self):
        from tkinter import messagebox
        row = self._selected_key_row()
        if not row:
            return
        profile = profile_by_ref(self.profiles, row["profile_id"])
        if not profile:
            return
        if row["source"].startswith("$"):
            messagebox.showinfo(
                "Comes from the environment",
                f"This key is read from {row['source']} at run time.\n\n"
                f"Remove it by editing that variable, or by taking the name "
                f"out of the model's environment-variable field.",
                parent=self.root)
            return
        keys = _split_keys(profile.get("token")) + _split_keys(
            profile.get("tokens"))
        keys = [k for k in keys if key_digest(k) != row["digest"]]
        if not messagebox.askyesno(
                "Remove key",
                f"Take key {row['digest']} off '{profile['label']}'?\n\n"
                f"{len(keys)} key(s) would remain.", parent=self.root):
            return
        profile["token"] = keys[0] if keys else ""
        profile["tokens"] = keys[1:]
        self.refresh_profiles()
        self.refresh_keys()
        log(f"removed key {row['digest']} from '{profile['label']}'")
        self._autosave_models(f"keys for '{profile['label']}'")

    # -- helpers -------------------------------------------------------
    def _load_station_dicts(self) -> list:
        path = resolve_config(self.config_path)
        if path.exists():
            data = json.loads(path.read_text(encoding="utf-8"))
            raw = data["stations"] if isinstance(data, dict) else data
            return [dict(s) for s in raw]
        return builtin_station_dicts()

    # -- speech-to-text profiles (Models page) ---------------------------
    def _tokens_on_disk(self) -> dict:
        """profile id -> keys currently stored in the models file."""
        if not self.models_path.exists():
            return {}
        try:
            return {p["id"]: " ".join(_split_keys(p.get("token"))
                                      + _split_keys(p.get("tokens")))
                    for p in load_profiles(self.models_path)}
        except OSError:
            return {}

    def _token_summary(self, prof: dict) -> str:
        typed = _split_keys(prof.get("token")) + _split_keys(prof.get("tokens"))
        names = _split_keys(prof.get("token_env"))
        from_env = sum(len(_split_keys(os.environ.get(name, "")))
                       for name in names)
        parts = []
        if typed:
            # be explicit: a typed key is gone on restart until it is saved
            saved = _split_keys(self._tokens_on_disk().get(prof["id"], ""))
            state = ("saved" if saved and set(saved) >= set(typed)
                     else "NOT SAVED")
            parts.append(f"{len(typed)} typed ({state})")
        for name in names:
            found = len(_split_keys(os.environ.get(name, "")))
            parts.append(f"${name}"
                         + (f" ({found} keys)" if found > 1
                            else " (found)" if found else " (NOT SET)"))
        if not parts:
            return "none"
        total = len(typed) + from_env
        return (f"{total} keys: " if total > 1 else "") + ", ".join(parts)

    def _offer_token_persistence(self, prof: dict) -> None:
        """Ask once, right after editing, instead of leaving a hidden chore."""
        from tkinter import messagebox
        keys = _split_keys(prof.get("token")) + _split_keys(prof.get("tokens"))
        if not keys:
            return
        if _split_keys(self._tokens_on_disk().get(prof["id"], "")) == keys:
            return
        var = prof.get("token_env") or ""
        env_hint = (f"\n\nBetter still: put it in ${var} and clear the typed "
                    f"key, so no secret is stored in the file."
                    if var else "")
        keep = messagebox.askyesno(
            "Remember this API key?",
            f"'{prof['label']}' has a key typed in.\n\n"
            f"Yes = write it into {self.models_path} (plain text) so it "
            f"survives a restart.\n"
            f"No  = keep it in memory for this session only; runs after a "
            f"restart will have no key." + env_hint,
            parent=self.root)
        if not keep:
            log(f"'{prof['label']}': key kept in memory only (not saved); "
                f"it will be gone after a restart")
            self.refresh_profiles_marker()
            return
        payload = copy.deepcopy(self.profiles)
        on_disk = self._tokens_on_disk()
        for item in payload:
            if item["id"] != prof["id"]:
                item["token"] = on_disk.get(item["id"], "")
        try:
            save_profiles(self.models_path, payload, include_tokens=True,
                          routes=self.routes)
        except OSError as exc:
            messagebox.showerror("Could not save",
                                 f"{self.models_path}: {exc}", parent=self.root)
            return
        log(f"saved the API key for '{prof['label']}' -> {self.models_path} "
            f"(plain text)")
        self.refresh_profiles_marker()

    @staticmethod
    def _lacks(profile: dict) -> str:
        """What a model that is not ready still needs."""
        return ("needs a download" if profile["kind"] == "local"
                else "needs a key")

    def _active_profile(self):
        label = self.profile_var.get()
        for p in self.profiles:
            if p["label"] == label:
                return p
        return self.profiles[0] if self.profiles else None

    def refresh_profiles(self):
        if not hasattr(self, "keys_tree"):
            return
        labels = [p["label"] for p in self.profiles]
        self.profile_combo.configure(values=labels)
        if labels and self.profile_var.get() not in labels:
            self.profile_var.set(labels[0])
        active = self._active_profile()
        by_ref = {p["id"]: p["label"] for p in self.profiles}

        selected = self.model_tree.selection()
        self.model_tree.delete(*self.model_tree.get_children())
        for p in self.profiles:
            res = self.profile_tests.get(p["id"], "")
            tags = []
            if active and p["id"] == active["id"]:
                tags.append("active")
            if res.startswith("FAIL"):
                tags.append("bad")
            elif res.startswith("FALLBACK OK"):
                tags.append("warning")
            elif res.startswith("OK"):
                tags.append("good")
            names = [by_ref.get(str(r), str(r))
                     for r in (p.get("fallbacks") or [])]
            self.model_tree.insert(
                "", "end", iid=p["id"],
                values=("\u2713" if active and p["id"] == active["id"] else "",
                        p["label"],
                        ("not needed" if p["kind"] == "local" else
                         self._token_summary(p)) if self._ready(p)
                        else self._lacks(p), p["model"],
                        " -> ".join(names) or "-", res, p["endpoint"]),
                tags=tuple(tags))
        self.model_tree.selection_set(
            [iid for iid in selected if self.model_tree.exists(iid)])
        ready = sum(self._ready(p) for p in self.profiles)
        self.models_status.set(
            f"{ready} of {len(self.profiles)} models are ready. "
            f"File: {self.models_path}")
        self._update_profile_hint()
        self._refresh_also_menu()
        self.refresh_routes()

    def _update_profile_hint(self):
        p = self._active_profile()
        if not p:
            self.profile_hint.set("No model yet. Add one on the Models page.")
            return
        by_ref = {x["id"]: x["label"] for x in self.profiles}
        names = [by_ref.get(str(r), str(r)) for r in (p.get("fallbacks") or [])]
        self.profile_hint.set(
            ("Ready" if self._ready(p) else
             "Not ready: open the Models page to get it" if p["kind"] == "local"
             else "Needs an API key: add one on the Models page")
            + (f". If it fails: {' -> '.join(names)}" if names else "")
            + (f". {len(self.routes)} language(s) use another model"
               if self.routes else ""))

    # -- per-language routing -------------------------------------------
    def refresh_routes(self):
        if not hasattr(self, "route_tree"):
            return
        langs = sorted({str(s.get("language", "unknown")).lower()
                        for s in self.stations})
        self.route_lang_combo.configure(values=langs)
        if langs and self.route_lang.get() not in langs:
            self.route_lang.set(langs[0])
        labels = [p["label"] for p in self.profiles]
        self.route_model_combo.configure(values=labels)
        if labels and self.route_model.get() not in labels:
            self.route_model.set(labels[0])

        by_id = {p["id"]: p for p in self.profiles}
        fallback = self._active_profile()
        self.route_tree.delete(*self.route_tree.get_children())
        for lang in langs:
            n = sum(1 for s in self.stations
                    if str(s.get("language", "unknown")).lower() == lang
                    and s.get("enabled", True))
            target = self.routes.get(lang)
            prof = by_id.get(target) if target else None
            if prof is None:
                # show the route that will actually run: 'ms' covers 'malay'
                prof = route_for_station(
                    {key: by_id[value]
                     for key, value in self.routes.items() if value in by_id},
                    Station(id=f"route-{lang}", name=lang, url="",
                            language=lang))
            chosen = prof or fallback
            chain = " -> ".join(
                by_id[ref]["label"] for ref in (chosen or {}).get("fallbacks", [])
                if ref in by_id) if chosen else ""
            if prof:
                self.route_tree.insert(
                    "", "end", iid=lang, tags=("routed",),
                    values=(lang, n, prof["label"],
                            chain or "nothing, the clip fails"))
            else:
                self.route_tree.insert(
                    "", "end", iid=lang, tags=("default",),
                    values=(lang, n,
                            f"{fallback['label']} (default)" if fallback else "-",
                            (chain or "nothing, the clip fails")
                            if fallback else "-"))

    def set_route(self):
        lang = (self.route_lang.get() or "").lower()
        label = self.route_model.get()
        prof = next((p for p in self.profiles if p["label"] == label), None)
        if not lang or not prof:
            return
        self.routes[lang] = prof["id"]
        self.refresh_routes()
        log(f"route {lang} -> {prof['label']} ({prof['model']})")
        self._autosave_models(f"route {lang} -> {prof['label']}")

    def clear_route(self):
        lang = (self.route_lang.get() or "").lower()
        sel = self.route_tree.selection()
        for key in (sel[0] if sel else lang,):
            if self.routes.pop(key, None):
                log(f"cleared the route for {key}")
                self._autosave_models(f"cleared route {key}")
        self.refresh_routes()

    def clear_all_routes(self):
        self.routes.clear()
        self.refresh_routes()
        log("cleared every per-language route")
        self._autosave_models("cleared every route")

    def _selected_profile(self):
        sel = self.model_tree.selection()
        if not sel:
            return None
        return next((p for p in self.profiles if p["id"] == sel[0]), None)

    def add_profile(self):
        dlg = ProfileDialog(self.root, "Add speech-to-text model",
                            others=list(self.profiles))
        if not dlg.result:
            return
        base, n = dlg.result["id"], 2
        while any(p["id"].casefold() == dlg.result["id"].casefold()
                  for p in self.profiles):
            dlg.result["id"] = f"{base}_{n}"
            n += 1
        self.profiles.append(dlg.result)
        self.profiles = normalize_profiles(self.profiles, "added model")
        self.refresh_profiles()
        log(f"added model '{dlg.result['label']}' -> {dlg.result['endpoint']}")
        self._autosave_models(f"model '{dlg.result['label']}'")
        saved = profile_by_ref(self.profiles, dlg.result["id"])
        if saved:
            self._offer_token_persistence(saved)

    def edit_profile(self):
        p = self._selected_profile()
        if not p:
            return
        if p["kind"] == "local":
            self.get_free_model()             # its only setting is the size
            return
        others = [x for x in self.profiles if x["id"] != p["id"]]
        dlg = ProfileDialog(self.root, f"Edit {p['label']}", p, others=others)
        if not dlg.result:
            return
        was_active = self._active_profile() is p
        dlg.result["id"] = p["id"]            # keep identity stable
        p.update(dlg.result)
        if was_active:
            self.profile_var.set(p["label"])
        self.profile_tests.pop(p["id"], None)
        self.profiles = normalize_profiles(self.profiles, "edited model")
        self.refresh_profiles()
        log(f"updated model '{p['label']}'")
        self._autosave_models(f"model '{p['label']}'")
        saved = profile_by_ref(self.profiles, p["id"])
        if saved:
            self._offer_token_persistence(saved)

    def remove_profile(self):
        from tkinter import messagebox
        profile = self._selected_profile()
        if not profile:
            return
        if len(self.profiles) == 1:
            messagebox.showinfo("Keep one", "At least one model is needed.",
                                parent=self.root)
            return
        if not messagebox.askyesno(
                "Remove model", f"Remove '{profile['label']}'?",
                parent=self.root):
            return

        removed_id = profile["id"]
        new_profiles = []
        pruned_fallbacks = []
        for current in self.profiles:
            if current["id"] == removed_id:
                continue
            clone = copy.deepcopy(current)
            before = list(clone.get("fallbacks") or [])
            clone["fallbacks"] = [ref for ref in before if ref != removed_id]
            if len(clone["fallbacks"]) != len(before):
                pruned_fallbacks.append(clone["label"])
            new_profiles.append(clone)
        pruned_routes = [lang for lang, target in self.routes.items()
                         if target == removed_id]
        new_routes = {lang: target for lang, target in self.routes.items()
                      if target != removed_id}

        # Swap all identity-bearing state together, then repaint once.
        self.profiles, self.routes = new_profiles, new_routes
        self.profile_tests.pop(removed_id, None)
        self.refresh_profiles()
        summary = (f"removed model '{profile['label']}'"
                   f"; pruned {len(pruned_fallbacks)} fallback reference(s)"
                   f" and {len(pruned_routes)} route(s)")
        if pruned_fallbacks:
            summary += f" (fallbacks: {', '.join(pruned_fallbacks)})"
        if pruned_routes:
            summary += f" (routes: {', '.join(sorted(pruned_routes))})"
        log(summary)
        self._autosave_models(f"removal of '{profile['label']}'")
        messagebox.showinfo("Model removed", summary, parent=self.root)

    def use_profile(self):
        p = self._selected_profile()
        if not p:
            return
        if p["kind"] == "local" and not self._ready(p):
            self.get_free_model()
            return
        self.profile_var.set(p["label"])
        self.refresh_profiles()
        log(f"collection will use '{p['label']}' ({p['endpoint']})")

    def reload_profiles(self):
        self.profiles = load_profiles(self.models_path)
        self.routes = load_routes(self.models_path, self.profiles)
        self.profile_tests.clear()
        self.refresh_profiles()
        log(f"reloaded {len(self.profiles)} model(s) and {len(self.routes)} "
            f"route(s) from {self.models_path}")

    def _autosave_models(self, what: str) -> None:
        """Persist models and routes so a restart cannot silently lose them.

        Tokens typed into the UI are still never written: only tokens already
        present in the file survive, so this never puts a new secret on disk.
        """
        try:
            on_disk = {}
            if self.models_path.exists():
                on_disk = {p["id"]: p.get("token", "")
                           for p in load_profiles(self.models_path)}
            payload = copy.deepcopy(self.profiles)
            for prof in payload:
                keys = _split_keys(on_disk.get(prof["id"], ""))
                prof["token"] = keys[0] if keys else ""
                prof["tokens"] = keys[1:]
            keep = any(prof.get("token") or prof.get("tokens")
                       for prof in payload)
            save_profiles(self.models_path, payload, include_tokens=keep,
                          routes=self.routes)
        except OSError as exc:
            log(f"could not save {what} to {self.models_path} ({exc}); the "
                f"change applies to this session only", level=0)
            return
        log(f"saved {what} -> {self.models_path} "
            f"({len(self.profiles)} model(s), {len(self.routes)} route(s); "
            f"typed tokens not written)")

    def save_profiles_to_disk(self):
        from tkinter import messagebox
        inline = [f"{p['label']} "
                  f"({len(_split_keys(p.get('token')) + _split_keys(p.get('tokens')))} key(s))"
                  for p in self.profiles
                  if p.get("token") or p.get("tokens")]
        include = False
        if inline:
            include = messagebox.askyesno(
                "Save keys to disk?",
                "These models have a key typed in:\n\n  "
                + "\n  ".join(inline)
                + f"\n\nWrite the tokens into {self.models_path} in plain "
                  f"text?\n\nNo  = save everything except the tokens "
                  f"(recommended)\nYes = include the tokens",
                parent=self.root)
        save_profiles(self.models_path, self.profiles, include_tokens=include,
                      routes=self.routes)
        log(f"saved {len(self.profiles)} model(s) and {len(self.routes)} "
            f"route(s) -> {self.models_path}"
            + (" (tokens included)" if include else " (tokens not written)"))
        messagebox.showinfo("Saved", f"Models written to\n{self.models_path}",
                            parent=self.root)

    def test_active_profile(self):
        p = self._active_profile()
        if p:
            self._test_profile(p)

    def test_selected_profile(self):
        self._test_profile(self._selected_profile() or self._active_profile())

    def _test_profile(self, prof: dict):
        """Record a few seconds from a live station and test its full chain."""
        if self.busy or not prof:
            return
        candidates = [s for s in self.stations
                      if s.get("enabled", True)
                      and not self.test_results.get(s.get("id"), "").startswith("FAIL")]
        if not candidates:
            log("no station available to test with")
            return
        selected_id = prof["id"]
        selected_label = prof["label"]
        profiles_snapshot = copy.deepcopy(self.profiles)
        primary_snapshot = profile_by_ref(profiles_snapshot, selected_id)
        self._set_busy(True, f"testing {selected_label}...")
        self.profile_tests[selected_id] = "testing..."
        self.refresh_profiles()

        def work():
            tmp = Path(DEFAULT_SOURCE_DIR) / ".model_test.wav"
            got = None
            for entry in candidates[:6]:
                if save_probe_clip(entry["url"], self.base_args.ffmpeg, 8.0, tmp):
                    got = entry
                    break
            if got is None:
                self.profile_tests[selected_id] = "FAIL  no audio to test with"
            else:
                args = build_parser().parse_args(["collect"])
                for name in ("fallback", "asr_retries", "failover_threshold",
                             "failover_cooldown", "send_language"):
                    if hasattr(self.base_args, name):
                        setattr(args, name, copy.deepcopy(
                            getattr(self.base_args, name)))
                args._profiles = profiles_snapshot
                apply_profile(args, primary_snapshot)
                args._primary_profile = primary_snapshot
                args.timeout = min(120.0, float(getattr(
                    self.base_args, "timeout", 120.0)))
                try:
                    res = transcribe_with_failover(tmp, args,
                                                   requests.Session())
                    chars = len(res["text"])
                    fallback = bool(res.get("failover"))
                    prefix = "FALLBACK OK" if fallback else "OK"
                    self.profile_tests[selected_id] = (
                        f"{prefix}  {chars} chars, lang={res['lang'] or '?'}"
                        + (f" via {res.get('gateway', '?')}" if fallback else ""))
                    outcome = (f"primary failed; fallback "
                               f"'{res.get('gateway', '?')}' worked"
                               if fallback else "primary worked")
                    log(f"model test '{selected_label}': {outcome} - {chars} "
                        f"chars from an 8s {got['language']} clip "
                        f"({got['id']}), detected {res['lang'] or '?'}"
                        + (", word timings returned" if res.get("words") else ""))
                except Exception as exc:                   # noqa: BLE001
                    msg = str(exc).replace("\n", " ")[:150]
                    self.profile_tests[selected_id] = f"FAIL  {msg[:60]}"
                    log(f"model test '{selected_label}': FAILED "
                        f"(every gateway in the chain) - {msg}")
            tmp.unlink(missing_ok=True)
            self.post(lambda: (self.refresh_profiles(), self._set_busy(False)))

        self._thread(work)

    # -- station picker (Radio page) -----------------------------------
    def refresh_picker(self):
        """Rebuild the picker, preserving choices; only new stations default on."""
        if not hasattr(self, "pick_tree"):
            return
        live = {s.get("id") for s in self.stations if s.get("id")}
        # nothing is ticked at first; stations added later are, right away
        genuinely_new = (live - self.known_picker_ids if self.known_picker_ids
                         else set())
        self.picked &= live
        self.picked.update(
            s.get("id") for s in self.stations
            if s.get("id") in genuinely_new and s.get("enabled", True))
        self.known_picker_ids = live

        self.pick_tree.delete(*self.pick_tree.get_children())
        needle = self.pick_filter.get().strip().lower()
        for s in self.stations:
            if not s.get("enabled", True):
                continue                      # disabled = not recordable
            if needle and needle not in station_words(s):
                continue
            sid = s.get("id", "")
            on = sid in self.picked
            res = self.test_results.get(sid, "")
            tags = []
            if not on:
                tags.append("unpicked")
            if res.startswith("FAIL"):
                tags.append("bad")
            self.pick_tree.insert(
                "", "end", iid=sid,
                values=("\u2611" if on else "\u2610",
                        s.get("name", "") or sid,
                        s.get("language", ""), s.get("country", ""),
                        s.get("category", ""), res),
                tags=tuple(tags))
        self._refresh_group_values()
        self._update_pick_summary()

    def _update_pick_summary(self):
        available = [s for s in self.stations if s.get("enabled", True)]
        chosen = [s for s in available if s.get("id") in self.picked]

        def describe(key, plural):
            values = sorted({str(s.get(key, "unknown")) for s in chosen})
            if len(values) == 1:
                return values[0]
            return f"{len(values)} {plural}"

        detail = ", ".join((describe("language", "languages"),
                             describe("country", "countries"),
                             describe("category", "types")))
        self.pick_summary.set(
            f"{len(chosen)} of {len(available)} ticked"
            + (f"  ({detail})" if chosen else ""))
        self._update_target_hint()

    def _update_pick_test(self, sid: str):
        """Mirror a stream-test result into the picker's 'Last test' column."""
        if not hasattr(self, "pick_tree") or not self.pick_tree.exists(sid):
            return
        res = self.test_results.get(sid, "")
        vals = list(self.pick_tree.item(sid, "values"))
        vals[5] = res
        tags = [t for t in self.pick_tree.item(sid, "tags") if t != "bad"]
        if res.startswith("FAIL"):
            tags.append("bad")
        self.pick_tree.item(sid, values=vals, tags=tuple(tags))

    def _repaint_pick_row(self, sid: str):
        if not self.pick_tree.exists(sid):
            return
        vals = list(self.pick_tree.item(sid, "values"))
        on = sid in self.picked
        vals[0] = "\u2611" if on else "\u2610"
        tags = [t for t in self.pick_tree.item(sid, "tags") if t != "unpicked"]
        if not on:
            tags.append("unpicked")
        self.pick_tree.item(sid, values=vals, tags=tuple(tags))

    def _on_pick_click(self, event):
        if self.pick_tree.identify_region(event.x, event.y) != "cell":
            return None
        if self.pick_tree.identify_column(event.x) != "#1":
            return None
        sid = self.pick_tree.identify_row(event.y)
        if not sid:
            return None
        self.picked.symmetric_difference_update({sid})
        self._repaint_pick_row(sid)
        self._update_pick_summary()
        return "break"

    def _toggle_pick_selection(self):
        for sid in self.pick_tree.selection():
            self.picked.symmetric_difference_update({sid})
            self._repaint_pick_row(sid)
        self._update_pick_summary()

    def _pick_set_all(self, on: bool):
        ids = set(self.pick_tree.get_children())
        self.picked = (self.picked | ids) if on else (self.picked - ids)
        for sid in ids:
            self._repaint_pick_row(sid)
        self._update_pick_summary()

    def _refresh_group_values(self):
        key = PICK_GROUP_FIELDS.get(self.group_by.get(), self.group_by.get())
        values = sorted(
            {str(s.get(key, "unknown")) for s in self.stations
             if s.get("enabled", True)}, key=str.casefold)
        self.group_combo.configure(values=values)
        if values and self.group_value.get() not in values:
            self.group_value.set(values[0])
        elif not values:
            self.group_value.set("")

    def _pick_group(self, action):
        """Select only, add, or remove exact metadata matches."""
        if action is True:                 # compatibility with older callers
            action = "add"
        elif action is False:
            action = "remove"
        key = PICK_GROUP_FIELDS.get(self.group_by.get(), self.group_by.get())
        want = self.group_value.get()
        if not want:
            return
        matches = {
            s.get("id") for s in self.stations
            if s.get("id") and s.get("enabled", True)
            and str(s.get(key, "unknown")).casefold() == want.casefold()
        }
        if action == "only":
            live = {s.get("id") for s in self.stations if s.get("id")}
            self.picked.difference_update(live)
            self.picked.update(matches)
        elif action == "add":
            self.picked.update(matches)
        elif action == "remove":
            self.picked.difference_update(matches)
        else:
            raise ValueError(f"unknown picker action: {action}")
        for sid in self.pick_tree.get_children():
            self._repaint_pick_row(sid)
        self._update_pick_summary()
        log(f"station selection: {action} {self.group_by.get()}={want} "
            f"({len(matches)} matching station(s), "
            f"{len(self.picked)} selected)")

    def _clip_bounds(self):
        """(min, max) seconds, or None for the weighted mix."""
        if self.clip_mode.get() == "training":
            return 8.0, 22.0
        if self.clip_mode.get() != "random":
            return None
        def num(var, default):
            try:
                return max(1.0, float(str(var.get()).strip() or default))
            except ValueError:
                return default
        lo = num(self.min_sec, 20.0)
        hi = num(self.max_sec, 180.0)
        return (min(lo, hi), max(lo, hi))

    def _update_clip_hint(self):
        bounds = self._clip_bounds()
        if self.clip_mode.get() == "random" and bounds[0] == bounds[1]:
            self.clip_hint.set(f"Every clip will be {bounds[0]:.0f} s long.")
        else:
            self.clip_hint.set("A clip runs on for a moment to end at a pause, "
                               "not in the middle of a word.")

    def _target_hours(self):
        """None means 'until I press Stop'."""
        if self.unlimited.get():
            return None
        def num(var, default=0.0):
            try:
                return max(0.0, float(str(var.get()).strip() or 0))
            except ValueError:
                return default
        return num(self.hours_var) + num(self.minutes_var) / 60.0

    def _update_target_hint(self):
        target = self._target_hours()
        n = len([s for s in self.stations
                 if s.get("enabled", True) and s.get("id") in self.picked])
        if target is not None and target <= 0:
            text = "Set at least one minute."
        elif not n:
            text = "Tick the stations you want in the list on the right."
        elif target is None:
            text = "No limit."
        else:
            text = (f"{n} station{'s record' if n > 1 else ' records'} at the "
                    f"same time, so this takes about "
                    f"{fmt_time(target * 3600 / n)}.")
        if n > MANY_STATIONS:
            text += (f" That is {n} streams at once: a heavy load for one "
                     "computer and connection. Tick fewer if it struggles.")
        self.target_hint.set(text)

    def _set_busy(self, busy: bool, message: str = ""):
        self.busy = busy
        self.header_status.set(message or ("Working..." if busy else "Ready"))

    def _selected_station_ids(self) -> list:
        return list(self.src_tree.selection())

    def _station_by_id(self, sid: str):
        for s in self.stations:
            if s.get("id") == sid:
                return s
        return None

    def _thread(self, fn, *a, **kw):
        threading.Thread(target=fn, args=a, kwargs=kw, daemon=True).start()

    def post(self, fn) -> None:
        """Queue a callable to run on the Tk main thread. Safe from anywhere."""
        self.ui_queue.put(fn)

    def _pump_ui_queue(self) -> None:
        for _ in range(200):                 # bounded, keeps the UI responsive
            try:
                fn = self.ui_queue.get_nowait()
            except queue.Empty:
                return
            try:
                fn()
            except Exception as exc:                       # noqa: BLE001
                log(f"ui callback failed: {exc!r}", level=2)

    # -- sources actions -----------------------------------------------
    def _source_row_values(self, s: dict) -> tuple:
        return ("\u2611" if s.get("enabled", True) else "\u2610",
                s.get("name", "") or s.get("id", ""), s.get("language", ""),
                s.get("country", ""), s.get("region", ""),
                s.get("category", ""),
                self.test_results.get(s.get("id"), ""), s.get("url", ""))

    def _source_row_tags(self, s: dict) -> tuple:
        tags = []
        if not bool(s.get("enabled", True)):
            tags.append("off")
        res = self.test_results.get(s.get("id"), "")
        if res.startswith("FAIL"):
            tags.append("bad")
        elif res.startswith("OK"):
            tags.append("good")
        elif res in ("testing...", "queued..."):
            tags.append("busy")
        return tuple(tags)

    def _update_source_row(self, sid: str) -> None:
        """Repaint one row in place, so tests can report as they land."""
        s = self._station_by_id(sid)
        if s is None or not self.src_tree.exists(sid):
            return
        self.src_tree.item(sid, values=self._source_row_values(s),
                           tags=self._source_row_tags(s))

    def refresh_sources(self):
        self._fill_sources()
        self.refresh_picker()
        self._update_sources_summary()

    def _fill_sources(self):
        """Show the stations that match the search box."""
        needle = self.src_filter.get().strip().lower()
        self.src_tree.delete(*self.src_tree.get_children())
        for s in self.stations:
            if not needle or needle in station_words(s):
                self.src_tree.insert("", "end", iid=s.get("id", ""),
                                     values=self._source_row_values(s),
                                     tags=self._source_row_tags(s))

    def _on_source_click(self, event):
        """Click the 'On' cell to enable/disable that station."""
        if self.src_tree.identify_region(event.x, event.y) != "cell":
            return None
        if self.src_tree.identify_column(event.x) != "#1":
            return None
        iid = self.src_tree.identify_row(event.y)
        s = self._station_by_id(iid) if iid else None
        if s is None:
            return None
        s["enabled"] = not bool(s.get("enabled", True))
        self._update_source_row(iid)
        self.refresh_picker()
        self._update_sources_summary()
        return "break"

    def _on_source_double(self, event):
        """Double-click anywhere except the 'On' cell opens the editor."""
        if self.src_tree.identify_column(event.x) == "#1":
            return "break"
        self.edit_station()
        return None

    def _update_sources_summary(self):
        on = sum(1 for s in self.stations if s.get("enabled", True))
        langs = {str(s.get("language", "?")) for s in self.stations}
        countries = {str(s.get("country", "?")) for s in self.stations}
        self.sources_summary.set(
            f"{len(self.stations)} stations, {on} switched on, "
            f"{len(langs)} languages, {len(countries)} countries. Click the box "
            f"to switch a station on or off, double-click a row to edit it.")

    def _sort_sources(self, col):
        idx = self.src_tree["columns"].index(col)
        self.stations.sort(key=lambda s: str(
            (s.get("enabled", True) if col == "on" else
             self.test_results.get(s.get("id"), "") if col == "test" else
             s.get(col if col != "id" else "id", ""))).lower())
        self.refresh_sources()
        del idx

    def reload_sources(self):
        self.stations = self._load_station_dicts()
        self.test_results.clear()
        self.refresh_sources()
        log(f"reloaded {len(self.stations)} stations from {self.config_path}")

    def save_sources(self):
        from tkinter import messagebox
        path = Path(self.config_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        payload = {"_comment": ["Edited from the Radio ASR Dataset Builder UI."],
                   "stations": self.stations}
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                        encoding="utf-8")
        log(f"saved {len(self.stations)} stations -> {path}")
        messagebox.showinfo("Saved", f"{len(self.stations)} stations written to\n"
                                     f"{path}", parent=self.root)

    def add_station(self):
        dlg = StationDialog(self.root, "Add station")
        if not dlg.result:
            return
        if self._station_by_id(dlg.result["id"]):
            base, n = dlg.result["id"], 2
            while self._station_by_id(f"{base}_{n}"):
                n += 1
            dlg.result["id"] = f"{base}_{n}"
        self.stations.append(dlg.result)
        self.refresh_sources()
        log(f"added station {dlg.result['id']} ({dlg.result['url'][:60]})")

    def edit_station(self):
        ids = self._selected_station_ids()
        if not ids:
            return
        current = self._station_by_id(ids[0])
        dlg = StationDialog(self.root, f"Edit {ids[0]}", current)
        if dlg.result:
            current.update(dlg.result)
            self.refresh_sources()
            log(f"updated station {current['id']}")

    def toggle_station(self):
        for sid in self._selected_station_ids():
            s = self._station_by_id(sid)
            if s:
                s["enabled"] = not bool(s.get("enabled", True))
        self.refresh_sources()

    def remove_station(self):
        from tkinter import messagebox
        ids = self._selected_station_ids()
        if not ids:
            return
        if not messagebox.askyesno(
                "Remove stations",
                f"Remove {len(ids)} station(s) from the list?\n\n"
                f"Already-collected audio is not touched.",
                parent=self.root):
            return
        self.stations = [s for s in self.stations if s.get("id") not in ids]
        self.refresh_sources()
        log(f"removed {len(ids)} station(s) from the list")

    def test_all(self):
        self._run_tests(self.stations)

    def test_untested(self):
        """Only the stations with no result yet - handy after a search."""
        todo = [s for s in self.stations
                if not str(self.test_results.get(s.get("id"), "")).startswith(
                    ("OK", "FAIL"))]
        if not todo:
            self.test_status.set("every station has been tested already - "
                                 "use 'Test all' to check them again")
            return
        log(f"testing {len(todo)} station(s) that have no result yet")
        self._run_tests(todo)

    def test_failed(self):
        """Re-check only the ones that failed, e.g. after a network hiccup."""
        todo = [s for s in self.stations
                if str(self.test_results.get(s.get("id"), "")).startswith("FAIL")]
        if not todo:
            self.test_status.set("no failed stations to retest")
            return
        log(f"retesting {len(todo)} station(s) that failed")
        self._run_tests(todo)

    def clear_test_results(self):
        self.test_results.clear()
        self.test_progress.configure(value=0)
        self.test_status.set("results cleared - nothing tested yet")
        self.refresh_sources()

    def test_selected(self):
        ids = self._selected_station_ids()
        chosen = [s for s in self.stations if s.get("id") in ids]
        if not chosen:
            self.test_status.set("select one or more rows first, or use "
                                 "'Test all'")
            return
        self._run_tests(chosen)

    def _run_tests(self, entries: list):
        if self.busy or not entries:
            return
        try:
            stations = [Station.from_dict(s, i) for i, s in enumerate(entries)]
        except ValueError as exc:
            log(f"cannot test: {exc}")
            return

        total = len(stations)
        self._set_busy(True, f"testing {total} stream(s)...")
        self.test_progress.configure(maximum=total, value=0)
        self.test_status.set(f"0 / {total} tested")
        for st in stations:                     # mark everything pending at once
            self.test_results[st.id] = "queued..."
            self._update_source_row(st.id)
        done = {"n": 0, "ok": 0}

        def began(st):
            self.test_results[st.id] = "testing..."
            self.post(lambda sid=st.id: self._update_source_row(sid))

        def finished(st, res):
            if res.get("ok"):
                self.test_results[st.id] = (f"OK  {res['seconds']:.1f}s  "
                                            f"rms={res['rms']}")
                done["ok"] += 1
            else:
                self.test_results[st.id] = f"FAIL  {res.get('error', '?')[:44]}"
            done["n"] += 1
            n, ok = done["n"], done["ok"]

            def paint(sid=st.id):
                self._update_source_row(sid)
                self._update_pick_test(sid)
                self.test_progress.configure(value=n)
                self.test_status.set(f"testing... {n} / {total} done - "
                                     f"{ok} reachable, {n - ok} failed")
            self.post(paint)

        def work():
            probe_all(stations, self.base_args.ffmpeg, (4.0, 10.0), 8,
                      on_begin=began, on_result=finished)
            log(f"stream test: {done['ok']}/{total} reachable")

            def wrap_up():
                bad = total - done["ok"]
                self.test_status.set(
                    f"done - {done['ok']} of {total} reachable"
                    + (f", {bad} unreachable (shown in red)" if bad else ""))
                self.refresh_sources()
                self._set_busy(False)
            self.post(wrap_up)

        self._thread(work)

    def discover_stations(self):
        if self.busy:
            return
        known_langs = {str(s.get("language", "")).lower()
                       for s in self.stations if s.get("language")}
        dlg = DiscoverDialog(self.root, extra_languages=known_langs)
        if not dlg.result:
            return
        opts = dlg.result
        self._set_busy(True, "searching radio-browser...")
        self.test_progress.configure(maximum=100, value=0)
        self.test_status.set("contacting radio-browser...")

        def on_status(done, total, message):
            def paint():
                if total:
                    self.test_progress.configure(maximum=total, value=done)
                self.test_status.set(message)
            self.post(paint)

        def work():
            args = build_parser().parse_args(["discover"])
            for name in ("api", "model", "timeout", "asr_retries",
                         "send_language", "backend", "token", "token_env",
                         "fallback", "failover_threshold",
                         "failover_cooldown", "eleven_model",
                         "eleven_key_env", "eleven_diarize",
                         "revolab_model", "revolab_key_env", "key_cooldown",
                         "deepgram_model", "deepgram_key_env",
                         "deepgram_smart_format", "deepgram_diarize",
                         "inworld_model", "inworld_key_env",
                         "word_timestamps", "save_word_timings"):
                if hasattr(self.base_args, name):
                    setattr(args, name, copy.deepcopy(
                        getattr(self.base_args, name)))
            args.language = opts["languages"]
            args.country = []
            args.countrycode = opts["countrycodes"]
            args.per_query = opts["per_query"]
            args.speech_only = opts["speech_only"]
            args.verify_asr = opts["verify_asr"]
            args.combine = opts["combine"]
            args.ffmpeg = self.base_args.ffmpeg
            args.models_file = str(self.models_path)
            profiles_snapshot = copy.deepcopy(self.profiles)
            args._profiles = profiles_snapshot
            profile = self._active_profile()
            primary = profile_by_ref(
                profiles_snapshot, profile["id"] if profile else "")
            if primary:
                apply_profile(args, primary)
                args._primary_profile = primary
            routes_snapshot = normalize_routes(
                profiles_snapshot, copy.deepcopy(self.routes),
                "station discovery routes")
            args._route_table = build_route_table(profiles_snapshot,
                                                  routes_snapshot)
            found = []
            try:
                found = discover_core(
                    args,
                    known_urls={s.get("url") for s in self.stations},
                    known_ids={s.get("id") for s in self.stations},
                    on_status=on_status)
            except Exception as exc:                        # noqa: BLE001
                log(f"discover failed: {exc!r}")
            added = 0
            ids = {s.get("id") for s in self.stations}
            urls = {s.get("url") for s in self.stations}
            for entry in found:
                if entry.get("url") in urls:
                    continue
                base, n = entry["id"], 2
                while entry["id"] in ids:
                    entry["id"] = f"{base}_{n}"
                    n += 1
                ids.add(entry["id"])
                urls.add(entry["url"])
                self.test_results[entry["id"]] = "OK  found by search"
                self.stations.append(entry)
                added += 1
            log(f"discover: added {added} new station(s) to the list"
                + (" - press 'Save changes' to keep them" if added else ""))

            def wrap_up():
                self.test_status.set(
                    f"search finished - {added} station(s) added"
                    + (" (not saved yet)" if added else ""))
                self.refresh_sources()
                self._set_busy(False)
            self.post(wrap_up)

        self._thread(work)

    # -- collection ----------------------------------------------------
    def _collect_args(self, command="collect"):
        args = build_parser().parse_args([command])
        # Preserve ASR/failover settings supplied when the GUI was launched,
        # then overlay values chosen in the GUI itself.
        for name in ("api", "model", "timeout", "asr_retries",
                     "send_language", "backend", "token", "token_env",
                     "fallback", "failover_threshold", "failover_cooldown",
                     "eleven_model", "eleven_key_env", "eleven_diarize",
                     "revolab_model", "revolab_key_env", "key_cooldown",
                     "deepgram_model", "deepgram_key_env",
                     "deepgram_smart_format", "deepgram_diarize",
                     "inworld_model", "inworld_key_env",
                     "word_timestamps", "save_word_timings"):
            if hasattr(self.base_args, name):
                setattr(args, name, copy.deepcopy(
                    getattr(self.base_args, name)))
        args.config = str(self.config_path)
        args.outdir = str(self.outdir)
        args._outdir = self.outdir
        args.ffmpeg = self.base_args.ffmpeg
        args.models_file = str(self.models_path)

        # A running collection owns an immutable profile snapshot. Editing the
        # Models page therefore changes only the next run, never an in-flight one.
        profiles_snapshot = copy.deepcopy(self.profiles)
        args._profiles = profiles_snapshot
        active = self._active_profile()
        primary = profile_by_ref(
            profiles_snapshot, active["id"] if active else "")
        if primary:
            apply_profile(args, primary)
            args._primary_profile = primary
        routes_snapshot = normalize_routes(
            profiles_snapshot, copy.deepcopy(self.routes),
            "collection routes")
        args._route_table = build_route_table(profiles_snapshot,
                                              routes_snapshot)
        args.word_timestamps = self.word_timestamps_var.get()
        args._also_profiles = copy.deepcopy(self._also_chosen())
        args.recover = "auto" if self.recover_var.get() else "off"

        # Say out loud which model each language will use: a route that was
        # never saved, or a gateway without a key, is otherwise invisible.
        log(f"model: {primary['label'] if primary else '(none)'} "
            f"({backend_model(args)})", level=0)
        if args._route_table:
            for lang, prof in sorted(args._route_table.items()):
                log(f"route {lang:<12} -> {prof['label']} "
                    f"({prof['model']})", level=0)
        else:
            log("routes: none - every station uses the model above", level=0)
        if args._also_profiles:
            log("also asking: " + ", ".join(
                p["label"] for p in args._also_profiles), level=0)
        for lang in sorted(args._route_table):
            context = Station(id=f"route-{lang}", name=lang, url="",
                              language=lang)
            state = chain_usability(args, context)
            if not state["usable"]:
                log(f"route {lang}: {chain_unusable_reason(args, context)}",
                    level=0)
            elif state["blocked_gateways"]:
                blocked = ", ".join(f"{name} ({reason})" for name, reason
                                    in state["blocked_gateways"])
                log(f"route {lang}: {blocked}; a later fallback is usable",
                    level=0)

        args.hours = self._target_hours()
        bounds = self._clip_bounds()
        if bounds is not None:
            args.min_sec, args.max_sec = bounds
        args.drop_empty = bool(self.drop_empty_var.get())
        args.resume = bool(self.resume_var.get())
        args.preflight = bool(self.preflight_var.get())
        args.log_level = self.level_var.get()
        return args

    def start_collection(self):
        from tkinter import messagebox
        if self.engine or self.launching:
            return
        if self.busy:
            messagebox.showinfo("One moment", f"{self.header_status.get()}\n\n"
                                "Try again when this has finished.",
                                parent=self.root)
            return
        found = find_ffmpeg(self.base_args.ffmpeg)
        if not found:
            self.install_ffmpeg()
            return
        self.base_args.ffmpeg = found
        profile = self._active_profile()
        if not profile:
            messagebox.showerror("No model",
                                 "Add a speech-to-text model on the Models "
                                 "page.", parent=self.root)
            return
        args = self._collect_args()
        if args.hours is not None and args.hours <= 0:
            messagebox.showerror(
                "No duration set",
                "Set hours and/or minutes, or tick 'until I press Stop'.",
                parent=self.root)
            return

        chosen = [s for s in self.stations
                  if s.get("enabled", True) and s.get("id") in self.picked]
        if not chosen:
            messagebox.showerror(
                "No stations selected",
                "Tick at least one station in the list.", parent=self.root)
            return
        try:
            stations = [Station.from_dict(s, i) for i, s in enumerate(chosen)]
        except ValueError as exc:
            messagebox.showerror("Bad station", str(exc), parent=self.root)
            return

        unusable = {}
        fallback_warnings = {}
        for station in stations:
            state = chain_usability(args, station)
            if not state["usable"]:
                unusable.setdefault(station.language,
                                    chain_unusable_reason(args, station))
            elif state["blocked_gateways"]:
                fallback_warnings.setdefault(
                    station.language,
                    ", ".join(name for name, _ in state["blocked_gateways"]))
        if unusable:
            detail = "\n".join(
                f"  {lang}: {reason}" for lang, reason in sorted(unusable.items()))
            messagebox.showerror(
                "No model is ready",
                "At least one selected language has no callable model or "
                f"fallback:\n\n{detail}\n\nOpen the Models page to get the free "
                "model or add an API key.",
                parent=self.root)
            return
        problem = self._also_problem(args)
        if problem:
            messagebox.showerror("An extra model is not ready", problem,
                                 parent=self.root)
            return
        for lang, blocked in sorted(fallback_warnings.items()):
            log(f"route {lang}: {blocked} unavailable; collection can use "
                "the next configured fallback")

        self.outdir.mkdir(parents=True, exist_ok=True)
        (self.outdir / "audio").mkdir(exist_ok=True)
        # armed before the launch thread starts, so Stop works during the
        # preflight too -- self.engine does not exist yet at that point
        self.launching = True
        self.launch_cancel = threading.Event()
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.run_status.set("preparing... (Stop cancels)")
        self.live_tree.delete(*self.live_tree.get_children())
        self._set_busy(False, "Recording radio")
        self.radio_view.set("live")
        self._show_radio_view()
        self._thread(self._launch_engine, args, stations)

    def _launch_cancelled(self, where: str) -> bool:
        """True when Stop was pressed before recording actually began."""
        if not self.launch_cancel.is_set():
            return False
        log(f"start cancelled while {where}")
        self.post(self._collection_finished)
        return True

    def _launch_engine(self, args, stations):
        if self._launch_cancelled("starting up"):
            return
        if args.preflight:
            log(f"preflight: checking {len(stations)} stream(s)...")
            res = probe_all(stations, args.ffmpeg, (3.0, 6.0), 8,
                            should_stop=self.launch_cancel.is_set)
            if self._launch_cancelled("checking streams"):
                return
            alive = [s for s in stations if res.get(s.id, {}).get("ok")]
            for s in stations:
                if s not in alive:
                    self.test_results[s.id] = \
                        f"FAIL {res.get(s.id, {}).get('error', '?')[:40]}"
            if not alive:
                log("preflight: nothing reachable, aborting")
                self.post(self._collection_finished)
                return
            log(f"preflight: {len(alive)}/{len(stations)} reachable")
            stations = alive
            self.post(self.refresh_sources)

        if self._launch_cancelled("preparing to record"):
            return
        if args.workers <= 0:
            args.workers = max(4, min(16, len(stations)))
        target = args.hours * 3600 if args.hours else float("inf")
        state = RunState(target, self.outdir)
        prime_from_manifest(state, args)
        sampler = LengthSampler(args.min_sec, args.max_sec)
        q: "queue.Queue" = queue.Queue()

        (self.outdir / "run_config.json").write_text(json.dumps(
            build_run_config(args, stations, "gui"),
            ensure_ascii=False, indent=2), encoding="utf-8")

        try:
            run_lock = acquire_dataset_lock(self.outdir, "collection")
        except RuntimeError as exc:
            log(f"cannot start collection: {exc}")
            self.post(self._collection_finished)
            return
        # last chance to bail out: hold the lock only if we really start
        if self.launch_cancel.is_set():
            release_dataset_lock(run_lock)
            self._launch_cancelled("reserving the dataset")
            return

        labellers = [Labeller(i, args, state, q) for i in range(args.workers)]
        recorders = [Recorder(st, args, state, sampler, q) for st in stations]
        self.engine = {"state": state, "queue": q, "recorders": recorders,
                       "labellers": labellers, "stations": stations,
                       "args": args, "target": target, "draining": False,
                       "dataset_lock": run_lock}
        self.launching = False
        for t in labellers:
            t.start()
        for t in recorders:
            t.start()
        # Stop pressed in the instant between the last check and here: honour it
        if self.launch_cancel.is_set():
            log("start cancelled as recording began; stopping again")
            self.post(self.stop_collection)
            return
        log(f"recording {len(stations)} station(s) -> {self.outdir} | "
            f"default model {backend_kind(args)} {backend_model(args)} at "
            f"{resolve_endpoint(args)} | {args.workers} ASR workers")
        log(f"  {args.workers} ASR worker(s) label each clip as soon as it is "
            f"written; recording never waits for transcription")
        for lang, prof in sorted(getattr(args, "_route_table", {}).items()):
            log(f"  route {lang:<12} -> {prof['label']} ({prof['model']})")

    def stop_collection(self):
        eng = self.engine
        if not eng:
            # still preparing: cancel the launch instead of doing nothing
            if self.launching:
                self.launch_cancel.set()
                self.stop_btn.configure(state="disabled")
                self.run_status.set("cancelling... (finishing stream checks "
                                    "already running)")
                log("cancel requested: stopping before recording starts")
            return
        eng["state"].stop.set()
        eng["draining"] = True
        self.stop_btn.configure(state="disabled")
        self.run_status.set("finishing current clips, labelling the rest...")
        log("stop requested: closing streams, draining the ASR queue")
        self._thread(self._drain_engine, eng)

    def _drain_engine(self, eng):
        try:
            for t in eng["recorders"]:
                t.join()
            eng["queue"].join()
            for _ in eng["labellers"]:
                eng["queue"].put(None)
            for t in eng["labellers"]:
                t.join()
            try:
                write_exports(self.outdir,
                              [Station.from_dict(s, i)
                               for i, s in enumerate(self.stations)])
            except Exception as exc:                       # noqa: BLE001
                log(f"export failed: {exc!r}")
            log("run complete")
        finally:
            release_dataset_lock(eng.get("dataset_lock"))
            self.post(self._collection_finished)

    def _collection_finished(self):
        self.engine = None
        self.launching = False
        self.launch_cancel.clear()
        if self.close_when_idle:
            self._shutdown()
            return
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.run_status.set("not running")
        self.progress.configure(value=0)
        self._set_busy(False)
        self.refresh_dataset()

    # -- transcripts ---------------------------------------------------
    def _transcript_view(self, row: dict) -> tuple:
        """(status text, its dot, {column: value}, tags) of one clip."""
        models = int(row.get("n_models") or 0)
        agreement = _finite(row.get("model_agreement"))
        state = clip_state(row)
        status = STATES[state]
        if state == "check":
            status = ("Maybe cut off" if row.get("transcript_issue") == "cut_off"
                      else needs_check(row).capitalize())
        elif state == "failed":
            status = "Waiting" if row.get("status") == "pending" else "Failed"
        elif state == "approved" and row.get("edited"):
            status = "Corrected"
        tags = {"excluded": ("dropped",), "empty": ("empty",),
                "failed": ("empty",)}.get(state, ())
        return status, self.dots[state], {
            "time": str(row.get("recorded_at_utc") or "").replace(
                "T", " ")[:16],
            "station": row.get("station_name") or row.get("station_id", ""),
            "lang": pretty_lang(row.get("asr_lang")) or "-",
            "dur": fmt_mmss(row.get("duration_sec")),
            "models": "1" if models < 2 else f"{models}" + (
                f" ({agreement:.0%})" if agreement is not None else ""),
            "text": transcript_line(row)}, tags

    def _add_transcript_row(self, row: dict, at_top=True):
        status, dot, values, tags = self._transcript_view(row)
        iid = self.tr_tree.insert("", 0 if at_top else "end", text=status,
                                  image=dot, values=list(values.values()),
                                  tags=tags)
        self.transcript_rows[iid] = row
        return iid

    def reload_transcripts(self, show: str = ""):
        """Apply the filters. `show` is the id of a clip to select."""
        self._drop_search()
        rows = dedupe_rows(read_manifest(self.outdir / "metadata.jsonl"))
        self.tr_language_combo.configure(values=["All languages"] + sorted(
            {pretty_lang(r["asr_lang"]) for r in rows if r.get("asr_lang")}))
        needle = self.tr_filter.get().strip().lower()
        if needle:
            def hit(r):
                blob = " ".join(str(r.get(k, "")) for k in
                                ("station_id", "station_name", "country",
                                 "region", "category", "station_language",
                                 "asr_lang", "text")).lower()
                return needle in blob
            rows = [r for r in rows if hit(r)]
        wanted = TRANSCRIPT_VIEWS.get(self.tr_view.get())
        if wanted:
            rows = [r for r in rows if wanted(r)]
        language = self.tr_language.get()
        if language != "All languages":
            rows = [r for r in rows
                    if pretty_lang(r.get("asr_lang")) == language]
        column, backwards = self.tr_sort
        if column != "time":
            order = list(STATES)
            rows.sort(key={
                "#0": lambda r: order.index(clip_state(r)),
                "station": lambda r: str(r.get("station_name") or "").lower(),
                "lang": lambda r: pretty_lang(r.get("asr_lang")) or "~",
                "dur": lambda r: float(r.get("duration_sec") or 0),
                "models": lambda r: (int(r.get("n_models") or 0),
                                     -(_finite(r.get("model_agreement"))
                                       or 0)),
                "text": lambda r: str(r.get("text") or "").lower(),
            }[column], reverse=backwards)
        elif backwards:
            rows.reverse()                    # the file is oldest first
        self.tr_rows = rows
        self.tr_page = next((n // PAGE_SIZE for n, r in enumerate(rows)
                             if show and r.get("id") == show), 0)
        self._fill_transcripts(show)

    def _drop_search(self):
        """A reload that is still waiting would undo what is shown now."""
        if self.search_later:
            self.root.after_cancel(self.search_later)
            self.search_later = None

    def _fill_transcripts(self, show: str = ""):
        """Put one page of the filtered clips into the list."""
        self.clear_transcripts()
        total, start = len(self.tr_rows), self.tr_page * PAGE_SIZE
        rows = self.tr_rows[start:start + PAGE_SIZE]
        for row in rows:
            iid = self._add_transcript_row(row, at_top=False)
            if show and row.get("id") == show:
                self.tr_tree.selection_set(iid)
                self.tr_tree.see(iid)
        self.tr_count.set(f"{start + 1:,} to {start + len(rows):,} of {total:,}"
                          if rows else "No clips here")
        for child in self.page_bar.winfo_children():
            child.destroy()
        last = max(0, (total - 1) // PAGE_SIZE)
        if not last:
            return
        near = {0, last, *range(max(0, self.tr_page - 1),
                                min(last, self.tr_page + 1) + 1)}
        steps, before = [("\u2039", self.tr_page - 1)], -1
        for n in sorted(near):
            if n - before > 1:
                steps.append(("\u2026", None))
            steps.append((str(n + 1), n))
            before = n
        steps.append(("\u203a", self.tr_page + 1))
        for text, page in steps:
            if page is None:
                self.ttk.Label(self.page_bar, text=text,
                               style="Muted.TLabel").pack(side="left", padx=4)
                continue
            here = page == self.tr_page and text.isdigit()
            self.ttk.Button(
                self.page_bar, text=text,
                style="PageOn.TButton" if here else "Page.TButton",
                state="normal" if 0 <= page <= last else "disabled",
                command=lambda p=page: self._turn_page(p)).pack(
                side="left", padx=1)

    def _turn_page(self, page: int):
        self.tr_page = page
        self._fill_transcripts()

    def _sort_transcripts(self, column: str):
        """Click a heading to sort by it, click again to turn it round."""
        old, backwards = self.tr_sort
        self.tr_sort = (column, not backwards if column == old
                        else column in ("time", "dur", "models"))
        for name in ("#0", *self.tr_tree["columns"]):
            text = self.tr_tree.heading(name, "text").rstrip(" \u25b2\u25bc")
            if name == column:
                text += " \u25bc" if self.tr_sort[1] else " \u25b2"
            self.tr_tree.heading(name, text=text)
        self.reload_transcripts()

    def _select_page(self):
        self.tr_tree.selection_set(self.tr_tree.get_children())
        return "break"

    def bulk(self, action: str):
        """Approve, exclude or include every selected clip."""
        from tkinter import messagebox
        chosen = [(iid, self.transcript_rows[iid])
                  for iid in self.tr_tree.selection()
                  if iid in self.transcript_rows]
        if action == "approve":               # nothing to approve without text
            chosen = [(iid, r) for iid, r in chosen if r.get("text")]
        if not chosen:
            messagebox.showinfo("Nothing selected", "Select one or more clips "
                                "with a transcript first.", parent=self.root)
            return
        patches = {}
        for _, row in chosen:
            patch = {"reviewed": True}
            if action != "approve":
                patch["keep"] = action == "include" and bool(row.get("text"))
                patch["note"] = "excluded by hand" if action == "exclude" else (
                    "" if row.get("note") == "excluded by hand"
                    else row.get("note", ""))
            patches[row["id"]] = patch
            row.update(patch)
        update_manifest_rows(
            self.outdir, patches,
            lock=self.engine["state"].lock if self.engine else None)
        for iid, row in chosen:
            self._refresh_line(iid, row)
        done = {"approve": "approved", "exclude": "excluded",
                "include": "included"}[action]
        self.edit_status.set(f"{len(chosen)} {done}")
        log(f"{len(chosen)} clip(s) {done}")
        self.refresh_dataset()

    def _refresh_line(self, iid: str, row: dict):
        status, dot, values, tags = self._transcript_view(row)
        self.tr_tree.item(iid, text=status, image=dot, tags=tags,
                          values=list(values.values()))

    def clear_transcripts(self):
        self.tr_tree.delete(*self.tr_tree.get_children())
        self.transcript_rows.clear()
        self.editing_iid = None

    def _show_transcript(self, _event=None):
        sel = self.tr_tree.selection()
        self.bulk_button.configure(text="Bulk actions" + (
            f" ({len(sel)})" if len(sel) > 1 else ""))
        if not sel:
            return
        row = self.transcript_rows.get(sel[0])
        if not row:
            return
        self.editing_iid = sel[0]
        flags = []
        if row.get("edited"):
            flags.append("text edited by hand")
        if row.get("lang_edited"):
            flags.append(f"language set by hand (model said "
                         f"{pretty_lang(row.get('asr_lang_original')) or '?'})")
        if not flags and row.get("reviewed"):
            flags.append("approved")
        if row.get("keep") is False:
            flags.append("EXCLUDED from the training export")
        problem = needs_check(row)
        self.detail_title.set(
            f"{row.get('station_name') or row.get('station_id', '?')}, "
            f"{fmt_mmss(row.get('duration_sec'))}"
            + (f"  -  {problem}" if problem else ""))
        facts = [
            row.get("country"), f"heard {pretty_lang(row.get('asr_lang'))}"
            if row.get("asr_lang") else "",
            row.get("stt_gateway") or row.get("asr_model"),
            f"{int(row.get('n_words_timed') or 0)} timed words"
            if row.get("n_words_timed") else "", row.get("note"),
            *flags, row.get("audio_path")]
        self.detail_meta.set("  |  ".join(str(f) for f in facts if f))
        self.compare_btn.configure(
            state="normal" if row.get("transcripts") else "disabled")
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", row.get("text") or "")
        self.detail_text.edit_modified(False)
        self.save_btn.configure(state="disabled")
        self._set_lang_choice(row.get("asr_lang"))
        self.edit_status.set("")
        self._load_sound(row)

    def _key_on_clips(self, action: str):
        if len(self.tr_tree.selection()) > 1:
            self.bulk(action)
        elif action == "approve":
            self.approve_transcript()
        else:
            self.set_keep(False)

    # -- listening -----------------------------------------------------
    def _load_sound(self, row: dict):
        """Put a clip into the player; a reload of the list keeps it playing."""
        same = self.heard.get("id") == row["id"]
        self.heard = row
        if same:
            return
        self._stop_playing()
        pcm, why = b"", ""
        path = self.outdir / (row.get("audio_path") or "missing")
        try:
            with wave.open(str(path), "rb") as wf:
                if (wf.getframerate(), wf.getnchannels(), wf.getsampwidth()) == (
                        SAMPLE_RATE, CHANNELS, SAMPLE_WIDTH):
                    pcm = wf.readframes(wf.getnframes())
                else:
                    pcm = decode_audio_file(path, self.base_args.ffmpeg)
        except FileNotFoundError:
            why = "The audio file of this clip is not there any more"
        except (OSError, EOFError, wave.Error, RuntimeError) as exc:
            why = f"This audio file cannot be read: {exc}"
        self.player.load(pcm)
        self.wave.show(pcm, why)
        self.play_btn.configure(state="normal" if pcm else "disabled")
        self._show_play_time()
        if pcm and self.auto_play.get() and self.nb.current == "transcripts":
            self.toggle_play()

    def _show_play_time(self):
        self.play_time.set(f"{fmt_mmss(int(self.player.position))} / "
                           f"{fmt_mmss(self.player.length)}")

    def toggle_play(self):
        if not self.player.pcm:
            return
        if self.player.playing:
            self._stop_playing()
            return
        self._find_words()
        self.player.ffmpeg = self.base_args.ffmpeg
        try:
            self.player.play()
        except (OSError, RuntimeError) as exc:
            log(f"cannot play here ({exc}); opening another program")
            self.play_selected()
            return
        self.play_btn.configure(text="Pause")
        self._play_tick()

    def _stop_playing(self):
        self.player.pause()
        if self.play_later:
            self.root.after_cancel(self.play_later)
            self.play_later = None
        self.play_btn.configure(text="Play")
        self.detail_text.tag_remove("now", "1.0", "end")

    def _find_words(self):
        """Match the word times of the model with the text on the screen."""
        self.word_spots = []
        row = self.heard
        if not row.get("words_json"):
            return
        try:
            words = normalize_word_timings(json.loads(
                (self.outdir / row["words_json"]).read_text(encoding="utf-8")))
        except (OSError, ValueError):
            return
        spots = word_positions(self.detail_text.get("1.0", "end-1c"), words)
        if spots:
            self.word_spots = [
                (word["start"], word["end"], spot, spot + len(
                    word["word"].strip())) for word, spot in zip(words, spots)]

    def _play_tick(self):
        if self._closing or not self.player.playing:
            return
        now = self.player.position
        self.wave.move(now)
        self._show_play_time()
        self.detail_text.tag_remove("now", "1.0", "end")
        spot = next(((lo, hi) for begin, end, lo, hi in self.word_spots
                     if begin <= now < max(end, begin + 0.12)), None)
        if spot:
            self.detail_text.tag_add("now", f"1.0+{spot[0]}c", f"1.0+{spot[1]}c")
            self.detail_text.see(f"1.0+{spot[0]}c")
        if now >= self.player.length or self.nb.current != "transcripts":
            self._stop_playing()
            return
        self.play_later = self.root.after(40, self._play_tick)

    def _seek(self, seconds: float):
        try:
            self.player.seek(seconds)
        except (OSError, RuntimeError) as exc:
            log(f"cannot play: {exc}")
        self.wave.move(self.player.position)
        self._show_play_time()

    def _speed_chosen(self, event=None):
        going = self.player.playing
        self._stop_playing()
        self.player.speed = float(self.play_speed.get().rstrip("x"))
        if event:
            event.widget.selection_clear()
        if going:
            self.toggle_play()

    def _set_lang_choice(self, value) -> None:
        """Point the language box at this clip, even for an unlisted code."""
        code = norm_lang(value)
        values = [display for display, _ in self._lang_choices]
        display = next((d for d, c in self._lang_choices if c == code), "")
        if code and not display:
            display = f"{pretty_lang(code)} ({code})"
            values = values + [display]
        self.detail_lang_combo.configure(values=values)
        self.detail_lang.set(display or "(unknown)")

    def _selected_lang_code(self) -> str:
        display = self.detail_lang.get()
        for text, code in self._lang_choices:
            if text == display:
                return code
        # an unlisted code shown as "Name (code)"
        match = re.search(r"\(([^)]+)\)\s*$", display or "")
        return norm_lang(match.group(1)) if match else ""

    def save_language(self):
        iid, row = self._edit_target()
        if not row:
            return
        code = self._selected_lang_code()
        if code == norm_lang(row.get("asr_lang")):
            self.edit_status.set("language unchanged")
            return
        station = station_context_from_row(row)
        expected = [value for value in
                    (station.expected_langs or [station.language])
                    if value and value != "unknown"]
        patch = {
            "asr_lang": code,
            "asr_lang_norm": norm_lang(code),
            "lang_match": (langs_agree(code, expected)
                           if code and expected else None),
            "lang_edited": True,
            "reviewed": True,
            "lang_edited_at_utc": utcnow().isoformat(timespec="seconds"),
        }
        # keep what the model said, once, and drop its confidence: it described
        # the machine guess, not this hand-set value
        if not row.get("asr_lang_original"):
            patch["asr_lang_original"] = row.get("asr_lang") or ""
        if row.get("asr_lang_prob") not in (None, ""):
            patch["asr_lang_prob"] = ""
        self._write_row_changes(
            iid, row, patch,
            f"language set to {pretty_lang(code) or 'unknown'}")

    def _on_detail_modified(self, _event=None):
        if self.detail_text.edit_modified():
            self.word_spots = []              # they belong to the old text
            if getattr(self, "editing_iid", None):
                self.save_btn.configure(state="normal")
                self.edit_status.set("unsaved changes")

    def _edit_target(self):
        from tkinter import messagebox
        iid = getattr(self, "editing_iid", None)
        row = self.transcript_rows.get(iid) if iid else None
        if not row:
            messagebox.showinfo("Nothing selected",
                                "Pick a clip in the list first.",
                                parent=self.root)
            return None, None
        return iid, row

    def _write_row_changes(self, iid: str, row: dict, patch: dict, note: str):
        """Persist a patch to metadata.jsonl and refresh the views."""
        row.update(patch)
        lock = self.engine["state"].lock if self.engine else None
        touched = update_manifest_rows(self.outdir, {row["id"]: patch},
                                      lock=lock)
        if not touched:
            self.edit_status.set("clip not found in metadata.jsonl")
            log(f"could not update {row['id']}: not in the manifest")
            return
        self._refresh_line(iid, row)
        self._set_lang_choice(row.get("asr_lang"))
        self.edit_status.set(note)
        log(f"{note}: {row['id']}")
        self.refresh_dataset()

    def save_transcript(self):
        iid, row = self._edit_target()
        if not row:
            return
        new_text = self.detail_text.get("1.0", "end").strip()
        old_text = (row.get("text") or "").strip()
        if new_text == old_text:
            self.detail_text.edit_modified(False)
            self.save_btn.configure(state="disabled")
            self.edit_status.set("no change")
            return
        patch = {
            "text": new_text,
            "n_chars": len(new_text),
            "n_words": len(new_text.split()),
            "edited": True,
            "reviewed": True,
            "keep": bool(new_text),
            "status": "ok",
            "edited_at_utc": utcnow().isoformat(timespec="seconds"),
        }
        dur = float(row.get("duration_sec") or 0)
        patch["chars_per_sec"] = round(len(new_text) / dur, 3) if dur else 0.0
        # keep the machine output once, so you can always compare or restore
        if not row.get("text_original"):
            patch["text_original"] = old_text
        if not new_text:
            patch["note"] = "cleared by hand"
        elif row.get("transcript_issue") or str(
                row.get("note") or "").startswith("empty transcript"):
            patch["note"] = ""              # a person has settled the doubt
        patch["transcript_issue"] = ""
        self.detail_text.edit_modified(False)
        self.save_btn.configure(state="disabled")
        self._write_row_changes(iid, row, patch, "saved edited transcript")

    def revert_transcript(self):
        iid, row = self._edit_target()
        if not row:
            return
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", row.get("text") or "")
        self.detail_text.edit_modified(False)
        self.save_btn.configure(state="disabled")
        self.edit_status.set("reverted to the saved text")
        del iid

    def restore_machine_transcript(self):
        iid, row = self._edit_target()
        if not row:
            return
        original = row.get("text_original")
        if not original:
            self.edit_status.set("this clip was never edited")
            return
        patch = {
            "text": original,
            "n_chars": len(original),
            "n_words": len(original.split()),
            "edited": False,
            "keep": bool(original),
            "text_original": "",
        }
        dur = float(row.get("duration_sec") or 0)
        patch["chars_per_sec"] = round(len(original) / dur, 3) if dur else 0.0
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", original)
        self.detail_text.edit_modified(False)
        self.save_btn.configure(state="disabled")
        self._write_row_changes(iid, row, patch, "restored the machine version")

    def approve_transcript(self):
        iid, row = self._edit_target()
        if not row:
            return
        if str(self.save_btn.cget("state")) == "normal":
            self.save_transcript()            # typed but not saved yet
        self._write_row_changes(iid, row, {"reviewed": True}, "approved")
        following = self.tr_tree.next(iid)
        if following:
            self.tr_tree.selection_set(following)
            self.tr_tree.see(following)

    def set_keep(self, keep: bool):
        iid, row = self._edit_target()
        if not row:
            return
        patch = {"keep": bool(keep), "reviewed": True}
        if not keep:
            patch["note"] = "excluded by hand"
        elif row.get("note") == "excluded by hand":
            patch["note"] = ""
        self._write_row_changes(iid, row, patch,
                               "included in the dataset" if keep
                               else "excluded from the dataset")

    def purge_unusable_rows(self):
        """One click for the rows that clutter this list: no usable transcript.

        Audio cleanup only deletes files and leaves the row behind, so this is
        the only thing that makes a failed or pending entry actually disappear.
        """
        from tkinter import messagebox
        if not self._cleanup_allowed():
            return
        categories = list(PURGE_CATEGORIES)
        try:
            preview = purge_dataset_rows(self.outdir, categories, delete=False)
        except (RuntimeError, ValueError) as exc:
            messagebox.showerror("Cannot remove rows", str(exc), parent=self.root)
            return
        if not preview["count"]:
            messagebox.showinfo(
                "Nothing to remove",
                "Every clip in the manifest has a usable transcript.",
                parent=self.root)
            return
        counts = "\n".join(
            f"  {preview['counts'][name]:>5}  {PURGE_LABELS[name]}"
            for name in PURGE_CATEGORIES if preview["counts"][name])
        retryable = (preview["counts"]["failed"]
                     + preview["counts"]["pending"])
        warning = ""
        if retryable:
            warning = (f"\n{retryable} of these are retryable. Most failures "
                       f"are gateway timeouts, not bad audio, so "
                       f"'Fix failed, empty and cut-off clips' on the Dataset "
                       f"page usually recovers them.\n")
        if not messagebox.askyesno(
                "Remove these rows from the dataset?",
                f"{preview['count']} row(s) have no usable transcript:\n\n"
                f"{counts}\n\n"
                f"This removes the rows from metadata.jsonl and deletes "
                f"{preview['audio_files']} audio file(s) "
                f"({preview['bytes'] / (1024 * 1024):.1f} MiB, "
                f"{fmt_hms(preview['duration_sec'])}).\n{warning}\n"
                f"A copy of every removed row is appended to "
                f"{REMOVED_ROWS_NAME} first.\n\nContinue?",
                icon="warning", parent=self.root):
            log("row removal cancelled; nothing was changed")
            return

        self._set_busy(True, "removing unusable rows...")

        def work():
            try:
                result = purge_dataset_rows(
                    self.outdir, categories, delete=True,
                    expected_fingerprint=preview["fingerprint"])
                error = None
            except (RuntimeError, ValueError) as exc:
                result, error = None, str(exc)

            def finish():
                self._set_busy(False)
                if error:
                    messagebox.showerror("Removal refused", error,
                                         parent=self.root)
                    return
                self.reload_transcripts()
                self.refresh_dataset()
                log(f"removed {result['removed_rows']} manifest row(s) and "
                    f"{result['deleted_files']} audio file(s); copies kept in "
                    f"{REMOVED_ROWS_NAME}")
                messagebox.showinfo(
                    "Rows removed",
                    f"Removed {result['removed_rows']} row(s).\n"
                    f"Deleted {result['deleted_files']} audio file(s).\n"
                    f"Failures: {len(result['failed'])}.\n\n"
                    f"Copies were saved to {REMOVED_ROWS_NAME}.",
                    parent=self.root)

            self.post(finish)

        self._thread(work)

    def _selected_transcript(self):
        sel = self.tr_tree.selection()
        return self.transcript_rows.get(sel[0]) if sel else None

    def play_selected(self):
        row = self._selected_transcript()
        if not row or not row.get("audio_path"):
            return
        path = self.outdir / row["audio_path"]
        if path.exists():
            self._open_path(path)

    def copy_selected(self):
        row = self._selected_transcript()
        if not row:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(row.get("text") or "")

    # -- dataset -------------------------------------------------------
    def refresh_dataset(self):
        rows = dedupe_rows(read_manifest(self.outdir / "metadata.jsonl"))
        self.any_clips = bool(rows)
        states = [clip_state(r) for r in rows]
        self.nb.badge("transcripts", states.count("check"))
        usable = [r for r in rows if r.get("keep") and r.get("text")]

        def length(some):
            return fmt_time(sum(float(r.get("duration_sec") or 0)
                                for r in some))

        for key, value in (
                ("clips", f"{len(rows):,}"), ("audio", length(rows)),
                ("usable", length(usable)),
                ("check", f"{states.count('check'):,}"),
                ("empty", f"{states.count('empty'):,}"),
                ("failed", f"{states.count('failed'):,}")):
            self.ds_tiles[key].set(value)
        self.ds_summary.set(
            f"Saved in {self.outdir.resolve()}. \"Still needed\" is the usable "
            "audio that would bring a group level with the largest one."
            if rows else f"No clips yet. They will be saved in {self.outdir}")

        name = self.ds_group.get()
        key = DATASET_GROUPS[name]
        groups = _agg(rows, key)
        bars = self._shares(rows, key, 8)
        count = sum(1 for g in groups if g["usable_hours"] > 0)
        even = (sum(sec for _, sec, _, _ in bars) / count if count > 1 else 0)
        self.ds_chart.ranking(bars, even, fit=True)
        self.ds_verdict.set(
            f"Usable audio by {name.lower()}"
            + (f": {balance_report(rows, key)['verdict']}" if count > 1
               else ""))
        self.ds_tree.delete(*self.ds_tree.get_children())
        for g in groups:
            # mark groups that have clearly less than an even share
            low = count > 1 and g["usable_hours"] * 3600 < 0.7 * even
            self.ds_tree.insert(
                "", "end", tags=("under",) if low else (), values=(
                    group_name(g[key]), f"{g['segments']:,}", g["audio_hms"],
                    g["usable_hms"], f"{g['share_pct']:.0f}%",
                    g["parity_need_hms"], g["labelled"], g["empty"],
                    g["failed"], g["asr_langs_detected"]))
        if rows:
            self._show_board(rows)

    def rebuild_exports(self):
        if self.busy:
            return
        self._set_busy(True, "rebuilding exports...")

        def work():
            try:
                write_exports(self.outdir,
                              [Station.from_dict(s, i)
                               for i, s in enumerate(self.stations)])
            except Exception as exc:                        # noqa: BLE001
                log(f"export failed: {exc!r}")
            self.post(lambda: (self.refresh_dataset(), self._set_busy(False)))

        self._thread(work)

    def _cleanup_allowed(self) -> bool:
        from tkinter import messagebox
        if self.engine:
            messagebox.showwarning(
                "Collection is active",
                "Stop the run and wait for ASR draining to finish before auditing "
                "or deleting audio.", parent=self.root)
            return False
        return not self.busy

    def cleanup_unusable_audio(self):
        """One click for everything that can never reach the training export."""
        if not self._cleanup_allowed():
            return
        self._run_cleanup(list(CLEANUP_UNUSABLE))

    def cleanup_interrupted_audio(self):
        if not self._cleanup_allowed():
            return
        dialog = CleanupScopeDialog(self.root)
        if not dialog.result:
            return
        self._run_cleanup(dialog.result)

    def _run_cleanup(self, categories: list):
        """Preview the exact file set, confirm once, then delete that set."""
        from tkinter import messagebox
        if not self._cleanup_allowed():
            return
        try:
            preview = cleanup_dataset_audio(self.outdir, categories, delete=False)
        except (RuntimeError, ValueError) as exc:
            messagebox.showerror("Cleanup unavailable", str(exc), parent=self.root)
            return
        if not preview["count"]:
            messagebox.showinfo(
                "Nothing to clean",
                "No audio matches those classes, so nothing was deleted.\n\n"
                "Failed clips are worth another try with 'Fix failed, empty and "
                "cut-off clips' before deleting them.", parent=self.root)
            return
        counts = "\n".join(
            f"  {CLEANUP_LABELS[name]}: {preview['counts'][name]}"
            for name in CLEANUP_CATEGORIES if preview["counts"][name])
        examples = "\n".join(
            f"  {item['relative_path']}" for item in preview["candidates"][:6])
        if preview["count"] > 6:
            examples += f"\n  ... and {preview['count'] - 6} more"
        confirmed = messagebox.askyesno(
            "Permanently delete audited audio?",
            f"Audit found {preview['count']} file(s), "
            f"{fmt_hms(preview['duration_sec'])}, "
            f"{preview['bytes'] / (1024 * 1024):.1f} MiB.\n\n"
            f"Selected classes:\n{counts}\n\nExamples:\n{examples}\n\n"
            "Delete these files permanently? This cannot be undone.",
            icon="warning", parent=self.root)
        if not confirmed:
            log("cleanup preview cancelled; nothing was deleted")
            return

        self._set_busy(True, "deleting confirmed audio...")

        def work():
            try:
                result = cleanup_dataset_audio(
                    self.outdir, categories, delete=True,
                    expected_fingerprint=preview["fingerprint"])
                error = None
            except (RuntimeError, ValueError) as exc:
                result, error = None, str(exc)

            def finish():
                self._set_busy(False)
                if error:
                    messagebox.showerror("Cleanup refused", error, parent=self.root)
                    return
                self.refresh_dataset()
                self.reload_transcripts()
                messagebox.showinfo(
                    "Cleanup complete",
                    f"Deleted {len(result['deleted'])} file(s).\n"
                    f"Updated {result['updated_rows']} manifest row(s).\n"
                    f"Failures: {len(result['failed'])}.", parent=self.root)

            self.post(finish)

        self._thread(work)

    def run_retry(self):
        if self.busy or self.engine or self.launching:
            return
        args = self._collect_args("retry")
        args.retry_empty = True
        args.retry_pending = True
        problem = chain_unusable_reason(args)
        if problem:
            from tkinter import messagebox
            messagebox.showinfo("No model is ready", "Get the free model or "
                                "add an API key on the Models page first.", parent=self.root)
            return
        self._background("Fixing clips", cmd_retry, args)

    def open_outdir(self):
        self.outdir.mkdir(parents=True, exist_ok=True)
        self._open_path(self.outdir)

    def open_file(self, name: str):
        from tkinter import messagebox
        path = self.outdir / name
        if not path.exists():
            messagebox.showinfo("Not there yet",
                                f"{name} does not exist yet.\nCollect some "
                                f"clips, or press 'Export now'.",
                                parent=self.root)
            return
        self._open_path(path)

    @staticmethod
    def _open_path(path: Path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(path))                    # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:                            # noqa: BLE001
            log(f"could not open {path}: {exc!r}")

    def _clear_log(self):
        self.log_lines.clear()
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    # -- periodic refresh ----------------------------------------------
    def _tick(self):
        if getattr(self, "_closing", False):
            return
        try:
            self._pump_ui_queue()
            self._pump_log()
            if self.engine:
                self._pump_engine()
        except Exception as exc:                            # noqa: BLE001
            log(f"ui refresh error: {exc!r}", level=3)
        finally:
            self._maybe_refresh_keys()
            # do not queue another tick once the window has gone away
            try:
                if not self._closing and self.root.winfo_exists():
                    self._tick_id = self.root.after(self.POLL_MS, self._tick)
            except Exception:                               # noqa: BLE001
                pass

    def _maybe_refresh_keys(self):
        """Repaint the key view on its own cadence.

        Key usage changes whenever a clip is labelled -- by this window, by a
        command-line run, or by another window -- so this runs on a timer of its
        own rather than only while a run is active here, and stays outside the
        engine pump so a failure there cannot freeze it.
        """
        try:
            self._key_ticks = getattr(self, "_key_ticks", 0) + 1
            every = 3 if self.engine else 8      # ~1.2s live, ~3.2s idle
            if self._key_ticks % every == 0:
                self.refresh_keys()
        except Exception as exc:                            # noqa: BLE001
            log(f"key view refresh error: {exc!r}", level=3)

    def _pump_log(self):
        if not self.log_lines:
            return
        chunk = []
        while self.log_lines:
            chunk.append(self.log_lines.popleft())
        self.log_text.configure(state="normal")
        self.log_text.insert("end", "\n".join(chunk) + "\n")
        if int(self.log_text.index("end-1c").split(".")[0]) > 4000:
            self.log_text.delete("1.0", "1500.0")
        self.log_text.configure(state="disabled")
        self.log_text.see("end")

    def _pump_engine(self):
        eng = self.engine
        state = eng["state"]
        with state.lock:
            status = {k: dict(v) for k, v in state.station_status.items()}
            recorded = state.recorded_seconds
            labelled_s = state.labelled_seconds
            n_clips = state.n_recorded
            n_empty = state.n_empty
            n_failed = state.n_failed
            inflight = len(state.asr_inflight)
            mib = state.bytes_written / (1024 * 1024)
            elapsed = time.monotonic() - state.started_at
            new_rows = []
            while state.recent_rows:
                new_rows.append(state.recent_rows.popleft())

        target = eng["target"]
        rate = recorded / elapsed if elapsed > 0 else 0
        self.stat_vars["audio"].set(fmt_time(recorded))
        self.stat_vars["labelled"].set(fmt_time(labelled_s))
        self.stat_vars["clips"].set(str(n_clips))
        self.stat_vars["rate"].set(f"{rate:.1f}x real time")
        self.stat_vars["queue"].set(str(eng["queue"].qsize() + inflight))
        self.stat_vars["empty"].set(str(n_empty))
        self.stat_vars["failed"].set(str(n_failed))
        self.stat_vars["disk"].set(f"{mib:,.0f} MiB")
        if target == float("inf"):
            self.progress.configure(mode="indeterminate")
            self.stat_vars["eta"].set("no limit")
        else:
            pct = min(100.0, 100 * recorded / target)
            self.progress.configure(mode="determinate", value=pct)
            left = (target - recorded) / rate if rate > 0 and recorded < target else 0
            self.stat_vars["eta"].set(fmt_time(left) if left > 0 else "-")
            if not eng["draining"]:
                self.run_status.set(f"{pct:.0f}% of the target")
                self.header_status.set(f"Recording radio, {pct:.0f}%")

        for st in eng["stations"]:
            s = status.get(st.id, {})
            phase = s.get("phase", "starting")
            vals = (st.name or st.id, st.language, st.country_code or "-", phase,
                    str(s.get("detail", ""))[:34], s.get("clips", 0),
                    s.get("labelled", 0),
                    pretty_lang(s.get("last_lang", "")) or "-")
            tag = ("rec",) if phase == "recording" else (
                ("warn",) if phase in ("stalled", "reconnecting", "gave-up",
                                       "connecting") else ())
            if self.live_tree.exists(st.id):
                self.live_tree.item(st.id, values=vals, tags=tag)
            else:
                self.live_tree.insert("", "end", iid=st.id, values=vals,
                                      tags=tag)

        if new_rows:
            # new clips appear on top of an unfiltered first page; any other
            # view stays as it is while somebody works in it
            if (self.nb.current == "transcripts" and self.tr_page == 0
                    and self.tr_sort == ("time", True)
                    and self.tr_view.get() == "All clips"
                    and self.tr_language.get() == "All languages"
                    and not self.tr_filter.get().strip()):
                at_top = self.tr_tree.yview()[0] == 0
                for row in new_rows:
                    self.tr_rows.insert(0, row)
                    self._add_transcript_row(row, at_top=True)
                kids = self.tr_tree.get_children()
                for extra in kids[PAGE_SIZE:]:
                    if extra not in self.tr_tree.selection():
                        self.tr_tree.delete(extra)
                        self.transcript_rows.pop(extra, None)
                if at_top and kids:
                    self.tr_tree.see(kids[0])
                self.tr_count.set(f"1 to {min(len(kids), PAGE_SIZE):,} of "
                                  f"{len(self.tr_rows):,}")

        if (not eng["draining"] and state.stop.is_set()):
            self.stop_collection()
        elif (not eng["draining"]
              and all(not t.is_alive() for t in eng["recorders"])):
            log("every recorder stopped")
            self.stop_collection()

    # -- lifecycle -----------------------------------------------------
    def _on_close(self):
        from tkinter import messagebox
        if self.launching and not self.engine:
            # closing while preparing: cancel and let the launch thread unwind
            self.launch_cancel.set()
            self.close_when_idle = True
            self.run_status.set("cancelling, then closing...")
            log("close requested while preparing: cancelling the start")
            return
        if self.engine:
            if not messagebox.askyesno(
                    "Still recording",
                    "A run is in progress. Stop recording, finish every queued "
                    "transcription, save exports, and then close?\n\n"
                    "The window will remain open while it drains. If the process "
                    "is force-terminated, saved clips remain status=pending and "
                    "can be retried.",
                    parent=self.root):
                return
            self.close_when_idle = True
            if not self.engine.get("draining"):
                self.stop_collection()
            else:
                self.run_status.set("finishing queued transcripts, then closing...")
            return
        if "train" in self.jobs and not messagebox.askyesno(
                "Training is running",
                "Closing stops it. You can continue it later from the last "
                "saved point.\n\nClose anyway?", parent=self.root):
            return
        if self.mic and not messagebox.askyesno(
                "Recording your voice", "This take has not been saved yet.\n\n"
                "Close and lose it?", parent=self.root):
            return
        self._shutdown()

    def _shutdown(self):
        """Stop the refresh loop before tearing the window down."""
        self._closing = True
        self._stop_everything()
        self._stop_playing()
        self.player.close()
        if self.export_later:
            self.root.after_cancel(self.export_later)
            self._export_quietly()
        self._drop_search()
        pending = getattr(self, "_tick_id", None)
        if pending is not None:
            try:
                self.root.after_cancel(pending)
            except Exception:                               # noqa: BLE001
                pass
            self._tick_id = None
        self.root.destroy()

    def run(self):
        self.root.mainloop()

    # -- own voice -----------------------------------------------------
    def _voice_shown(self):
        if not self.mics:
            self.find_mics()
        self.refresh_voice()

    def find_mics(self):
        self.mic_status.set("Looking for microphones...")

        def work():
            found = list_microphones(self.base_args.ffmpeg)

            def show():
                self.mics = found
                self.mic_combo.configure(values=[name for _, name in found])
                if found and self.voice_mic.get() not in [n for _, n in found]:
                    self.voice_mic.set(found[0][1])
                self.mic_status.set(
                    "Press Record and speak normally." if found else
                    "No microphone was found. Plug one in, allow access to it "
                    "in the system settings, then press Look again.")
            self.post(show)

        self._thread(work)

    def _own_audio_blocked(self) -> bool:
        """Say why own audio cannot be added right now."""
        from tkinter import messagebox
        if self.engine or self.launching:
            messagebox.showinfo(
                "Radio is being recorded",
                "Stop the radio recording first. Both write to the same "
                "dataset.", parent=self.root)
            return True
        if self.busy:
            messagebox.showinfo("One moment", f"{self.header_status.get()}\n\n"
                                "Try again when this has finished.",
                                parent=self.root)
            return True
        return False

    def toggle_mic(self):
        if self.voice_view.get() == "read" and not self.mic:
            if not self.sentences:
                self.mic_status.set("Choose a list of sentences first.")
                return
            if self.sentences_from not in [
                    group_name(p.stem) for p in resource_path(
                        "assets/sentences").glob("*.txt")] and (
                    self.voice_lang.get().strip() in ("", AUTO_LANGUAGE)):
                self.mic_status.set("Choose the language of your sentences "
                                    "first.")
                return
        if self.mic:
            self._finish_take()
        elif not self._own_audio_blocked():
            device = dict((n, v) for v, n in self.mics).get(
                self.voice_mic.get(), "")
            try:
                self.mic = MicRecorder(self.base_args.ffmpeg, device)
            except (OSError, RuntimeError) as exc:
                self.mic_status.set(f"Cannot record: {exc}")
                return
            self._set_busy(True, "Recording your voice")
            self._remember(speaker=self.voice_name.get().strip())
            self.mic_btn.configure(
                text="Stop and save" if self.voice_view.get() == "read"
                else "Stop and transcribe")
            self.mic_status.set("Recording. Press the button again when you "
                                "are done.")
            self._mic_tick()

    def _mic_tick(self):
        mic = self.mic
        if not mic or self._closing:
            return
        self.mic_time.set(fmt_mmss(mic.seconds))
        # a square root makes quiet speech visible without clipping loud speech
        self.mic_level.configure(value=min(100, (mic.level / 9000) ** 0.5 * 100))
        if not mic.running:
            self._finish_take()
            return
        if mic.seconds > 3 and max(frame_levels(
                bytes(mic.pcm[-3 * BYTES_PER_SEC:])), default=0) < SILENCE_RMS:
            self.mic_status.set("Nothing can be heard. Is the right microphone "
                                "selected and switched on?")
        else:
            self.mic_status.set("Recording. Press the button again when you "
                                "are done.")
        self.root.after(100, self._mic_tick)

    def _finish_take(self):
        mic, self.mic = self.mic, None
        pcm = mic.stop()
        self.mic_btn.configure(text="Record")
        self.mic_level.configure(value=0)
        self._set_busy(False)
        if len(pcm) < BYTES_PER_SEC // 2:
            self.mic_status.set("Nothing was recorded. "
                                + (mic.error or "Speak for at least a second."))
            return
        if self.voice_view.get() == "read":
            self._save_sentence(pcm)
        else:
            self._add_own([(lambda: pcm, "microphone", "")])

    def import_audio(self):
        from tkinter import filedialog
        if self._own_audio_blocked():
            return
        names = filedialog.askopenfilenames(
            parent=self.root, title="Import audio or video files",
            filetypes=[("Audio and video",
                        " ".join(f"*{x}" for x in AUDIO_FILE_TYPES)),
                       ("All files", "*.*")])
        if names:
            ffmpeg = self.base_args.ffmpeg
            self._add_own([
                (lambda p=Path(n): decode_audio_file(p, ffmpeg), "file",
                 Path(n).name) for n in names])

    def _add_own(self, takes):
        """Save and transcribe takes in the background: (load, source, name)."""
        language = self.voice_lang.get().strip()
        station = own_station(self.voice_name.get(),
                              "unknown" if language in ("", AUTO_LANGUAGE)
                              else language)
        args = self._collect_args("record")
        problem = chain_unusable_reason(args, station)
        args.transcribe = not problem
        if not problem:
            problem = self._also_problem(args)
            if problem:
                args._also_profiles = []
        if problem:
            log(f"own recording: {problem}")
        self._set_busy(True, "Transcribing your audio")
        self.mic_status.set("Transcribing..." if args.transcribe else
                            "Saving. No model is ready, so it will not be "
                            "transcribed yet.")

        def work():
            added, failures = [], []
            for load, source, name in takes:
                try:
                    added += add_own_audio(
                        args, load(), station, source, name,
                        on_row=lambda row: self.post(self.refresh_voice))
                except Exception as exc:                    # noqa: BLE001
                    failures.append(f"{name or 'recording'}: {exc}")
                    log(f"could not add {name or 'the recording'}: {exc}")
            self._export_quietly()

            def finish():
                self._set_busy(False)
                self.refresh_dataset()
                self.reload_transcripts()
                self.refresh_voice()
                said = sum(bool(r.get("text")) for r in added)
                self.mic_status.set(
                    failures[0][:200] if failures else
                    "Saved. Get a model on the Models page, then press "
                    "\"Fix failed, empty and cut-off clips\" on the Dataset "
                    "page." if not args.transcribe else
                    f"Done: {said} of {len(added)} clip(s) have a transcript."
                    if added else "Nothing was added.")
            self.post(finish)

        self._thread(work)

    def _export_quietly(self):
        try:
            write_exports(self.outdir, [Station.from_dict(s, i) for i, s
                                        in enumerate(self.stations)],
                          quiet=True)
        except Exception as exc:                            # noqa: BLE001
            log(f"export failed: {exc!r}")

    def refresh_voice(self):
        rows = [r for r in dedupe_rows(
            read_manifest(self.outdir / "metadata.jsonl")) if is_own_voice(r)]
        tree = self.voice_tree
        tree.delete(*tree.get_children())
        for row in reversed(rows[-500:]):
            tree.insert("", "end", iid=row["id"], values=(
                str(row.get("recorded_at_utc") or "").replace("T", " ")[:16],
                row.get("station_name", ""),
                pretty_lang(row.get("asr_lang")
                            or row.get("station_language")) or "-",
                fmt_mmss(row.get("duration_sec")), transcript_line(row)))

    # -- more than one model -------------------------------------------
    def _refresh_also_menu(self):
        """One tick per model, in the menu under "Ask more models"."""
        for profile in self.profiles:
            self.also_vars.setdefault(profile["id"],
                                      self.tk.BooleanVar(value=False))
        self.also_menu.delete(0, "end")
        active = self._active_profile()
        for profile in self.profiles:
            if active and profile["id"] == active["id"]:
                self.also_vars[profile["id"]].set(False)
                continue
            ready = self._ready(profile)
            if not ready:
                self.also_vars[profile["id"]].set(False)
            self.also_menu.add_checkbutton(
                label=profile["label"] + (
                    "" if ready else f"  ({self._lacks(profile)})"),
                variable=self.also_vars[profile["id"]],
                state="normal" if ready else "disabled",
                command=self._show_also)
        self._show_also()

    def _also_chosen(self) -> list:
        return [p for p in self.profiles
                if p["id"] in self.also_vars and self.also_vars[p["id"]].get()]

    def _show_also(self):
        names = [p["label"] for p in self._also_chosen()]
        self.also_button.configure(
            text=" + ".join(names) if len(names) in (1, 2)
            else f"{len(names)} models" if names else "None")

    def _also_problem(self, args) -> str:
        for name, eff in also_args(args):
            reason = gateway_unusable_reason(eff)
            if reason:
                return f"{name}: {reason}"
        return ""

    def ask_more_models(self):
        """Send clips that are already in the dataset to more models."""
        from tkinter import messagebox
        if self.busy or self.engine or self.launching:
            messagebox.showinfo("One moment", "Wait until the current work has "
                                "finished.", parent=self.root)
            return
        chosen = {self.transcript_rows[i]["id"]
                  for i in self.tr_tree.selection()
                  if i in self.transcript_rows} \
            if self.nb.current == "transcripts" else set()
        dialog = MoreModelsDialog(self.root, self.look, [
            (p, self._ready(p)) for p in self.profiles], len(chosen))
        if not dialog.result:
            return
        args = self._collect_args("multi")
        args._also_profiles = copy.deepcopy(dialog.result["models"])
        args.sample = dialog.result["sample"]
        args._only_ids = chosen
        plan = multi_plan(args, self.outdir)
        if not plan:
            messagebox.showinfo("Nothing to do", "Every clip already has an "
                                "answer from these models.", parent=self.root)
            return
        hours = sum(float(row.get("duration_sec") or 0) * len(extras)
                    for row, _, extras in plan)
        if not messagebox.askokcancel(
                "Ask more models",
                f"{len(plan):,} clips, {fmt_time(hours)} of audio in total, will "
                "be sent to:\n\n" + "\n".join(
                    f"  {p['label']}" for p in dialog.result["models"])
                + "\n\nThese services may charge for it.", parent=self.root):
            return
        self._background("Asking more models", cmd_multi, args)

    def _background(self, message, command, args):
        """Run a command-line command without freezing the window."""
        self._set_busy(True, message)

        def work():
            try:
                command(args)
            except (Exception, SystemExit) as exc:          # noqa: BLE001
                log(f"{message.lower()} failed: {exc}")

            def finish():
                self._set_busy(False)
                self.refresh_dataset()
                self.reload_transcripts()
            self.post(finish)

        self._thread(work)

    def compare_models(self):
        iid, row = self._edit_target()
        if not row or not row.get("transcripts"):
            return
        chosen = CompareDialog(self.root, self.look, row).result
        if not chosen:
            return
        text = chosen.get("text") or ""
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", text)
        self.detail_text.edit_modified(False)
        self._write_row_changes(iid, row, {
            "text": text, "n_chars": len(text), "n_words": len(text.split()),
            "asr_model": chosen.get("model", ""),
            "stt_gateway": chosen.get("gateway", ""),
            "stt_backend": chosen.get("backend", ""),
            "stt_endpoint": chosen.get("endpoint", ""),
            "words_json": "", "n_words_timed": 0,
            "keep": bool(text), "reviewed": True, "transcript_issue": "",
        }, f"using {chosen.get('gateway') or chosen.get('model')}")

    # -- train ---------------------------------------------------------
    def _training_folder(self) -> Path:
        return self.outdir / "training" / self.train_kind.get()

    def _train_voices(self) -> dict:
        rows = dedupe_rows(read_manifest(self.outdir / "metadata.jsonl"))
        return {str(r.get("station_name")): r["station_id"] for r in rows
                if is_own_voice(r) and r.get("station_id")}

    def refresh_train(self):
        """Count, in the background, what the chosen model could learn from."""
        kind = self.train_kind.get()
        if kind == "tts":
            voices = self._train_voices()
            self.train_voice_combo.configure(values=list(voices))
            if self.train_voice.get() not in voices:
                self.train_voice.set(next(iter(voices), ""))
            voice = voices.get(self.train_voice.get(), "")
            self.train_language_combo.pack_forget()
            self.voice_box.pack(anchor="w", pady=(self.look.px(6), 0),
                                before=self.train_start_label)
            self.train_base_combo.configure(state="disabled")
        else:
            voice = ""
            self.voice_box.pack_forget()
            self.train_language_combo.pack(
                anchor="w", pady=(self.look.px(6), 0),
                before=self.train_start_label)
            self.train_base_combo.configure(state="readonly")
        self._update_train_hint()
        checked = self.train_checked.get()
        chosen = self.train_language.get()
        languages = [] if chosen == "All languages" else [chosen]
        self.train_summary.set("Counting...")
        self.train_ticket = ticket = object()

        def work():
            rows = dedupe_rows(read_manifest(self.outdir / "metadata.jsonl"))
            found = sorted({pretty_lang(training_language(r)) for r in rows
                            if training_language(r)})
            plan = plan_training(rows, self.outdir, kind, checked, languages,
                                 voice)

            def show():
                if self.train_ticket is not ticket:
                    return                    # an older count, already outdated
                self.train_plan = plan
                self.train_language_combo.configure(
                    values=["All languages"] + found)
                self._show_train_plan(kind, bool(rows))
            self.post(show)

        self._thread(work)

    def _show_train_plan(self, kind, any_rows):
        pieces, skipped = self.train_plan
        seconds = sum(p["end"] - p["start"] for p in pieces)
        lines = [f"{len(pieces):,} clips, {fmt_time(seconds)} of speech."]
        if not any_rows:
            lines = ["The dataset is empty. Record or import something first."]
        elif kind == "tts" and not pieces:
            lines = ["A voice needs recordings of your own. Make them on the "
                     "My voice page; radio clips are never used for this."]
        elif pieces:
            advice = training_advice(kind, seconds)
            if advice:
                lines.append(advice[0].upper() + advice[1:] + ".")
        if skipped:
            lines.append("Left out: " + ", ".join(
                f"{count:,} {reason}" for reason, count in
                sorted(skipped.items(), key=lambda x: -x[1])) + ".")
        self.train_summary.set("\n".join(lines))
        self._update_use_button()

    def _update_train_hint(self):
        kind = self.train_kind.get()
        if self.train_scratch.get():
            self.train_hint.set(
                "Your own weights, learned only from your clips. "
                + ("Expect to need hundreds of hours before it understands "
                   "speech well." if kind == "stt" else
                   "Expect to need many hours of one voice."))
        elif kind == "stt":
            self.train_hint.set(
                STT_BASES.get(self.train_base.get(), ("", ""))[1])
        else:
            self.train_hint.set(
                "Uses SpeechT5, which learned English. Other languages are "
                "experimental; the folder also works with Piper, which is "
                "better at them.")

    def _update_use_button(self):
        kind = self.train_kind.get()
        done = (self._training_folder() / "my-model" / "config.json").exists()
        running = "serve" in self.jobs
        self.use_btn.configure(
            text="Stop my model" if running else
            "Use my model" if kind == "stt" else "Say something...",
            state="normal" if running or done else "disabled")

    def prepare_training(self, then=None):
        from tkinter import messagebox
        if self.busy or "train" in self.jobs:
            return
        kind, folder = self.train_kind.get(), self._training_folder()
        pieces = self.train_plan[0]
        if len(pieces) < 3:
            messagebox.showinfo("Not enough clips",
                                self.train_summary.get(), parent=self.root)
            return
        if kind == "tts" and not self.voice_ok.get():
            messagebox.showinfo("Whose voice is it?", VOICE_NOTICE
                                + "\n\nTick the box to confirm.",
                                parent=self.root)
            return
        azure = self.train_azure.get()
        self._set_busy(True, "Making the training folder")

        def work():
            try:
                summary = write_training_folder(
                    self.outdir, folder, kind, pieces, azure,
                    on_step=lambda n, total: n % 25 == 0 and self.post(
                        lambda: self.train_state.set(
                            f"Writing clip {n:,} of {total:,}")))
                error = ""
            except (OSError, RuntimeError) as exc:
                summary, error = None, str(exc)

            def finish():
                self._set_busy(False)
                if error:
                    self.train_state.set("Could not make the folder")
                    self._train_print(error + "\n")
                    return
                self.train_state.set("The folder is ready")
                self._train_print(
                    f"{summary['clips']} clips in {folder}\n" + "".join(
                        f"  {name}: {count}\n" for name, count
                        in summary["splits"].items()) + "".join(
                        f"  {name}\n" for name in summary["azure"]))
                self._update_use_button()
                if then:
                    then()
            self.post(finish)

        self._thread(work)

    def cloud_training(self):
        """Pack the clips for the notebook, then open it in the browser."""
        import webbrowser
        from tkinter import messagebox
        if not messagebox.askokcancel(
                "Train for free on Google Colab",
                "Google Colab lends you a computer with a graphics card. You "
                "need a Google account.\n\n"
                "RaDUO now makes one .zip file with your clips and transcripts "
                "and opens the web page. You upload the file there yourself, "
                "so your clips go to Google.\n\nContinue?", parent=self.root):
            return

        def pack():
            self._set_busy(True, "Packing the clips")
            folder = self._training_folder()

            def work():
                try:
                    done, error = pack_training_folder(folder), None
                except OSError as exc:
                    done, error = None, exc

                def finish():
                    self._set_busy(False)
                    if error:
                        self._train_print(f"Could not pack the clips: {error}\n")
                        return
                    self.train_state.set("Ready to upload")
                    self._train_print(
                        f"\nUpload this file ({done.stat().st_size / 1e6:,.1f} "
                        f"MB):\n  {done}\n\nThe steps are on the web page that "
                        f"just opened:\n  {COLAB_URL}\n\nWhen it is finished, "
                        "choose \"Bring in a finished model\" here.\n")
                    self._open_path(done.parent)
                    webbrowser.open(COLAB_URL)
                self.post(finish)

            self._thread(work)

        self.prepare_training(then=pack)

    def bring_model(self):
        """Use a my-model.zip that was trained on another computer."""
        from tkinter import filedialog, messagebox
        if self.busy or self.jobs:
            messagebox.showinfo("One moment", "Wait until the current work has "
                                "finished, or stop it.", parent=self.root)
            return
        name = filedialog.askopenfilename(
            parent=self.root, title="The my-model.zip you downloaded",
            filetypes=[("Trained model", "*.zip")])
        if not name:
            return
        folder, kind = self._training_folder(), self.train_kind.get()
        self._set_busy(True, "Unpacking the model")

        def work():
            error = None
            try:
                if not (folder / "use.py").exists():
                    # a computer that never prepared this kind of training
                    folder.mkdir(parents=True, exist_ok=True)
                    copy_training_scripts(folder, kind)
                    (folder / "pack.json").write_text("{}", encoding="utf-8")
                unpack_model(Path(name), folder)
            except (OSError, RuntimeError, zipfile.BadZipFile) as exc:
                error = exc

            def finish():
                self._set_busy(False)
                if error:
                    messagebox.showwarning("That did not work", str(error),
                                           parent=self.root)
                    return
                self.train_state.set("Your model is here")
                self._train_print("The model is ready. Press the button above "
                                  "to use it. The first use installs PyTorch "
                                  "(2 to 6 GB).\n")
                self._update_use_button()
            self.post(finish)

        self._thread(work)

    def start_training(self):
        """Continue an interrupted training, or make a new folder and start."""
        from tkinter import messagebox
        if self.busy or "train" in self.jobs:
            return
        folder = self._training_folder()
        unfinished = ((folder / "my-model" / "checkpoints").is_dir()
                      and not (folder / "my-model" / "config.json").exists())
        if unfinished:
            answer = messagebox.askyesnocancel(
                "Continue training?",
                "An earlier training was interrupted.\n\nYes: continue it.\n"
                "No: start again with the clips you have now.",
                parent=self.root)
            if answer is None:
                return
            if answer:
                self._run_training()
                return
        self.prepare_training(then=self._run_training)

    def _run_training(self):
        options = []
        if self.train_kind.get() == "stt":
            options += ["--base", STT_BASES[self.train_base.get()][0]]
        if self.train_scratch.get():
            options.append("--from-scratch")
        self.train_btn.configure(state="disabled")
        self.train_stop.configure(state="normal")
        self.train_state.set("Training")

        def finished(code):
            self.train_btn.configure(state="normal")
            self.train_stop.configure(state="disabled")
            self.train_state.set(
                "Finished: your model is ready" if code == 0 else
                "Stopped. Start training again to continue."
                if code is None else "Training failed, see below")
            self._update_use_button()

        if not self._start_job("train", "train.py", options, finished):
            finished(1)

    def _start_job(self, name, script, options, finished) -> bool:
        """Run a script of the training folder and show what it prints."""
        try:
            command = training_command(self._training_folder(), script, options)
            process = subprocess.Popen(
                command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                env=outside_env(PYTHONIOENCODING="utf-8",
                                PYTHONUNBUFFERED="1"),
                **({} if sys.platform.startswith("win")
                   else {"start_new_session": True}), **HIDDEN)
        except (OSError, RuntimeError) as exc:
            self._train_print(f"{exc}\n")
            return False
        self.jobs[name] = process

        def read():
            # progress bars redraw one line with \r, so read pieces, not lines
            decode = codecs.getincrementaldecoder("utf-8")("replace").decode
            while True:
                piece = os.read(process.stdout.fileno(), 4096)
                if not piece:
                    break
                self.post(lambda t=decode(piece): self._train_print(t))
            code = process.wait()
            process.stdout.close()

            def done():
                stopped = self.jobs.pop(name, None) is None
                finished(None if stopped else code)
            self.post(done)

        self._thread(read)
        return True

    def _stop_job(self, name):
        process = self.jobs.pop(name, None)
        if not process:
            return
        try:
            if sys.platform.startswith("win"):
                subprocess.run(["taskkill", "/F", "/T", "/PID",
                                str(process.pid)], capture_output=True, **HIDDEN)
            else:
                os.killpg(process.pid, signal.SIGTERM)
        except (OSError, subprocess.SubprocessError) as exc:
            log(f"could not stop {name}: {exc}")

    def _train_print(self, text):
        box = self.train_log
        box.configure(state="normal")
        for n, part in enumerate(re.split("(\r\n|\n|\r)", text)):
            if part == "\r":
                self.train_return = True        # next text replaces the line
            elif part in ("\n", "\r\n"):
                self.train_return = False
                box.insert("end", "\n")
            elif part:
                if getattr(self, "train_return", False):
                    box.delete("end-1c linestart", "end-1c")
                    self.train_return = False
                box.insert("end", part)
        if int(box.index("end-1c").split(".")[0]) > 3000:
            box.delete("1.0", "1000.0")
        box.see("end")
        box.configure(state="disabled")

    def use_my_model(self):
        from tkinter import filedialog, simpledialog
        if "serve" in self.jobs:
            self._stop_job("serve")
            return
        if self.train_kind.get() == "tts":
            text = simpledialog.askstring(
                "Say something", "What should your voice say?",
                parent=self.root)
            if not text:
                return
            target = filedialog.asksaveasfilename(
                parent=self.root, defaultextension=".wav",
                initialfile="speech.wav", filetypes=[("WAV audio", "*.wav")])
            if not target:
                return
            self.train_state.set("Speaking...")

            def spoken(code):
                self.train_state.set("Saved" if code == 0 else
                                     "That did not work, see below")
                self._update_use_button()
                if code == 0:
                    self._open_path(Path(target))
            self._start_job("speak", "use.py",
                            ["--out", target, "--", text], spoken)
            return

        add_my_model(self.models_path)
        self.reload_profiles()

        def closed(_code):
            self.train_state.set("Your model has stopped")
            self._update_use_button()

        if self._start_job("serve", "use.py", [], closed):
            self.train_state.set("Your model is running. Choose \"My trained "
                                 "model\" on the Radio page.")
            self._update_use_button()

    def open_training_folder(self):
        folder = self._training_folder()
        if folder.is_dir():
            self._open_path(folder)
        else:
            self.train_state.set("There is no folder yet")

    def _stop_everything(self):
        """Leave no microphone, server or training behind when closing."""
        if self.mic:
            self.mic.stop()
            self.mic = None
        for name in list(self.jobs):
            self._stop_job(name)


def cmd_gui(args) -> int:
    try:
        import tkinter                                      # noqa: F401
    except ImportError:
        log("the window needs tkinter, which this Python does not have. On "
            "Debian or Ubuntu run: sudo apt install python3-tk. Everything "
            "also works from the command line, see `guide`")
        return 2
    RadioDatasetApp(args).run()
    return 0


def cmd_export(args) -> int:
    stations = None
    if Path(args.config).exists():
        try:
            stations = load_stations(Path(args.config))
        except SystemExit:
            stations = None
    write_exports(Path(args.outdir), stations)
    return 0


def cmd_stats(args) -> int:
    rows = dedupe_rows(read_manifest(Path(args.outdir) / "metadata.jsonl"))
    if not rows:
        log("empty manifest")
        return 1
    for key, title in (("station_language", "LANGUAGE"), ("region", "REGION"),
                       ("country", "COUNTRY"), ("category", "CATEGORY"),
                       ("station_id", "STATION")):
        print(f"\n== by {title} ==")
        print(f"{key:<26}{'audio':>10}{'usable':>10}{'share':>8}{'parity+':>10}"
              f"{'clips':>7}{'lbl':>6}{'empty':>7}{'err':>5}{'rate':>7}")
        for g in _agg(rows, key):
            print(f"{str(g[key])[:25]:<26}{g['audio_hms']:>10}"
                  f"{g['usable_hms']:>10}{g['share_pct']:>7.1f}%"
                  f"{g['parity_need_hms']:>10}{g['segments']:>7}"
                  f"{g['labelled']:>6}{g['empty']:>7}{g['failed']:>5}"
                  f"{g['label_rate']:>7.2f}")
        if key != "station_id":
            print("   " + balance_line(rows, key))
    total = sum(float(r.get("duration_sec") or 0) for r in rows)
    kept = [r for r in rows if r.get("keep")]
    kept_s = sum(float(r.get("duration_sec") or 0) for r in kept)
    print(f"\ntotal: {fmt_hms(total)} over {len(rows)} clips | "
          f"usable (non-empty transcript): {fmt_hms(kept_s)} over {len(kept)} clips")
    return 0


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="radio_dataset.py",
        description="Record radio or your own voice, transcribe it and build "
                    "a speech dataset. Without a command the window opens.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=False)

    def common(sp):
        sp.add_argument("--config", default=DEFAULT_CONFIG, help="station list JSON")
        sp.add_argument("--outdir", default=DEFAULT_OUTDIR, help="dataset directory")
        sp.add_argument("--ffmpeg", default=os.environ.get("FFMPEG", "ffmpeg"))
        sp.add_argument("--only", action="append",
                        help="keep only stations matching this text in their "
                             "id/language/region/country/category; repeatable")
        sp.add_argument("--exclude", action="append",
                        help="drop stations matching this text; repeatable")
        return sp

    sp = common(sub.add_parser("probe", help="check every stream is reachable"))
    sp.add_argument("--probe-seconds", type=parse_seconds_spec, default="4-10",
                    metavar="SEC|MIN-MAX",
                    help="probe length; a range like 4-10 picks a random "
                         "duration per station")
    sp.add_argument("--probe-workers", type=int, default=6)
    sp.set_defaults(func=cmd_probe)

    sp = common(sub.add_parser("collect", help="record + label (main command)"))
    sp.add_argument("--hours", type=float, default=10.0,
                    help="stop after this many hours of audio (0 = unbounded)")
    sp.add_argument("--max-runtime", type=float, default=0,
                    help="wall-clock safety limit in hours (0 = none)")
    sp.add_argument("--min-sec", type=float, default=None,
                    help="override the random buckets with a uniform minimum")
    sp.add_argument("--max-sec", type=float, default=None,
                    help="override the random buckets with a uniform maximum")
    sp.add_argument("--gap", type=float, default=0.0,
                    help="idle seconds between clips per station")
    sp.add_argument("--warmup", type=float, default=2.0,
                    help="seconds discarded after each (re)connect")
    sp.add_argument("--min-sec-keep", type=float, default=10.0,
                    help="discard truncated clips shorter than this")
    sp.add_argument("--silence-rms", type=int, default=120,
                    help="drop clips quieter than this RMS (0 = keep everything)")
    sp.add_argument("--pause-wait", type=float, default=6.0,
                    help="keep a clip running up to this many extra seconds "
                         "until the speaker pauses, so sentences are not cut "
                         "in half (0 = stop exactly on time)")
    sp.add_argument("--stall-grace", type=float, default=45.0,
                    help="extra seconds before a stream counts as stalled")
    sp.add_argument("--max-stream-failures", type=int, default=8)
    sp.add_argument("--workers", type=int, default=0,
                    help="parallel ASR requests (0 = auto from station count)")
    sp.add_argument("--drop-empty", action="store_true",
                    help="delete audio whose transcript comes back empty")
    sp.add_argument("--resume", action="store_true",
                    help="count clips already in metadata.jsonl towards --hours")
    sp.add_argument("--max-backlog", type=int, default=250,
                    help="skip recording new clips while this many are still "
                         "waiting for ASR (0 = never skip)")
    sp.add_argument("--no-preflight", dest="preflight", action="store_false",
                    default=True,
                    help="skip the automatic stream check before recording")
    sp.add_argument("--report-every", type=float, default=60.0)
    sp.add_argument("--status-every", type=float, default=25.0,
                    help="print the live per-station status board this often "
                         "(0 = never)")
    sp.add_argument("--xlsx-every", type=float, default=300.0,
                    help="refresh dataset.xlsx this often while running (0 = only at end)")
    sp.set_defaults(func=cmd_collect)

    sp = common(sub.add_parser("retry", help="re-run ASR on failed clips"))
    sp.add_argument("--retry-empty", action="store_true",
                    help="also retry clips that returned an empty transcript")
    sp.add_argument("--retry-pending", action="store_true",
                    help="also label status=pending clips left by interruption, "
                         "adopt, or merge")
    sp.set_defaults(func=cmd_retry)

    sp = common(sub.add_parser(
        "multi", help="send clips you already have to more models (--also) "
                      "and measure how well they agree"))
    sp.add_argument("--sample", type=int, default=0,
                    help="only this many randomly chosen clips (0 = all)")
    sp.add_argument("--seed", type=int, default=0,
                    help="sampling seed, for a repeatable selection")
    sp.add_argument("--redo", action="store_true",
                    help="ask again even when a clip already has that "
                         "model's transcript")
    sp.add_argument("--workers", type=int, default=4,
                    help="how many clips to process at once")
    sp.set_defaults(func=cmd_multi)

    def own_audio(sp):
        sp.add_argument("--name", default="My voice",
                        help="who is speaking; each name gets its own folder")
        sp.add_argument("--language", default="unknown",
                        help="language spoken, e.g. english or malay")
        sp.add_argument("--split-sec", type=float, default=OWN_MAX_CLIP_SEC,
                        help="cut longer audio into clips of at most this "
                             "length, at pauses (0 = keep it whole)")
        sp.add_argument("--no-transcribe", dest="transcribe",
                        action="store_false", default=True,
                        help="only save the audio; label it later with "
                             "retry --retry-pending")
        return sp

    sp = own_audio(common(sub.add_parser(
        "record", help="record your own voice from the microphone")))
    sp.add_argument("--seconds", type=float, default=0.0,
                    help="stop after this long (0 = until you press Enter)")
    sp.add_argument("--device", default="",
                    help="microphone to use, from --list-devices")
    sp.add_argument("--list-devices", action="store_true",
                    help="show the microphones that can be used, then exit")
    sp.set_defaults(func=cmd_record)

    sp = own_audio(common(sub.add_parser(
        "import", help="add audio or video files you already have")))
    sp.add_argument("files", nargs="+", metavar="FILE",
                    help="files, or folders to search for audio")
    sp.set_defaults(func=cmd_import)

    def training(name, help_text, func):
        sp = common(sub.add_parser(name, help=help_text))
        sp.add_argument("kind", choices=list(TRAIN_KINDS),
                        help="stt = speech-to-text, tts = text-to-speech")
        sp.add_argument("--folder", default="",
                        help="training folder (default: OUTDIR/training/KIND)")
        sp.set_defaults(func=func)
        return sp

    for name, help_text, func in (
            ("prepare", "make a folder from the dataset that can train a "
             "speech-to-text or text-to-speech model", cmd_prepare),
            ("train", "fine-tune a model on your dataset, or build your own",
             cmd_train)):
        sp = training(name, help_text, func)
        sp.add_argument("--checked-only", action="store_true",
                        help="use only transcripts a person has approved")
        sp.add_argument("--only-language", action="append", default=[],
                        help="use only this language; repeatable")
        sp.add_argument("--language", default="",
                        help="language of clips whose language is unknown")
        sp.add_argument("--voice", default="",
                        help="tts: whose voice, when there are several")
        sp.add_argument("--i-have-permission", action="store_true",
                        help="tts: this is your voice, or the speaker agreed")
        sp.add_argument("--azure", action="store_true",
                        help="also write zips for Azure Custom Speech / voice")
        sp.add_argument("--zip", action="store_true",
                        help="also pack the folder for free training on Google "
                             "Colab")
    sp.add_argument("--base", default="",
                    help="model to start from, e.g. openai/whisper-small")
    sp.add_argument("--from-scratch", action="store_true",
                    help="build your own model from zero instead of "
                         "fine-tuning; needs far more data")
    sp.add_argument("--epochs", type=float, default=0,
                    help="stt: how often to go through all clips (default 5)")
    sp.add_argument("--steps", type=int, default=0,
                    help="tts: training steps (default 4000)")
    sp.add_argument("--batch", type=int, default=0,
                    help="clips per step; lower it if memory runs out")

    sp = training("use-model", "run the speech-to-text model you trained, or "
                  "speak with your trained voice", cmd_use_model)
    sp.add_argument("words", nargs="*",
                    help="tts: what to say; stt: WAV files (none = serve the "
                         "model to RaDUO)")
    sp.add_argument("--out", default="", help="tts: WAV file to write")

    sp = common(sub.add_parser(
        "discover", help="find new stations on radio-browser.info and verify them"))
    sp.add_argument("--language", action="append", default=[],
                    help="radio-browser language name; repeatable")
    sp.add_argument("--country", action="append", default=[],
                    help="radio-browser country name; repeatable")
    sp.add_argument("--per-query", type=int, default=5,
                    help="verified stations to keep per language/country")
    sp.add_argument("--candidates", type=int, default=30,
                    help="candidates to fetch per query")
    sp.add_argument("--min-bitrate", type=int, default=32)
    sp.add_argument("--tag", action="append",
                    help="radio-browser tag filter; repeatable")
    sp.add_argument("--speech-only", action="store_true",
                    help="prefer news/talk and drop obvious music-only streams")
    sp.add_argument("--combine", action="store_true",
                    help="send language and country together, e.g. "
                         "--language tamil --countrycode MY --combine finds "
                         "Tamil stations in Malaysia (without it you get all "
                         "Tamil stations plus all Malaysian stations)")
    sp.add_argument("--countrycode", action="append", default=[],
                    metavar="CC",
                    help="ISO country code, e.g. SG; more reliable than "
                         "--country; repeatable")
    sp.add_argument("--probe-seconds", type=parse_seconds_spec, default="5-9",
                    metavar="SEC|MIN-MAX")
    sp.add_argument("--probe-workers", type=int, default=8,
                    help="how many candidate streams to test at once. Keep "
                         "this modest: these are other people's servers")
    sp.add_argument("--min-rms", type=int, default=150,
                    help="reject streams that are essentially silent")
    sp.add_argument("--verify-asr", action="store_true",
                    help="require the ASR-detected language to match")
    sp.add_argument("--out", default=f"{DEFAULT_SOURCE_DIR}/discovered.json")
    sp.add_argument("--append", action="store_true",
                    help="merge into the existing --out file")
    sp.set_defaults(func=cmd_discover)

    sp = common(sub.add_parser(
        "cleanup", help="preview or explicitly delete interrupted/untranscribed audio"))
    sp.add_argument(
        "--category", action="append", choices=CLEANUP_CATEGORIES,
        help="class to audit/delete; repeatable. Default: orphan + partial. "
             "pending, asr_error, and empty are never selected implicitly")
    sp.add_argument("--delete", action="store_true",
                    help="perform the deletion after showing the preview")
    sp.add_argument("--yes", action="store_true",
                    help="confirm deletion non-interactively (requires --delete)")
    sp.add_argument("--list-all", action="store_true",
                    help="show every candidate instead of the first 25")
    sp.set_defaults(func=cmd_cleanup)

    sp = common(sub.add_parser(
        "keys", help="show API key status, usage and allowance"))
    sp.add_argument("--set-limit", metavar="DIGEST",
                    help="set the allowance of one key (see the 'key' column)")
    sp.add_argument("--limit", type=float, default=0.0,
                    help="allowance amount for --set-limit (0 = unmetered)")
    sp.add_argument("--unit", choices=list(KEY_UNITS), default="minutes",
                    help="what the allowance is counted in")
    sp.add_argument("--reset", metavar="DIGEST",
                    help="zero one key's counters, e.g. after a billing period")
    sp.add_argument("--enable", metavar="DIGEST",
                    help="re-enable a key that was disabled or is resting")
    sp.set_defaults(func=cmd_keys)

    sp = common(sub.add_parser(
        "purge", help="remove manifest rows that hold no usable transcript "
                      "(failed / pending / empty / excluded / already deleted)"))
    sp.add_argument(
        "--category", action="append", choices=PURGE_CATEGORIES,
        help="row class to remove; repeatable. Default: failed + empty + "
             "excluded + deleted. 'pending' is never selected implicitly "
             "because those clips have not been transcribed yet")
    sp.add_argument("--delete", action="store_true",
                    help="perform the removal after showing the preview")
    sp.add_argument("--yes", action="store_true",
                    help="confirm removal non-interactively (requires --delete)")
    sp.add_argument("--list-all", action="store_true",
                    help="show every row instead of the first 25")
    sp.set_defaults(func=cmd_purge)

    sp = common(sub.add_parser(
        "adopt", help="register recorded WAVs that never got a manifest row "
                      "(e.g. after a run was force-closed)"))
    sp.add_argument("--min-sec-keep", type=float, default=5.0,
                    help="ignore clips shorter than this")
    sp.add_argument("--analyse", action="store_true", default=True,
                    help="compute loudness/voiced-ratio features while adopting")
    sp.add_argument("--no-analyse", dest="analyse", action="store_false")
    sp.add_argument("--dry-run", action="store_true",
                    help="report what would be adopted and change nothing")
    sp.set_defaults(func=cmd_adopt)

    sp = common(sub.add_parser(
        "merge", help="fold other dataset folders into --outdir"))
    sp.add_argument("source", nargs="+",
                    help="dataset folder(s) to import from")
    sp.add_argument("--include-orphans", action="store_true",
                    help="also import WAVs that have no manifest row, as "
                         "status=pending for `retry --retry-pending`")
    sp.add_argument("--keep-missing", action="store_true",
                    help="import manifest rows whose audio file is gone")
    sp.add_argument("--dry-run", action="store_true",
                    help="report what would be imported and change nothing")
    sp.set_defaults(func=cmd_merge)

    sp = common(sub.add_parser("init-config",
                               help="write the built-in roster to --config"))
    sp.add_argument("--force", action="store_true")
    sp.set_defaults(func=cmd_init_config)

    sp = common(sub.add_parser(
        "get-model", help="download the free speech-to-text model that runs on "
                          "this computer"))
    sp.add_argument("size", nargs="?", default="small",
                    choices=list(LOCAL_MODELS), help="default: small")
    sp.set_defaults(func=cmd_get_model)

    sp = common(sub.add_parser(
        "get-ffmpeg", help="download FFmpeg if this computer has none"))
    sp.set_defaults(func=cmd_get_ffmpeg)

    sp = sub.add_parser("guide", help="print the full usage guide")
    sp.set_defaults(func=cmd_guide)

    sp = sub.add_parser("about", help="author, credits and the disclaimer")
    sp.set_defaults(func=cmd_about)

    sp = common(sub.add_parser(
        "gui", help="open the desktop app (this is the default)"))
    sp.set_defaults(func=cmd_gui)

    sp = common(sub.add_parser(
        "crosscheck",
        help="re-label a stratified sample with the other backend and report "
             "agreement (cheap way to spend a limited credit budget)"))
    sp.add_argument("--sample", type=int, default=20,
                    help="how many clips to re-transcribe")
    sp.add_argument("--seed", type=int, default=0,
                    help="sampling seed, for a repeatable selection")
    sp.set_defaults(func=cmd_crosscheck)

    sp = common(sub.add_parser("export", help="rebuild dataset.xlsx and the CSVs"))
    sp.set_defaults(func=cmd_export)

    sp = common(sub.add_parser("stats", help="print dataset breakdowns"))
    sp.set_defaults(func=cmd_stats)

    for sp in sub.choices.values():
        sp.add_argument("--api", default=os.environ.get("ASR_API", DEFAULT_API))
        sp.add_argument("--model", default=os.environ.get("ASR_MODEL", DEFAULT_MODEL))
        sp.add_argument("--timeout", type=float, default=240.0,
                        help="ASR HTTP timeout (s)")
        sp.add_argument("--asr-retries", type=int, default=3)
        sp.add_argument("--send-language", default="auto",
                        help="force a language hint, or 'auto' to let ASR detect")
        sp.add_argument("--log-level", default="normal",
                        choices=list(LOG_LEVELS),
                        help="quiet = progress only, normal = one line per clip, "
                             "verbose = + connect/queue/ASR events, debug = all")
        # ---- speech-to-text backend ----
        sp.add_argument("--backend", default=os.environ.get("STT_BACKEND", "qwen"),
                        choices=sorted(BACKEND_KINDS),
                        help="wire protocol: qwen/openai/custom all speak "
                             "/v1/audio/transcriptions (also OpenRouter and "
                             "Telnyx); elevenlabs speaks /v1/speech-to-text; "
                             "revolab speaks RevoLab's native /v1/stt; "
                             "deepgram posts the audio as the body; inworld "
                             "posts base64 JSON; local runs the free model "
                             "from get-model on this computer")
        sp.add_argument("--profile", default="",
                        help="use a saved profile from --models-file by id or "
                             "label (sets endpoint, model and token together)")
        sp.add_argument("--models-file", default=DEFAULT_MODELS_FILE,
                        help="where speech-to-text profiles are stored")
        sp.add_argument("--token", default="",
                        help="API key sent with each request; several keys for "
                             "the same provider can be comma-separated and are "
                             "rotated when one is rejected. Prefer --token-env "
                             "so secrets stay out of your shell history")
        sp.add_argument("--token-env", default="", metavar="VAR[,VAR...]",
                        help="environment variable(s) holding API keys, tried "
                             "in order; a variable may itself hold several "
                             "comma-separated keys")
        sp.add_argument("--key-cooldown", type=float,
                        default=DEFAULT_KEY_COOLDOWN,
                        help="seconds to park an API key that answers "
                             "401/402/403/429 before trying it again")
        sp.add_argument("--fallback", action="append", default=[],
                        metavar="PROFILE",
                        help="extra gateway to try when the chosen one errors "
                             "or is overloaded; repeatable, tried in order")
        sp.add_argument("--also", action="append", default=[],
                        metavar="PROFILE",
                        help="also send every clip to this model and keep both "
                             "transcripts; repeatable. The best one becomes "
                             "the label and their agreement is recorded")
        sp.add_argument("--recover", choices=("auto", "off"), default="auto",
                        help="auto = when a transcript comes back empty or "
                             "unfinished, send the missing part once more; "
                             "off = never make extra requests")
        sp.add_argument("--failover-threshold", type=int, default=3,
                        help="consecutive failures before a gateway is paused")
        sp.add_argument("--failover-cooldown", type=float, default=120.0,
                        help="seconds to pause a failing gateway")
        sp.add_argument("--route", action="append", default=[],
                        metavar="LANG=PROFILE",
                        help="send one language to a specific model, e.g. "
                             "--route cantonese=qwen-local "
                             "--route tamil=elevenlabs-scribe; repeatable")
        sp.add_argument("--eleven-model", default="scribe_v1",
                        choices=list(ELEVEN_STT_MODELS),
                        help="ElevenLabs speech-to-text model")
        sp.add_argument("--eleven-key-env", default="ELEVENLABS_API_KEY",
                        metavar="VAR",
                        help="environment variable holding the ElevenLabs key "
                             "(the key is never read from or written to disk)")
        sp.add_argument("--eleven-diarize", action="store_true",
                        help="ask Scribe to tag speakers")
        sp.add_argument("--revolab-model", default=REVOLAB_DEFAULT_MODEL,
                        choices=list(REVOLAB_STT_MODELS),
                        help="RevoLab speech-to-text model (aisyah-1.0-pro is "
                             "the accuracy-first option)")
        sp.add_argument("--revolab-key-env", default=REVOLAB_KEY_ENV,
                        metavar="VAR",
                        help="environment variable holding the RevoLab key "
                             "(the key is never read from or written to disk)")
        sp.add_argument("--deepgram-model", default=DEEPGRAM_DEFAULT_MODEL,
                        help="Deepgram model id, e.g. nova-3 or nova-2")
        sp.add_argument("--deepgram-key-env", default=DEEPGRAM_KEY_ENV,
                        metavar="VAR",
                        help="environment variable holding the Deepgram key")
        sp.add_argument("--no-deepgram-smart-format",
                        dest="deepgram_smart_format", action="store_false",
                        default=True,
                        help="ask Deepgram for raw text without punctuation "
                             "and capitalisation")
        sp.add_argument("--deepgram-diarize", action="store_true",
                        help="ask Deepgram to tag speakers")
        sp.add_argument("--inworld-model", default=INWORLD_DEFAULT_MODEL,
                        help="Inworld model id, e.g. inworld/inworld-stt-1")
        sp.add_argument("--inworld-key-env", default=INWORLD_KEY_ENV,
                        metavar="VAR",
                        help="environment variable holding the Inworld key")
        sp.add_argument(
            "--word-timestamps", choices=WORD_TIMESTAMP_MODES, default="auto",
            help="off=no request; auto=request OpenAI verbose word timings and "
                 "downgrade only when fields are explicitly rejected; "
                 "openai=require the gateway to accept those fields")
        sp.add_argument("--save-word-timings", action="store_true", default=True,
                        help="store per-word timings under word_timings/ "
                             "when the backend provides them")
        sp.add_argument("--no-save-word-timings", dest="save_word_timings",
                        action="store_false")
    p._command_names = list(sub.choices)
    return p


def use_program_folder() -> None:
    """Keep the packaged program's files next to it, where people look.

    A double-clicked program starts in an unpredictable folder. If its own
    folder cannot be written to (Program Files), use one in the home folder.
    """
    folder = Path(sys.executable).resolve().parent
    try:
        with open(folder / ".write-test", "w"):
            pass
        (folder / ".write-test").unlink()
    except OSError:
        folder = Path.home() / APP_SHORT_NAME
        folder.mkdir(exist_ok=True)
    os.chdir(folder)
    if not Path(DEFAULT_CONFIG).exists():
        # copied once, so an update never replaces an edited station list
        Path(DEFAULT_CONFIG).parent.mkdir(exist_ok=True)
        shutil.copyfile(resource_path(DEFAULT_CONFIG), DEFAULT_CONFIG)


def outside_env(**extra) -> dict:
    """Environment for programs that are not part of the packaged RaDUO.

    PyInstaller points the library search at its own copies, which would make
    another Python load the wrong ones.
    """
    env = {**os.environ, **extra}
    if getattr(sys, "frozen", False):
        if sys.platform.startswith("win"):
            import ctypes
            ctypes.windll.kernel32.SetDllDirectoryW(None)
        else:
            for name in ("LD_LIBRARY_PATH", "DYLD_LIBRARY_PATH"):
                before = env.pop(f"{name}_ORIG", None)
                env.pop(name, None)
                if before:
                    env[name] = before
    return env


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:                                      # noqa: BLE001
        pass
    if getattr(sys, "frozen", False) and argv is None and sys.argv[1:] in (
            [], ["gui"]):
        use_program_folder()
    parser = build_parser()
    # Bare `python radio_dataset.py` opens the desktop app. Anything that
    # starts with a flag is treated as `collect`, so `--hours 2` still works.
    tokens = list(sys.argv[1:] if argv is None else argv)
    if not tokens:
        tokens = ["gui"]
    elif (tokens[0] not in parser._command_names
            and tokens[0] not in ("-h", "--help")):
        tokens = ["collect"] + tokens
    args = parser.parse_args(tokens)
    set_log_level(getattr(args, "log_level", "normal"))

    profiles = []
    if hasattr(args, "models_file"):
        set_key_state_path(args.models_file)
        profiles = load_profiles(args.models_file)
        args._profiles = profiles
        ENDPOINT_HEALTH.threshold = max(
            1, int(getattr(args, "failover_threshold", 3)))
        ENDPOINT_HEALTH.cooldown = max(
            0.0, float(getattr(args, "failover_cooldown", 120.0)))

        # CLI fallback references are explicit user input: fail early instead
        # of silently shortening the requested chain.
        fallback_ids = []
        for ref in getattr(args, "fallback", []) or []:
            fallback = profile_by_ref(profiles, ref)
            if fallback is None:
                sys.exit(f"no fallback profile '{ref}' in {args.models_file}. "
                         "Available: "
                         + ", ".join(profile["id"] for profile in profiles))
            fallback_ids.append(fallback["id"])
        args.fallback = fallback_ids

        args._also_profiles = []
        for ref in getattr(args, "also", []) or []:
            extra = profile_by_ref(profiles, ref)
            if extra is None:
                sys.exit(f"no model '{ref}' in {args.models_file}. Available: "
                         + ", ".join(profile["id"] for profile in profiles))
            if extra not in args._also_profiles:
                args._also_profiles.append(extra)

    if getattr(args, "profile", ""):
        match = profile_by_ref(profiles, args.profile)
        if match is None:
            sys.exit(f"no profile '{args.profile}' in {args.models_file}. "
                     "Available: "
                     + ", ".join(profile["id"] for profile in profiles))
        apply_profile(args, match)
        args._primary_profile = match
        log(f"profile '{match['label']}': {args.api} "
            f"model={backend_model(args)}", level=0)

    elif (hasattr(args, "models_file") and not args.api
            and args.backend in GENERIC_BACKENDS):
        # nothing was chosen: use the first model that is ready to go
        match = pick_ready_profile(args)
        if match:
            apply_profile(args, match)
            args._primary_profile = match
            log(f"no --profile given, using '{match['label']}'", level=2)

    # Per-language model routing: saved routes first, then explicit CLI
    # overrides. Every table entry points into the same immutable profile list.
    route_table = {}
    if hasattr(args, "models_file"):
        routes = load_routes(args.models_file, profiles)
        for spec in getattr(args, "route", []) or []:
            if "=" not in spec:
                sys.exit(f"--route needs LANG=PROFILE, got '{spec}'")
            lang, target = (part.strip() for part in spec.split("=", 1))
            target_profile = profile_by_ref(profiles, target)
            if not lang or target_profile is None:
                available = ", ".join(profile["id"] for profile in profiles)
                sys.exit(f"invalid route '{spec}'. Available profiles: "
                         f"{available}")
            routes[lang.lower()] = target_profile["id"]
        routes = normalize_routes(profiles, routes, "resolved routes")
        route_table = build_route_table(profiles, routes)
        args._route_table = route_table
        for lang, profile in sorted(route_table.items()):
            log(f"route {lang:<12} -> {profile['label']} "
                f"({profile['model']})", level=0)

    command = getattr(args, "cmd", "")
    own_audio = (command in ("record", "import") and args.transcribe
                 and not getattr(args, "list_devices", False))
    uses_asr = (command in ("collect", "retry", "crosscheck") or own_audio
                or (command == "discover" and bool(args.verify_asr)))
    if uses_asr or command == "multi":
        for name, eff in also_args(args):
            reason = gateway_unusable_reason(eff)
            if reason:
                sys.exit(f"--also {name}: {reason}")
    if uses_asr:
        if not args.api and args.backend in GENERIC_BACKENDS \
                and not chain_usability(args)["usable"]:
            sys.exit(NO_MODEL_HELP)
        contexts = [("default", None)]
        contexts.extend(
            (f"route {lang}", Station(id=f"route-{lang}", name=lang,
                                       url="", language=lang))
            for lang in sorted(route_table))
        for label, station in contexts:
            state = chain_usability(args, station)
            if not state["usable"]:
                sys.exit(f"{label}: {chain_unusable_reason(args, station)}. "
                         "Configure a token or add a usable fallback profile.")
            if state["blocked_gateways"]:
                blocked = ", ".join(
                    f"{name} ({reason})"
                    for name, reason in state["blocked_gateways"])
                log(f"{label}: {blocked}; a later fallback is usable", level=0)
            chain = state["chain"]
            if len(chain) > 1:
                prefix = "gateway order" if station is None else f"{label} gateways"
                log(f"{prefix}: " + " -> ".join(
                    name for name, _ in chain), level=0)

        billed = sorted({METERED_PROTOCOLS[backend_kind(eff)]
                         for _, eff in resolve_chain(args) + also_args(args)
                         if backend_kind(eff) in METERED_PROTOCOLS})
        if billed:
            log(f"STT chain includes {' and '.join(billed)} (metered)", level=0)

    if getattr(args, "hours", None) == 0:
        args.hours = None
    args._outdir = Path(getattr(args, "outdir", DEFAULT_OUTDIR))
    if getattr(args, "ffmpeg", None):
        found = find_ffmpeg(args.ffmpeg)
        if found:
            args.ffmpeg = found
        elif command in ("collect", "probe", "record", "import", "discover"):
            sys.exit(f"ffmpeg not found ('{args.ffmpeg}'). Run \"get-ffmpeg\" "
                     f"to download it, or pass --ffmpeg.")
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
