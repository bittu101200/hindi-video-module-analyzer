# -*- coding: utf-8 -*-
"""Course_Pipeline_DEV.ipynb

Adapted for Linux local execution

Original file is located at
    https://colab.research.google.com/drive/16G2efBva8sbJIEfaoAoxH3unQSRA6CGk
"""

# =============================================================================
# CELL 1: INSTALL DEPENDENCIES
# =============================================================================
# Run these commands manually before running the script:
# pip install google-genai pandas openpyxl pypdf python-pptx tqdm
# Ensure ffmpeg is installed: sudo dnf install ffmpeg (Fedora) or sudo apt install ffmpeg (Ubuntu/Debian)


# @title Global Config
import os
import sys
import json
import subprocess
import logging
import re
import threading
import queue
import shutil
import tempfile
import signal
from pathlib import Path
from datetime import datetime
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional, Any
import functools
import time
import random
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from dotenv import load_dotenv
load_dotenv()

from google import genai
from google.genai import types
import pandas as pd

from pypdf import PdfReader
from pptx import Presentation

import warnings
warnings.filterwarnings('ignore')

from tqdm.auto import tqdm

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.StreamHandler(sys.stdout)],
    force=True
)

# Wrapper for progress tracking (thread-safe)
class ProgressLogger:
    pbar: Any
    
    def __init__(self):
        self.pbar = None
        self._lock = threading.Lock()

    def info(self, msg):
        with self._lock:
            if self.pbar:
                self.pbar.write(f"ℹ️  {msg}")
            else:
                print(f"ℹ️  {msg}")

    def error(self, msg):
        with self._lock:
            if self.pbar:
                self.pbar.write(f"❌ {msg}")
            else:
                print(f"❌ {msg}")

    def warning(self, msg):
        with self._lock:
            if self.pbar:
                self.pbar.write(f"⚠️  {msg}")
            else:
                print(f"⚠️  {msg}")

logger: ProgressLogger = ProgressLogger()

# -----------------------------------------------------------------------------
# CONFIGURATION
# -----------------------------------------------------------------------------

@dataclass
class Config:
    gemini_api_key: str = os.environ.get("GEMINI_API_KEY", "")
    deepgram_api_key: str = os.environ.get("DEEPGRAM_API_KEY", "")
    deepgram_model: str = "nova-3"
    deepgram_max_retries: int = 10
    deepgram_retry_delay: float = 1.0
    input_folder: str = os.path.expanduser("~/wrk_rayaan")
    output_folder: str = os.path.expanduser("~/wrk_rayaan")
    reference_folder: str = os.path.expanduser("~/wrk_rayaan")  # Reference materials
    temp_dir: str = "/tmp/temp_audio"
    gemini_model: str = "gemini-2.5-pro" #"gemini-2.5-pro"
    language: str = "hi"
    min_modules: int = 3
    max_modules: int = 11
    drive_mode: bool = False
    drive_poll_interval: int = 15
    drive_remote: str = "drive"
    drive_base_path: str = ""
    course_name: str = ""  # Course name (can be set manually or derived from video/reference)

config = Config()

DEEPGRAM_API_URL = "https://api.deepgram.com/v1/listen"

# Also flush prints
print = functools.partial(print, flush=True)

_client = None

def get_client():
    global _client
    if _client is None:
        if not config.gemini_api_key:
            raise ValueError(
                "Gemini API key not set. Export GEMINI_API_KEY or set config.gemini_api_key"
            )
        _client = genai.Client(api_key=config.gemini_api_key)
    return _client

# @title Data Structure And Schemes
@dataclass
class Segment:
    start: float
    end: float
    text: str

@dataclass
class ReferenceStructure:
    source_file: str
    file_type: str
    toc: List[Dict]  # {title, page/slide, level}
    headers: List[Dict]  # {text, page/slide, context}
    terminology: List[Dict]  # {term, definition, context}
    key_concepts: List[str]
    learning_objectives: List[str]
    raw_text: str
    page_count: int

@dataclass
class Module:
    number: int
    name_hindi: str
    name_english: str
    start_time: float
    end_time: float
    duration_seconds: float
    matched_syllabus_topic: str
    syllabus_page_reference: str
    match_confidence: str
    match_reasoning: str
    key_topics: List[str]
    learning_outcomes: List[str]
    terminology_used: List[str]
    summary_hindi: str
    summary_english: str

@dataclass
class VisualCue:
    timestamp: float
    end_timestamp: float
    duration_seconds: float
    spoken_context: str
    visual_requirement: str
    bullet_points: List[str]
    insert_type: str
    priority: str
    reference_material_link: str
    search_keywords: List[str]
    design_notes: str
    text_overlays: List[Dict]       # [{text, animation, timing_offset_sec}]
    layout_hint: str                # "sme_bottom_right", "sme_left_graphic_right", "fullscreen_graphic"
    transition_in: str              # "crossfade", "slide_left", "cut", "fade"
    transition_out: str             # "fade", "crossfade", "cut"
    audio_duck: bool                # Lower BG music during critical narration

# @title Comprehensive Schema
MODULE_SCHEMA = types.Schema(
    type=types.Type.OBJECT,
    properties={
        "modules": types.Schema(
            type=types.Type.ARRAY,
            items=types.Schema(
                type=types.Type.OBJECT,
                properties={
                    "number": types.Schema(type=types.Type.INTEGER, description="Module sequence number"),
                    "name_hindi": types.Schema(type=types.Type.STRING, description="Module title in Hindi Devanagari"),
                    "name_english": types.Schema(type=types.Type.STRING, description="Module title in English"),
                    "start_time": types.Schema(type=types.Type.STRING, description="Start timestamp HH:MM:SS"),
                    "end_time": types.Schema(type=types.Type.STRING, description="End timestamp HH:MM:SS"),
                    "matched_syllabus_topic": types.Schema(type=types.Type.STRING, description="Exact topic from reference material"),
                    "syllabus_page_reference": types.Schema(type=types.Type.STRING, description="Page/slide number in reference"),
                    "match_confidence": types.Schema(type=types.Type.STRING, description="high/medium/low confidence level"),
                    "match_reasoning": types.Schema(type=types.Type.STRING, description="Explanation of why this match was made"),
                    "key_topics": types.Schema(type=types.Type.ARRAY, items=types.Schema(type=types.Type.STRING), description="Main topics covered"),
                    "learning_outcomes": types.Schema(type=types.Type.ARRAY, items=types.Schema(type=types.Type.STRING), description="What learner will achieve"),
                    "terminology_used": types.Schema(type=types.Type.ARRAY, items=types.Schema(type=types.Type.STRING), description="Technical terms introduced"),
                    "summary_hindi": types.Schema(type=types.Type.STRING, description="Detailed summary in Hindi"),
                    "summary_english": types.Schema(type=types.Type.STRING, description="Detailed summary in English"),
                },
                required=["number", "name_hindi", "name_english", "start_time", "end_time",
                         "matched_syllabus_topic", "match_confidence", "key_topics", "summary_hindi"]
            )
        )
    },
    required=["modules"]
)

VISUAL_CUE_SCHEMA = types.Schema(
    type=types.Type.OBJECT,
    properties={
        "visual_cues": types.Schema(
            type=types.Type.ARRAY,
            items=types.Schema(
                type=types.Type.OBJECT,
                properties={
                    "timestamp": types.Schema(type=types.Type.STRING, description="Start time for visual"),
                    "end_timestamp": types.Schema(type=types.Type.STRING, description="End time for visual"),
                    "spoken_context": types.Schema(type=types.Type.STRING, description="What speaker is saying at this moment"),
                    "visual_requirement": types.Schema(type=types.Type.STRING, description="Brief description of needed visual"),
                    "bullet_points": types.Schema(type=types.Type.ARRAY, items=types.Schema(type=types.Type.STRING), description="3-5 Hindi or English (hindi translation in bracket if sensible) bullet points summarising important info from spoken content, ready for on-screen text overlay"),
                    "insert_type": types.Schema(type=types.Type.STRING, description="image/chart/diagram/text_overlay/animation/b_roll/infographic"),
                    "priority": types.Schema(type=types.Type.STRING, description="critical/high/medium/low"),
                    "reference_material_link": types.Schema(type=types.Type.STRING, description="Related page/slide from reference if applicable"),
                    "search_keywords": types.Schema(type=types.Type.ARRAY, items=types.Schema(type=types.Type.STRING), description="Keywords to find stock images/footage"),
                    "design_notes": types.Schema(type=types.Type.STRING, description="Color, style, tone suggestions"),
                    "text_overlays": types.Schema(
                        type=types.Type.ARRAY,
                        items=types.Schema(
                            type=types.Type.OBJECT,
                            properties={
                                "text": types.Schema(type=types.Type.STRING, description="Actual text to display (Hinglish, max 5-6 words)"),
                                "animation": types.Schema(type=types.Type.STRING, description="fade_in / slide_in_left / typewriter / pop"),
                                "timing_offset_sec": types.Schema(type=types.Type.NUMBER, description="Seconds after cue start to show this item"),
                            },
                        ),
                        description="Array of text items to display on screen",
                    ),
                    "layout_hint": types.Schema(type=types.Type.STRING, description="sme_bottom_right / sme_left_graphic_right / fullscreen_graphic / text_only / split_screen"),
                    "transition_in": types.Schema(type=types.Type.STRING, description="crossfade / slide_left / cut / fade"),
                    "transition_out": types.Schema(type=types.Type.STRING, description="fade / crossfade / cut"),
                    "audio_duck": types.Schema(type=types.Type.BOOLEAN, description="True if background music should lower during this cue"),
                },
                required=["timestamp", "spoken_context", "visual_requirement", "bullet_points",
                         "insert_type", "priority", "search_keywords"]
            )
        )
    },
    required=["visual_cues"]
)

# @title Global System Prompt (Gemini Context Efficiency)
# ---------------------------------------------------------------------------
# All persona, audience, language, and formatting rules that previously lived
# inside every individual prompt are consolidated here.  This is injected once
# via the Gemini `system_instruction` parameter so the model internalises
# these constraints without consuming user-turn tokens on every call.
# ---------------------------------------------------------------------------
SYSTEM_PROMPT = """You are an Expert Educational Content Architect specialising in
Hindi-medium government training programmes.

TARGET AUDIENCE
Government employees seeking to upskill themselves through structured video courses.

LANGUAGE / SCRIPT RULES (CRITICAL — NEVER VIOLATE)
Write in HINGLISH = Hindi words in DEVANAGARI script + English / technical terms in Latin script.
- Hindi words MUST be in देवनागरी, NEVER romanised Latin.
- ONLY English / technical terms (SHG, VPRP, GPDP, CLF, Training, Follow-up, Portal, App, etc.) stay in Latin / English.
- CORRECT: "स्वयं सहायता समूह (SHG) क्या है?"
- WRONG:   "Swayam Sahayata Samuh (SHG) Kya Hai?"  ← NEVER do this
- CORRECT: "VPRP के 4 मुख्य आयाम"
- WRONG:   "VPRP ke 4 Mukhya Aayam"  ← NEVER do this

NUMERAL FORMATTING
Turn numerals into words in scripts (Module 1 → Module एक, Module 2 → Module दो).

GENERAL QUALITY STANDARDS
- Be thorough and precise — every detail matters for the video editor and course designer.
- Use simple, learner-friendly Hindi; avoid bookish Hindi.
- Technical terms may remain in English.
- Keep logical flow; remove filler and repetition.
- 99% percent Hindi is preferred (except numerals).
"""

# @title Utility Functions
def format_time(seconds: float) -> str:
    """Convert seconds to HH:MM:SS format."""
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    secs = int(seconds % 60)
    return f"{hours:02d}:{minutes:02d}:{secs:02d}"

def parse_time(timestamp: str) -> float:
    """Parse HH:MM:SS or MM:SS to seconds."""
    parts = timestamp.strip().split(':')
    if len(parts) == 3:
        return int(parts[0]) * 3600 + int(parts[1]) * 60 + float(parts[2])
    elif len(parts) == 2:
        return int(parts[0]) * 60 + float(parts[1])
    return float(parts[0])

def ensure_dir(path: str) -> Path:
    """Create directory if it doesn't exist."""
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p

def sanitize_filename(name: str) -> str:
    """Remove invalid characters from filename."""
    for char in '<>:"/\\|?*':
        name = name.replace(char, '_')
    return name.strip().replace(' ', '_')

# @title Reference Material Parser
class ReferenceParser:
    """Comprehensive parser for PDF and PPTX reference materials."""

    def __init__(self):
        logger.info("✅ Reference parser initialized")

    def parse_folder(self, folder_path: str) -> Optional[ReferenceStructure]:
        """Parse all reference files in a folder and combine."""
        folder = Path(folder_path)
        if not folder.exists():
            logger.warning(f"⚠️ Reference folder not found: {folder_path}")
            return None

        all_toc = []
        all_headers = []
        all_terminology = []
        all_concepts = []
        all_objectives = []
        all_text = []
        total_pages = 0
        source_files = []

        # Find all PDF and PPTX files
        files = list(folder.glob("*.pdf")) + list(folder.glob("*.PDF"))
        files += list(folder.glob("*.pptx")) + list(folder.glob("*.PPTX"))

        if not files:
            logger.warning(f"⚠️ No PDF/PPTX files found in: {folder_path}")
            return None

        logger.info(f"📚 Found {len(files)} reference file(s)")

        for file_path in files:
            ref = self.parse_file(str(file_path))
            if ref:
                source_files.append(ref.source_file)
                all_toc.extend(ref.toc)
                all_headers.extend(ref.headers)
                all_terminology.extend(ref.terminology)
                all_concepts.extend(ref.key_concepts)
                all_objectives.extend(ref.learning_objectives)
                all_text.append(ref.raw_text)
                total_pages += ref.page_count

        if not source_files:
            return None

        return ReferenceStructure(
            source_file=", ".join(source_files),
            file_type="combined",
            toc=all_toc,
            headers=all_headers,
            terminology=all_terminology,
            key_concepts=list(set(all_concepts)),
            learning_objectives=list(set(all_objectives)),
            raw_text="\n\n---\n\n".join(all_text),
            page_count=total_pages
        )

    def parse_file(self, file_path: str) -> Optional[ReferenceStructure]:
        """Parse a single PDF or PPTX file."""
        file_path = file_path.strip()
        path = Path(file_path)

        if not path.exists():
            logger.warning(f"⚠️ File not found: {file_path}")
            return None

        # Detect extension
        ext = path.suffix.lower()
        if not ext:
            name_lower = path.name.lower()
            if name_lower.endswith('.pdf'):
                ext = '.pdf'
            elif name_lower.endswith('.pptx'):
                ext = '.pptx'

        logger.info(f"📄 Parsing: {path.name} (type: {ext})")

        if ext == '.pdf':
            return self._parse_pdf(path)
        elif ext in ['.pptx', '.ppt']:
            return self._parse_pptx(path)
        else:
            logger.warning(f"⚠️ Unsupported format: {ext}")
            return None

    def _parse_pdf(self, path: Path) -> ReferenceStructure:
        """Comprehensive PDF parsing."""
        reader = PdfReader(str(path))

        toc = []
        headers = []
        all_text = []

        # Extract outline/bookmarks as ToC
        if reader.outline:
            toc = self._extract_pdf_outline(reader.outline)

        # Process each page
        for page_num, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ""
            all_text.append(f"--- Page {page_num} ---\n{text}")

            # Extract headers from page
            page_headers = self._extract_headers_from_text(text, page_num, "page")
            headers.extend(page_headers)

        full_text = "\n".join(all_text)

        # Use Gemini for intelligent extraction
        terminology, concepts, objectives = self._extract_educational_content(full_text)

        # If no ToC from outline, generate from headers
        if not toc:
            toc = [{"title": h["text"], "page": h["location"], "level": 0} for h in headers[:30]]

        logger.info(f"✅ PDF: {len(toc)} ToC, {len(headers)} headers, {len(terminology)} terms")

        return ReferenceStructure(
            source_file=path.name,
            file_type="pdf",
            toc=toc,
            headers=headers,
            terminology=terminology,
            key_concepts=concepts,
            learning_objectives=objectives,
            raw_text=full_text,
            page_count=len(reader.pages)
        )

    def _extract_pdf_outline(self, outline, level=0) -> List[Dict]:
        """Recursively extract PDF bookmarks."""
        items = []
        for item in outline:
            if isinstance(item, list):
                items.extend(self._extract_pdf_outline(item, level + 1))
            else:
                title = item.title if hasattr(item, 'title') else str(item)
                page = item.page_number if hasattr(item, 'page_number') else "N/A"
                items.append({
                    "title": title.strip(),
                    "page": str(page),
                    "level": level
                })
        return items

    def _parse_pptx(self, path: Path) -> ReferenceStructure:
        """Comprehensive PPTX parsing."""
        prs = Presentation(str(path))

        toc = []
        headers = []
        all_text = []

        for slide_num, slide in enumerate(prs.slides, 1):
            slide_texts = []
            slide_title = None
            slide_notes = ""

            # Extract shapes
            for shape in slide.shapes:
                text = getattr(shape, "text", None)
                if text and text.strip():
                    text = text.strip()
                    slide_texts.append(text)

                    # Identify title
                    if not slide_title and hasattr(shape, "is_placeholder"):
                        if shape.is_placeholder:
                            slide_title = text
                    elif not slide_title and len(text) < 100:
                        slide_title = text

            # Extract notes
            if slide.has_notes_slide:
                notes_frame = slide.notes_slide.notes_text_frame
                if notes_frame:
                    slide_notes = notes_frame.text

            if slide_title:
                toc.append({
                    "title": slide_title,
                    "page": f"Slide {slide_num}",
                    "level": 0
                })
                headers.append({
                    "text": slide_title,
                    "location": f"Slide {slide_num}",
                    "context": " ".join(slide_texts[:3])[:200]
                })

            slide_content = f"--- Slide {slide_num}: {slide_title or 'Untitled'} ---\n"
            slide_content += "\n".join(slide_texts)
            if slide_notes:
                slide_content += f"\n[Speaker Notes: {slide_notes}]"
            all_text.append(slide_content)

        full_text = "\n\n".join(all_text)

        # Extract educational content
        terminology, concepts, objectives = self._extract_educational_content(full_text)

        logger.info(f"✅ PPTX: {len(toc)} slides, {len(terminology)} terms")

        return ReferenceStructure(
            source_file=path.name,
            file_type="pptx",
            toc=toc,
            headers=headers,
            terminology=terminology,
            key_concepts=concepts,
            learning_objectives=objectives,
            raw_text=full_text,
            page_count=len(prs.slides)
        )

    def _extract_headers_from_text(self, text: str, location: int, loc_type: str) -> List[Dict]:
        """Extract potential headers from text."""
        headers = []
        lines = text.split('\n')

        for line in lines:
            line = line.strip()
            if not line or len(line) > 150:
                continue

            # Header patterns
            is_header = False

            # Numbered sections
            if re.match(r'^(\d+\.)+\s+\w', line):
                is_header = True
            # Chapter/Section markers
            elif re.match(r'^(Chapter|Section|Module|Unit|Part|अध्याय|खंड|भाग|इकाई)\s+\d*', line, re.I):
                is_header = True
            # All caps short lines
            elif len(line) < 80 and line.isupper() and len(line.split()) > 1:
                is_header = True
            # Title case short lines
            elif len(line) < 60 and line.istitle():
                is_header = True

            if is_header:
                headers.append({
                    "text": line,
                    "location": f"{loc_type.capitalize()} {location}",
                    "context": ""
                })

        return headers

    def _extract_educational_content(self, text: str) -> Tuple[List[Dict], List[str], List[str]]:
        """Use Gemini to extract terminology, concepts, and objectives."""
        if not text.strip():
            return [], [], []

        # Limit text for API
        text_sample = text[:15000]

        try:
            response = get_client().models.generate_content(
                model=config.gemini_model,
                contents=f"""Analyze this educational content and extract:

1. KEY TERMINOLOGY: Technical terms with brief definitions (format: "term: definition")
2. KEY CONCEPTS: Main concepts being taught (just the concept names)
3. LEARNING OBJECTIVES: What students should learn.

Content:
{text_sample}

Respond in this exact format:
TERMINOLOGY:
- term1: definition1
- term2: definition2

CONCEPTS:
- concept1
- concept2

OBJECTIVES:
- objective1
- objective2""",
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    temperature=0.3,
                ),
            )

            result_text = response.text or ""

            # Parse response
            terminology = []
            concepts = []
            objectives = []

            current_section = None
            for line in result_text.split('\n'):
                line = line.strip()
                if line.startswith('TERMINOLOGY'):
                    current_section = 'term'
                elif line.startswith('CONCEPTS'):
                    current_section = 'concept'
                elif line.startswith('OBJECTIVES'):
                    current_section = 'obj'
                elif line.startswith('- ') and current_section:
                    content = line[2:].strip()
                    if current_section == 'term' and ':' in content:
                        parts = content.split(':', 1)
                        terminology.append({
                            "term": parts[0].strip(),
                            "definition": parts[1].strip() if len(parts) > 1 else "",
                            "context": ""
                        })
                    elif current_section == 'concept':
                        concepts.append(content)
                    elif current_section == 'obj':
                        objectives.append(content)

            return terminology[:50], concepts[:30], objectives[:20]

        except Exception as e:
            logger.warning(f"⚠️ Educational content extraction failed: {e}")
            return [], [], []

# @title Audio Extraction Module (FFmpeg)

class AudioExtractor:
    """Extract audio from video using FFmpeg."""

    def __init__(self):
        self.temp_dir = ensure_dir(config.temp_dir)

    def extract(self, video_path: Path) -> Tuple[Path, float]:
        """Extract audio as MP3."""
        logger.info(f"🎵 Extracting audio: {video_path.name}")

        # Get duration
        result = subprocess.run(
            ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_format", str(video_path)],
            capture_output=True, text=True
        )
        duration = float(json.loads(result.stdout)["format"]["duration"])

        # Extract audio with quality enhancements
        audio_path = self.temp_dir / f"{video_path.stem}.mp3"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-y", "-v", "quiet",
            "-i", str(video_path),
            "-vn",
            "-af", "highpass=f=200,loudnorm=I=-16:TP=-1.5:LRA=11",
            "-acodec", "libmp3lame",
            "-ar", "16000", "-ac", "1",
            "-q:a", "4",
            str(audio_path)
        ], check=True)

        logger.info(f"✅ Audio extracted: {format_time(duration)} ({duration:.1f}s)")
        return audio_path, duration

    def cleanup(self):
        """Remove temporary files."""
        import shutil
        if self.temp_dir.exists():
            shutil.rmtree(self.temp_dir)

# @title Transcriber (Deepgram API)
class Transcriber:
    """Hindi transcription using Deepgram REST API with caching."""

    def __init__(self):
        if not config.deepgram_api_key:
            raise ValueError(
                "Deepgram API key not set. Export DEEPGRAM_API_KEY or set config.deepgram_api_key"
            )
        # HTTP session with connection pooling
        self.session = requests.Session()
        adapter = HTTPAdapter(
            pool_connections=5,
            pool_maxsize=10,
            max_retries=Retry(total=0)  # We handle retries ourselves
        )
        self.session.mount("https://", adapter)
        logger.info("✅ Transcriber ready (Deepgram)")

    def _cache_path(self, audio_path: Path) -> Path:
        return Path(config.output_folder) / f"{audio_path.stem}_transcript_cache.json"

    def _load_cache(self, audio_path: Path) -> Optional[List[Segment]]:
        cache_path = self._cache_path(audio_path)
        if not cache_path.exists():
            return None

        try:
            with open(cache_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            segments = [Segment(s["start"], s["end"], s["text"]) for s in data["segments"]]
            logger.info(f"📂 Loaded cached transcript: {len(segments)} segments")
            return segments
        except:
            return None

    def _save_cache(self, audio_path: Path, segments: List[Segment]):
        ensure_dir(config.output_folder)
        cache_path = self._cache_path(audio_path)

        with open(cache_path, 'w', encoding='utf-8') as f:
            json.dump({
                "source": audio_path.name,
                "created": datetime.now().isoformat(),
                "segment_count": len(segments),
                "segments": [{"start": s.start, "end": s.end, "text": s.text} for s in segments]
            }, f, ensure_ascii=False, indent=2)
        logger.info(f"💾 Transcript cached: {cache_path.name}")

    def _parse_utterances(self, result: dict) -> List[Segment]:
        """Parse Deepgram response into segments."""
        segments = []

        # Try utterances first (natural speech segments)
        utterances = result.get("results", {}).get("utterances", [])
        if utterances:
            for utt in utterances:
                segments.append(Segment(
                    start=float(utt.get("start", 0)),
                    end=float(utt.get("end", 0)),
                    text=utt.get("transcript", "").strip()
                ))
            return segments

        # Fallback: segment words every ~15 seconds
        words = []
        channels = result.get("results", {}).get("channels", [])
        if channels:
            alts = channels[0].get("alternatives", [])
            if alts:
                words = alts[0].get("words", [])

        if not words:
            return segments

        # Group words into ~15 second segments
        current_segment_words = []
        segment_start = 0.0

        for word in words:
            if not current_segment_words:
                segment_start = float(word.get("start", 0))

            current_segment_words.append(word.get("word", ""))
            word_end = float(word.get("end", 0))

            # Create segment every ~15 seconds
            if word_end - segment_start >= 15.0:
                segments.append(Segment(
                    start=segment_start,
                    end=word_end,
                    text=" ".join(current_segment_words)
                ))
                current_segment_words = []

        # Remaining words
        if current_segment_words:
            segments.append(Segment(
                start=segment_start,
                end=float(words[-1].get("end", 0)),
                text=" ".join(current_segment_words)
            ))

        return segments

    def _exponential_backoff(self, attempt: int) -> float:
        """Calculate delay with exponential backoff and jitter."""
        base = config.deepgram_retry_delay
        delay = base * (2 ** attempt)
        jitter = random.uniform(0, delay * 0.1)
        return min(delay + jitter, 60.0)  # Cap at 60 seconds

    def transcribe(self, audio_path: Path, force: bool = False) -> List[Segment]:
        """Transcribe audio with Deepgram REST API."""
        if not force:
            cached = self._load_cache(audio_path)
            if cached:
                return cached

        logger.info(f"🎤 Transcribing with Deepgram: {audio_path.name}")

        # Read audio file
        with open(audio_path, "rb") as f:
            audio_data = f.read()

        file_size = len(audio_data) / (1024 * 1024)
        logger.info(f"   Audio size: {file_size:.1f} MB")

        headers = {
            "Authorization": f"Token {config.deepgram_api_key}",
            "Content-Type": "audio/mp3",
        }
        params = {
            "model": config.deepgram_model,
            "language": config.language,
            "smart_format": "true",
            "punctuate": "true",
            "utterances": "true",
            "words": "true",
        }

        last_error = None
        for attempt in range(config.deepgram_max_retries):
            try:
                suffix = f" [attempt {attempt+1}/{config.deepgram_max_retries}]" if attempt else ""
                if attempt > 0:
                    logger.info(f"   Retrying{suffix}")

                response = self.session.post(
                    DEEPGRAM_API_URL,
                    headers=headers,
                    params=params,
                    data=audio_data,
                    timeout=300,
                )

                if response.status_code == 429:
                    # Rate limited - check for Retry-After header
                    retry_after = response.headers.get("Retry-After")
                    if retry_after:
                        delay = float(retry_after)
                    else:
                        delay = self._exponential_backoff(attempt)
                    logger.warning(f"   Rate limited, waiting {delay:.1f}s")
                    time.sleep(delay)
                    continue

                if response.status_code >= 500:
                    # Server error - retry with backoff
                    delay = self._exponential_backoff(attempt)
                    logger.warning(f"   Server error {response.status_code}, waiting {delay:.1f}s")
                    time.sleep(delay)
                    continue

                if response.status_code != 200:
                    raise ValueError(f"Deepgram API error {response.status_code}: {response.text[:200]}")

                result = response.json()
                segments = self._parse_utterances(result)

                if not segments:
                    raise ValueError("No segments parsed from Deepgram response")

                # Cache immediately
                self._save_cache(audio_path, segments)

                logger.info(f"✅ Transcribed: {len(segments)} segments")
                return segments

            except requests.exceptions.Timeout:
                last_error = "Request timeout"
                logger.warning(f"   Timeout on attempt {attempt+1}")
                if attempt < config.deepgram_max_retries - 1:
                    delay = self._exponential_backoff(attempt)
                    time.sleep(delay)
                    continue

            except requests.exceptions.ConnectionError as e:
                last_error = f"Connection error: {e}"
                logger.warning(f"   Connection error on attempt {attempt+1}")
                if attempt < config.deepgram_max_retries - 1:
                    delay = self._exponential_backoff(attempt)
                    time.sleep(delay)
                    continue

            except ValueError as e:
                # Don't retry on parse errors or API errors
                raise

            except Exception as e:
                last_error = str(e)
                logger.warning(f"   Error on attempt {attempt+1}: {e}")
                if attempt < config.deepgram_max_retries - 1:
                    delay = self._exponential_backoff(attempt)
                    time.sleep(delay)
                    continue

        raise ValueError(f"Transcription failed after {config.deepgram_max_retries} retries: {last_error}")

    def get_full_text(self, segments: List[Segment]) -> str:
        return " ".join(s.text for s in segments)

# @title Semantic Analyser (Forced Schema)

# ---------------------------------------------------------------------------
# Concurrency control — caps the number of simultaneous Gemini API requests
# across ALL threads to avoid overwhelming the RPM quota.
# Adjust the count based on your API tier (free ≈ 2-3, paid ≈ 8-15).
# ---------------------------------------------------------------------------
_gemini_semaphore = threading.Semaphore(5)

# Retry settings for Gemini calls
_GEMINI_MAX_RETRIES = 5
_GEMINI_BASE_DELAY = 2.0  # seconds


class Analyzer:
    """Comprehensive semantic analyzer with reference material grounding."""

    def __init__(self, reference: Optional[ReferenceStructure] = None):
        self.reference = reference
        status = f"with reference ({reference.source_file})" if reference else "standalone mode"
        logger.info(f"✅ Analyzer initialized: {status}")

    # ------------------------------------------------------------------
    # Gemini helpers with semaphore + exponential-backoff retry
    # ------------------------------------------------------------------
    @staticmethod
    def _gemini_backoff(attempt: int) -> float:
        """Exponential backoff with jitter, capped at 60 s."""
        delay = _GEMINI_BASE_DELAY * (2 ** attempt)
        jitter = random.uniform(0, delay * 0.1)
        return min(delay + jitter, 60.0)

    def _call_structured(self, prompt: str, schema: types.Schema) -> dict:
        """Call Gemini with structured output, retry logic, and concurrency cap."""
        last_error: Optional[Exception] = None
        for attempt in range(_GEMINI_MAX_RETRIES):
            _gemini_semaphore.acquire()
            try:
                response = get_client().models.generate_content(
                    model=config.gemini_model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        response_mime_type="application/json",
                        response_schema=schema,
                        temperature=0.3,
                    )
                )
                return json.loads(response.text or "{}")
            except Exception as e:
                last_error = e
                err_str = str(e).lower()
                # Retry on rate-limit (429) or server errors (5xx)
                if "429" in err_str or "resource" in err_str or "500" in err_str or "503" in err_str:
                    delay = self._gemini_backoff(attempt)
                    logger.warning(f"Gemini API error (attempt {attempt+1}/{_GEMINI_MAX_RETRIES}): {e}. Retrying in {delay:.1f}s")
                    time.sleep(delay)
                    continue
                raise  # Non-retryable error — propagate immediately
            finally:
                _gemini_semaphore.release()

        raise RuntimeError(f"Gemini structured call failed after {_GEMINI_MAX_RETRIES} retries: {last_error}")

    def _call_text(self, prompt: str) -> str:
        """Call Gemini for text response, with retry logic and concurrency cap."""
        last_error: Optional[Exception] = None
        for attempt in range(_GEMINI_MAX_RETRIES):
            _gemini_semaphore.acquire()
            try:
                response = get_client().models.generate_content(
                    model=config.gemini_model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        temperature=0.4,
                    )
                )
                return response.text or ""
            except Exception as e:
                last_error = e
                err_str = str(e).lower()
                if "429" in err_str or "resource" in err_str or "500" in err_str or "503" in err_str:
                    delay = self._gemini_backoff(attempt)
                    logger.warning(f"Gemini API error (attempt {attempt+1}/{_GEMINI_MAX_RETRIES}): {e}. Retrying in {delay:.1f}s")
                    time.sleep(delay)
                    continue
                raise
            finally:
                _gemini_semaphore.release()

        raise RuntimeError(f"Gemini text call failed after {_GEMINI_MAX_RETRIES} retries: {last_error}")

    def analyze_modules(self, segments: List[Segment], duration: float) -> List[Module]:
        """Comprehensive module analysis with reference grounding."""
        logger.info("📊 Analyzing modules (comprehensive mode)...")

        # Full transcript - no compression
        full_transcript = "\n".join([
            f"[{format_time(s.start)} - {format_time(s.end)}] {s.text}"
            for s in segments
        ])

        # Build reference context
        ref_context = ""
        if self.reference:
            toc_text = "\n".join([
                f"  {i+1}. {item['title']} (Page/Slide: {item['page']})"
                for i, item in enumerate(self.reference.toc[:30])
            ])

            terms_text = "\n".join([
                f"  • {t['term']}: {t['definition']}"
                for t in self.reference.terminology[:30]
            ])

            concepts_text = ", ".join(self.reference.key_concepts[:20])
            objectives_text = "\n".join([f"  • {obj}" for obj in self.reference.learning_objectives[:15]])

            ref_context = f"""
══════════════════════════════════════════════════════════════════
REFERENCE MATERIAL: {self.reference.source_file}
Total Pages/Slides: {self.reference.page_count}
══════════════════════════════════════════════════════════════════

TABLE OF CONTENTS / STRUCTURE:
{toc_text}

KEY TERMINOLOGY FROM REFERENCE:
{terms_text}

KEY CONCEPTS: {concepts_text}

LEARNING OBJECTIVES:
{objectives_text}

══════════════════════════════════════════════════════════════════
GROUNDING INSTRUCTIONS:
══════════════════════════════════════════════════════════════════
1. MAP video content to the reference material's structure
2. USE module/topic names from the reference ToC
3. USE video timestamps for timing (start_time, end_time)
4. For each module, specify which exact topic from the reference it covers
5. Indicate page/slide references where applicable
6. Set match_confidence:
   - "high": Content directly matches a reference topic
   - "medium": Content partially matches or combines topics
   - "low": Content is related but not explicitly in reference
7. Explain your matching reasoning in match_reasoning field
8. If video content diverges from reference, still use reference naming but note it

"""

        prompt = f"""{ref_context}
══════════════════════════════════════════════════════════════════
VIDEO TRANSCRIPT
Duration: {format_time(duration)} ({duration:.1f} seconds)
══════════════════════════════════════════════════════════════════

{full_transcript}

══════════════════════════════════════════════════════════════════
ANALYSIS TASK
══════════════════════════════════════════════════════════════════
Analyze this Hindi educational video and divide it into {config.min_modules}-{config.max_modules} modules.

CRITICAL CONSTRAINTS:
1. Intro/Presenter intro: NEVER a separate module — skip self-introduction segments.
2. निष्कर्ष/Conclusion: NEVER a separate module — skip closing segments.
3. Max 8 min per module (split at natural conceptual break); 5-6 min preferred.
4. Min 3 min per module (merge shorter segments with adjacent module).
5. Max 6 words for module name.
6. Module name MUST be entirely in Hindi for name_hindi.

REASONING APPROACH (think step-by-step):
1. Read the full transcript to understand scope.
2. Detect natural topic transitions via boundary signals:
   - "अब हम देखेंगे…", "अगला विषय है…", "चलिए अब समझते हैं…"
   - New technical term defined for the first time
   - Theory ↔ example transition; speaker announces new section
3. Cross-reference with ToC / reference material for matching sections.
4. Verify no module exceeds 8 min; intro/conclusion are skipped.

COMMON MISTAKES TO AVOID:
✗ "Course Introduction" / "परिचय" as standalone module
✗ "Conclusion" / "निष्कर्ष" as standalone module
✗ Modules < 2 min or > 8 min
✗ Generic names ("Additional Topics", "Other Information")
✗ Overlapping timestamps or gaps in coverage

OUTPUT FIELDS PER MODULE:
number, name_hindi, name_english, start_time (HH:MM:SS), end_time (HH:MM:SS),
matched_syllabus_topic, syllabus_page_reference, match_confidence (high/medium/low),
match_reasoning (1-2 sentences), key_topics (3-5), learning_outcomes (3-5),
terminology_used, summary_hindi (2-3 sentences), summary_english (2-3 sentences)."""

        data = self._call_structured(prompt, MODULE_SCHEMA)

        modules = []
        for m in data["modules"]:
            start = parse_time(m["start_time"])
            end = parse_time(m["end_time"])

            modules.append(Module(
                number=m["number"],
                name_hindi=m["name_hindi"],
                name_english=m["name_english"],
                start_time=start,
                end_time=end,
                duration_seconds=end - start,
                matched_syllabus_topic=m.get("matched_syllabus_topic", "N/A"),
                syllabus_page_reference=m.get("syllabus_page_reference", "N/A"),
                match_confidence=m.get("match_confidence", "N/A"),
                match_reasoning=m.get("match_reasoning", ""),
                key_topics=m.get("key_topics", []),
                learning_outcomes=m.get("learning_outcomes", []),
                terminology_used=m.get("terminology_used", []),
                summary_hindi=m.get("summary_hindi", ""),
                summary_english=m.get("summary_english", ""),
            ))

        logger.info(f"✅ Identified {len(modules)} comprehensive modules")
        return modules

    # ------------------------------------------------------------------
    # Intelligent reference filtering — only inject terminology that is
    # relevant to the specific module/section being processed.
    # ------------------------------------------------------------------
    def _get_filtered_terminology(self, module: Optional[Module] = None) -> str:
        """Return reference terminology filtered to a specific module's topics.

        For module analysis (module=None) the full ToC is used elsewhere,
        so this returns all terminology.  For per-module visual cue
        generation it returns only the terms whose name appears in the
        module's key_topics, matched_syllabus_topic or terminology_used.
        """
        if not self.reference or not self.reference.terminology:
            return ""

        if module is None:
            # Unfiltered — used during module-level analysis
            terms = self.reference.terminology[:30]
        else:
            # Build a set of lower-cased keywords from the module context
            keywords = set()
            for t in module.key_topics:
                keywords.update(t.lower().split())
            for t in module.terminology_used:
                keywords.update(t.lower().split())
            keywords.update(module.matched_syllabus_topic.lower().split())
            keywords.update(module.name_english.lower().split())

            # Keep terms where term name overlaps with module keywords
            terms = [
                t for t in self.reference.terminology
                if any(kw in t['term'].lower() for kw in keywords)
            ]
            # Always include at least the first 5 general terms as fallback
            if len(terms) < 5:
                seen = {t['term'] for t in terms}
                for t in self.reference.terminology:
                    if t['term'] not in seen:
                        terms.append(t)
                        if len(terms) >= 10:
                            break

        if not terms:
            return ""
        return "KEY TERMINOLOGY (suggest visuals for these):\n" + \
               ", ".join(t['term'] for t in terms)

    # ------------------------------------------------------------------
    # Per-segment visual cue prompt builder  (de-cluttered)
    # ------------------------------------------------------------------
    def _build_segment_visual_prompt(
        self,
        segment_transcript: str,
        section_label: str,
        section_start: str,
        section_end: str,
        term_context: str,
        is_intro: bool = False,
        is_outro: bool = False,
    ) -> str:
        """Build a focused, de-cluttered visual cue prompt for a single section.

        Language/script rules, audience, and general quality standards are
        already in the SYSTEM_PROMPT and are NOT repeated here.
        """
        special_intro_block = ""
        if is_intro:
            special_intro_block = """
INTRO TITLE SCREEN — SPECIAL CASE:
bullet_points order (when info is found):
  1. प्रशिक्षण/Course का शीर्षक (Hindi preferred)
  2. वक्ता का नाम
  3. वक्ता का पदनाम
  4. वर्तमान पदस्थापना
"""

        return f"""
══════════════════════════════════════════════════════════════════
VISUAL CUE ANALYSIS — {section_label}
Section: {section_start} → {section_end}
══════════════════════════════════════════════════════════════════
{term_context}

TRANSCRIPT:
{segment_transcript}

══════════════════════════════════════════════════════════════════
TASK
══════════════════════════════════════════════════════════════════
Split this section into visual/slide segments.  Keep visuals dynamic to
retain viewer attention.
{special_intro_block}
TIMING RULES:
- First cue MUST start at {section_start}; last cue MUST end at {section_end}.
- New cue every 20-40 s.  Min 15 s, max 45 s per cue.
- No gaps; adjacent cues must have consecutive timestamps.

OUTPUT FIELDS PER CUE:
timestamp (HH:MM:SS), end_timestamp (HH:MM:SS),
spoken_context (VERBATIM quote — copy-paste exact transcript text; used for subtitles),
visual_requirement (10-15 words), 
bullet_points (1-5 on-screen text items),
insert_type (image/chart/diagram/text_overlay/animation/b_roll/infographic),
priority (critical/high/medium/low),
reference_material_link, search_keywords (5-8), design_notes,
text_overlays (same as bullets with animation + timing_offset_sec),
layout_hint (sme_bottom_right/sme_left_graphic_right/fullscreen_graphic/text_only/split_screen),
transition_in (crossfade/slide_left/cut/fade),
transition_out (fade/crossfade/cut),
audio_duck (bool)

ON-SCREEN TEXT (bullet_points) RULES:
• NOT text-heavy; short but understandable
• Only important / visual-worthy info
• No filler or spoken-language phrases
• Mostly Hindi is preffered for bullet points, but if English is used, offer general hindi translation in brackets if sensible.

CONTENT MAPPING:
Technical concepts → diagrams/animations | Data/comparisons → charts |
Processes → numbered diagrams | Definitions → styled text overlays |
Examples → relevant imagery | New terms → animated text intro

SELF-CHECK:
□ First cue at {section_start}, last cue at {section_end}
□ spoken_context is EXACT transcript quote
□ No gaps, no overlaps, no cue > 45 s or < 15 s
□ Bullet points are mostly in Hindi
Accuracy of bullet_points is critical — editors copy-paste them directly."""

    # ------------------------------------------------------------------
    # Segmented visual cue identification (per-module + intro/outro)
    # Uses ThreadPoolExecutor so all module-level Gemini calls run in
    # parallel, throttled by _gemini_semaphore.
    # ------------------------------------------------------------------
    def identify_visual_cues(self, segments: List[Segment], modules: List[Module], duration: float) -> List[VisualCue]:
        """Identify visual cues per-module in parallel for speed + precision."""
        logger.info("🎨 Identifying visual cues (parallel per-module mode)...")

        video_end = format_time(duration)

        # Compute intro / outro boundaries
        first_module_start = modules[0].start_time if modules else 0
        last_module_end = modules[-1].end_time if modules else duration

        # ---- helper to extract segments in a time range ----
        def _segments_in_range(start_sec: float, end_sec: float) -> str:
            return "\n".join(
                f"[{format_time(s.start)}] {s.text}"
                for s in segments
                if s.start >= start_sec - 0.5 and s.end <= end_sec + 0.5
            )

        # ---- helper to parse Gemini response into VisualCue objects ----
        def _parse_cue_response(data: dict) -> List[VisualCue]:
            cues = []
            for c in data.get("visual_cues", []):
                start = parse_time(c["timestamp"])
                end = parse_time(c.get("end_timestamp", c["timestamp"]))
                cues.append(VisualCue(
                    timestamp=start,
                    end_timestamp=end,
                    duration_seconds=max(end - start, 3),
                    spoken_context=c.get("spoken_context", ""),
                    visual_requirement=c.get("visual_requirement", ""),
                    bullet_points=c.get("bullet_points", []),
                    insert_type=c.get("insert_type", "image"),
                    priority=c.get("priority", "medium"),
                    reference_material_link=c.get("reference_material_link", ""),
                    search_keywords=c.get("search_keywords", []),
                    design_notes=c.get("design_notes", ""),
                    text_overlays=c.get("text_overlays", []),
                    layout_hint=c.get("layout_hint", "sme_bottom_right"),
                    transition_in=c.get("transition_in", "crossfade"),
                    transition_out=c.get("transition_out", "fade"),
                    audio_duck=c.get("audio_duck", False),
                ))
            return cues

        # ---- worker: process one section and return cues ----
        def _process_section(label: str, transcript_slice: str,
                             section_start: str, section_end: str,
                             term_ctx: str,
                             is_intro: bool = False,
                             is_outro: bool = False) -> List[VisualCue]:
            logger.info(f"   ↳ {label}: {section_start} → {section_end}")
            prompt = self._build_segment_visual_prompt(
                transcript_slice, label, section_start, section_end,
                term_ctx, is_intro=is_intro, is_outro=is_outro,
            )
            data = self._call_structured(prompt, VISUAL_CUE_SCHEMA)
            return _parse_cue_response(data)

        # ---- build the list of tasks to submit ----
        tasks: List[Dict] = []

        # 1. Intro section
        if first_module_start > 5:
            intro_start = "00:00:00"
            intro_end = format_time(first_module_start)
            transcript_slice = _segments_in_range(0, first_module_start)
            if transcript_slice.strip():
                tasks.append(dict(
                    label="INTRO", transcript_slice=transcript_slice,
                    section_start=intro_start, section_end=intro_end,
                    term_ctx=self._get_filtered_terminology(None),
                    is_intro=True, is_outro=False,
                ))

        # 2. Each module
        for m in modules:
            m_start = format_time(m.start_time)
            m_end = format_time(m.end_time)
            transcript_slice = _segments_in_range(m.start_time, m.end_time)
            if not transcript_slice.strip():
                continue
            tasks.append(dict(
                label=f"Module {m.number}: {m.name_english}",
                transcript_slice=transcript_slice,
                section_start=m_start, section_end=m_end,
                term_ctx=self._get_filtered_terminology(m),
                is_intro=False, is_outro=False,
            ))

        # 3. Outro section
        if duration - last_module_end > 5:
            outro_start = format_time(last_module_end)
            outro_end = video_end
            transcript_slice = _segments_in_range(last_module_end, duration)
            if transcript_slice.strip():
                tasks.append(dict(
                    label="OUTRO", transcript_slice=transcript_slice,
                    section_start=outro_start, section_end=outro_end,
                    term_ctx=self._get_filtered_terminology(None),
                    is_intro=False, is_outro=True,
                ))

        # ---- fire all tasks in parallel ----
        all_cues: List[VisualCue] = []
        max_workers = min(len(tasks), 8)  # Don't spawn more threads than tasks

        if max_workers == 0:
            logger.warning("No visual cue segments to process.")
            return []

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_to_label = {
                executor.submit(_process_section, **task): task["label"]
                for task in tasks
            }
            for future in as_completed(future_to_label):
                label = future_to_label[future]
                try:
                    cues = future.result()
                    all_cues.extend(cues)
                    logger.info(f"   ✅ {label}: {len(cues)} cues")
                except Exception as e:
                    logger.error(f"   ❌ {label} failed: {e}")

        all_cues.sort(key=lambda x: x.timestamp)
        logger.info(f"✅ Identified {len(all_cues)} visual cues across {len(tasks)} sections (parallel)")
        return all_cues

    def generate_intro_script(self, modules: List[Module], video_name: str) -> str:
        """Generate brief Hindi intro script."""
        logger.info("✍️ Generating intro script...")

        module_details = "\n".join([
            f"- Module {m.number}: {m.name_hindi} ({m.name_english})\n  Topics: {', '.join(m.key_topics[:3])}"
            for m in modules
        ])

        ref_context = ""
        if self.reference:
            ref_context = f"\nThis course is based on: {self.reference.source_file}, this is only for your context, you do not need to specify this in script."

        prompt = f"""Generate a Hindi Introduction Script for this course.

COURSE NAME: {video_name}{ref_context}

MODULES TO INTRODUCE:
{module_details}

OUTPUT FORMAT (follow exactly):
1. Start with: "पाठ्यक्रम की रूपरेखा:"
2. Per module (two lines each):
   "Module [Number in Hindi]: [Title in Hindi]"
   "इस module में आप [one sentence on what they will learn]"
3. End with: "चलिए अब हम पहले Module को विस्तार से समझते हैं।"

Example:
Module एक: Transformer परिचय और महत्व,
इस Module में आप Transformer के बारे में जानेंगे, इसकी संरचना और कार्यप्रणाली समझेंगे।

RULES:
- ONE sentence per module description; no filler.
- Output is fed directly to ElevenLabs TTS — keep it clean.

PACING: 10-15 s per module description; total 60-90 s read aloud.
Use natural commas/periods; avoid run-on sentences.

Write the complete script now:"""

        return self._call_text(prompt)

    def generate_module_intro_scripts(self, modules: List[Module]) -> Dict[int, str]:
        """Generate 40-45 word intro script for each module."""
        logger.info("✍️ Generating module intro scripts...")

        module_intros = {}

        for m in modules:
            prompt = f"""Write a Hindi introduction script for this module (40-45 words only).

MODULE {m.number}: {m.name_hindi}
English Title: {m.name_english}
Key Topics: {', '.join(m.key_topics[:3])}
Learning Outcomes: {', '.join(m.learning_outcomes[:2])}

RULES:
1. EXACTLY 60-75 words in Hindi (Hinglish style - Hindi in Devanagari, English terms in Latin)
2. Start with: "इस Module में हम..."
3. Briefly introduce the topic and what learners will understand
4. End with a smooth transition like: "चलिए शुरू करते हैं।"
5. NO filler words, NO self-introduction
6. Output is fed directly to ElevenLabs TTS — keep it clean
7. Read transcript and figure out and state the target audience for this course. Make sure to select the target audience from government departments.
Write the script now (40-45 words only):"""

            script = self._call_text(prompt)
            module_intros[m.number] = script.strip()
            logger.info(f"   ✅ Module {m.number}: {len(script.split())} words")

        return module_intros

    def generate_outro_script(self, modules: List[Module]) -> str:
        """Generate comprehensive Hindi outro script."""
        logger.info("✍️ Generating outro script...")

        module_summaries = "\n".join([
            f"- {m.name_hindi}: {m.summary_hindi}" for m in modules
        ])

        all_outcomes = []
        for m in modules:
            all_outcomes.extend(m.learning_outcomes[:2])

        prompt = f"""Write a Hindi conclusion/outro script for this educational video.

MODULES COVERED:
{module_summaries}

KEY LEARNING OUTCOMES:
{chr(10).join(['- ' + o for o in all_outcomes[:8]])}

OUTPUT FORMAT:

PART 1:
For each module (except last):
"Module [Number in Hindi]: [Title in Hindi],
इस module में हमने जाना कि [2-3 lines]. चलिए अब बढ़ते हैं अगले module की ओर।"

For the LAST module:
"Module [Number in Hindi]: [Title in Hindi],
इस module में हमने जाना कि [2-3 lines]. चलिए अब बढ़ते हैं निष्कर्ष की ओर।"

PART 2:
Key takeaways summarising the entire course (100 words per key takeaway).
End with: "अब इस कोर्स के समापन पर चलिए एक अंतिम प्रश्नोत्तरी की ओर बढ़ते हैं जिसको सफलतापूर्वक ख़तम करके आप सर्टिफिकेट प्राप्त कर सकते हैं।"

RULES:
- Only what is asked, NO FILLER TEXT.
- Output is fed directly to ElevenLabs TTS — keep it clean.

PACING: ~45s per module summary; conclusion bullets ~3-5m total;
overall ~5 min read aloud. Use natural commas/periods.

Write the complete script now:"""

        return self._call_text(prompt)

    def extract_course_name(self, segments: List[Segment], video_name: str) -> str:
        """Extract course name from transcript content."""
        logger.info("📖 Extracting course name from transcript...")

        first_minutes = "\n".join([
            s.text for s in segments[:30] if s.start < 120
        ])

        if not first_minutes.strip():
            return video_name

        prompt = f"""Analyze this Hindi transcript from the beginning of an educational video and extract the COURSE NAME/TITLE.

TRANSCRIPT (first ~2 minutes):
{first_minutes[:2000]}

RULES:
1. Look for explicit course title mentions
2. Look for phrases like "इस कोर्स में", "यह प्रशिक्षण", "आज हम सीखेंगे"
3. If no clear course name found, derive from main topic
4. Output ONLY the course name in Hindi, nothing else
5. Keep it concise (max 8-10 words)

Course name:"""

        try:
            course_name = self._call_text(prompt).strip()
            if len(course_name) > 100:
                course_name = course_name[:100]
            logger.info(f"✅ Extracted course name: {course_name}")
            return course_name
        except Exception as e:
            logger.warning(f"⚠️ Could not extract course name: {e}")
            return video_name

# @title Output Generation Module

class OutputGenerator:
    """Generate all output files with comprehensive detail."""

    def __init__(self, video_name: str, course_name: Optional[str] = None):
        self.video_name = video_name
        self.course_name = course_name or config.course_name or video_name
        self.output_dir = ensure_dir(str(Path(config.output_folder) / sanitize_filename(video_name)))
        logger.info(f"📁 Output directory: {self.output_dir}")

    def save_all(self, modules: List[Module], cues: List[VisualCue],
                 segments: List[Segment], intro: str, outro: str,
                 duration: float, reference: Optional[ReferenceStructure],
                 module_intros: Optional[Dict[int, str]] = None):
        """Save all outputs."""

        self._save_course_structure(modules, duration, reference)
        self._save_visual_cut_list(cues)
        self._save_scripts(intro, outro)
        self._save_module_intros(module_intros) if module_intros else None
        self._save_transcript(segments)
        self._save_course_name()
        self._save_reference_mapping(modules, reference)
        self._save_summary_report(modules, cues, duration, reference)

        logger.info(f"✅ All outputs saved to: {self.output_dir}")

    def _save_course_name(self):
        """Save course name to a dedicated file."""
        (self.output_dir / "course_name.txt").write_text(
            self.course_name,
            encoding='utf-8'
        )

    def _save_course_structure(self, modules: List[Module], duration: float,
                                reference: Optional[ReferenceStructure]):
        """Save comprehensive course structure JSON."""

        ref_info = None
        if reference:
            ref_info = {
                "source_files": reference.source_file,
                "file_type": reference.file_type,
                "total_pages_slides": reference.page_count,
                "toc_items_count": len(reference.toc),
                "terminology_count": len(reference.terminology),
                "key_concepts": reference.key_concepts[:20],
                "learning_objectives": reference.learning_objectives[:15]
            }

        structure = {
            "metadata": {
                "course_name": self.course_name,
                "video_name": self.video_name,
                "duration_formatted": format_time(duration),
                "duration_seconds": duration,
                "total_modules": len(modules),
                "generated_at": datetime.now().isoformat(),
                "analyzer_version": "8.0"
            },
            "reference_material": ref_info,
            "modules": [
                {
                    "number": m.number,
                    "name_hindi": m.name_hindi,
                    "name_english": m.name_english,
                    "timing": {
                        "start": format_time(m.start_time),
                        "end": format_time(m.end_time),
                        "duration_seconds": m.duration_seconds
                    },
                    "syllabus_mapping": {
                        "matched_topic": m.matched_syllabus_topic,
                        "page_reference": m.syllabus_page_reference,
                        "confidence": m.match_confidence,
                        "reasoning": m.match_reasoning
                    },
                    "content": {
                        "key_topics": m.key_topics,
                        "learning_outcomes": m.learning_outcomes,
                        "terminology": m.terminology_used
                    },
                    "summaries": {
                        "hindi": m.summary_hindi,
                        "english": m.summary_english
                    },
                }
                for m in modules
            ]
        }

        with open(self.output_dir / "course_structure.json", 'w', encoding='utf-8') as f:
            json.dump(structure, f, ensure_ascii=False, indent=2)

    def _save_visual_cut_list(self, cues: List[VisualCue]):
        """Save comprehensive visual cut list."""

        # Detailed JSON
        cue_data = [
            {
                "timestamp": format_time(c.timestamp),
                "end_timestamp": format_time(c.end_timestamp),
                "duration_seconds": c.duration_seconds,
                "spoken_context": c.spoken_context,
                "visual_requirement": c.visual_requirement,
                "bullet_points": c.bullet_points,
                "insert_type": c.insert_type,
                "priority": c.priority,
                "reference_link": c.reference_material_link,
                "search_keywords": c.search_keywords,
                "design_notes": c.design_notes,
                "text_overlays": c.text_overlays,
                "layout_hint": c.layout_hint,
                "transition_in": c.transition_in,
                "transition_out": c.transition_out,
                "audio_duck": c.audio_duck,
            }
            for c in cues
        ]

        with open(self.output_dir / "visual_cues.json", 'w', encoding='utf-8') as f:
            json.dump({"total_cues": len(cues), "cues": cue_data}, f, ensure_ascii=False, indent=2)

        # Excel for editors — only timestamps, spoken context, and bullet points
        df_data = [{
            "Timestamp": format_time(c.timestamp),
            "End_Time": format_time(c.end_timestamp),
            "Spoken_Context": c.spoken_context,
            "Bullet_Points": "\n".join(
                f"• {bp.lstrip('•·‣-– ').strip()}" for bp in c.bullet_points
            ) if c.bullet_points else "",
            "Search Keywords": c.search_keywords,
        } for c in cues]

        df = pd.DataFrame(df_data)
        writer = pd.ExcelWriter(self.output_dir / "visual_cues.xlsx", engine='openpyxl')
        df.to_excel(writer, index=False, sheet_name='Visual Cues')
        ws = writer.sheets['Visual Cues']
        from openpyxl.styles import Alignment, Font

        # Fixed column widths: Timestamp=12, End_Time=12, Spoken_Context=60, Bullet_Points=50
        col_widths = {'A': 12, 'B': 12, 'C': 60, 'D': 50}
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        # Bold header row
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')

        # Wrap text and auto-fit row height for all data cells
        for row in range(2, len(df_data) + 2):
            max_lines = 1
            for col in range(1, 5):
                cell = ws.cell(row=row, column=col)
                cell.alignment = Alignment(wrap_text=True, vertical='top')
                # Count lines to set row height
                text = str(cell.value or "")
                lines = text.count('\n') + 1
                # Estimate extra wrapping for long lines
                col_letter = cell.column_letter
                col_w = col_widths.get(col_letter, 20)
                for line in text.split('\n'):
                    lines += max(0, len(line) // col_w)
                max_lines = max(max_lines, lines)
            ws.row_dimensions[row].height = max(15, max_lines * 15)

        writer.close()

    def _save_scripts(self, intro: str, outro: str):
        """Save intro and outro scripts."""
        (self.output_dir / "intro_script.txt").write_text(
            f"{'='*70}\nINTRODUCTION SCRIPT - {self.video_name}\n{'='*70}\n\n{intro}",
            encoding='utf-8'
        )
        (self.output_dir / "outro_script.txt").write_text(
            f"{'='*70}\nOUTRO SCRIPT - {self.video_name}\n{'='*70}\n\n{outro}",
            encoding='utf-8'
        )

    def _save_module_intros(self, module_intros: Dict[int, str]):
        """Save module intro scripts in a subfolder."""
        intros_dir = self.output_dir / "module_intros"
        intros_dir.mkdir(parents=True, exist_ok=True)

        for module_num, script in module_intros.items():
            script_path = intros_dir / f"module_{module_num}_intro.txt"
            script_path.write_text(
                f"{'='*50}\nMODULE {module_num} INTRO\n{'='*50}\n\n{script}",
                encoding='utf-8'
            )
        logger.info(f"   📁 Saved {len(module_intros)} module intro scripts to module_intros/")

    def _save_transcript(self, segments: List[Segment]):
        """Save full transcript."""
        with open(self.output_dir / "full_transcript.txt", 'w', encoding='utf-8') as f:
            f.write(f"{'='*70}\nFULL TRANSCRIPT: {self.video_name}\n{'='*70}\n\n")
            for s in segments:
                f.write(f"[{format_time(s.start)} - {format_time(s.end)}]\n{s.text}\n\n")

    def _save_reference_mapping(self, modules: List[Module], reference: Optional[ReferenceStructure]):
        """Save reference material mapping report."""
        if not reference:
            return

        with open(self.output_dir / "reference_mapping.txt", 'w', encoding='utf-8') as f:
            f.write(f"{'='*70}\nREFERENCE MATERIAL MAPPING REPORT\n{'='*70}\n\n")
            f.write(f"Reference Source: {reference.source_file}\n")
            f.write(f"Total Pages/Slides: {reference.page_count}\n\n")

            f.write(f"{'-'*70}\nMODULE TO SYLLABUS MAPPING\n{'-'*70}\n\n")

            for m in modules:
                f.write(f"Module {m.number}: {m.name_english}\n")
                f.write(f"  Video Time: {format_time(m.start_time)} - {format_time(m.end_time)}\n")
                f.write(f"  Matched To: {m.matched_syllabus_topic}\n")
                f.write(f"  Reference: {m.syllabus_page_reference}\n")
                f.write(f"  Confidence: {m.match_confidence}\n")
                f.write(f"  Reasoning: {m.match_reasoning}\n\n")

            f.write(f"\n{'-'*70}\nREFERENCE TABLE OF CONTENTS\n{'-'*70}\n\n")
            for item in reference.toc:
                indent = "  " * item.get("level", 0)
                f.write(f"{indent}• {item['title']} (Page: {item['page']})\n")

    def _save_summary_report(self, modules: List[Module], cues: List[VisualCue],
                             duration: float, reference: Optional[ReferenceStructure]):
        """Save executive summary report."""

        with open(self.output_dir / "analysis_summary.txt", 'w', encoding='utf-8') as f:
            f.write(f"""{'='*70}
VIDEO ANALYSIS SUMMARY REPORT
{'='*70}

COURSE NAME: {self.course_name}
VIDEO: {self.video_name}
DURATION: {format_time(duration)} ({duration:.1f} seconds)
ANALYZED: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
REFERENCE: {reference.source_file if reference else 'None'}

{'='*70}
MODULES OVERVIEW ({len(modules)} total)
{'='*70}

""")
            for m in modules:
                f.write(f"""
Module {m.number}: {m.name_hindi}
          {m.name_english}
─────────────────────────────────────────────────────────────────────
Time:       {format_time(m.start_time)} - {format_time(m.end_time)} ({m.duration_seconds:.0f}s)
Syllabus:   {m.matched_syllabus_topic} [{m.match_confidence}]
Topics:     {', '.join(m.key_topics)}
Outcomes:   {'; '.join(m.learning_outcomes[:2])}
Summary:    {m.summary_english}
""")

            f.write(f"""
{'='*70}
VISUAL CUES SUMMARY ({len(cues)} total)
{'='*70}

Priority Breakdown:
  Critical: {len([c for c in cues if c.priority == 'critical'])}
  High:     {len([c for c in cues if c.priority == 'high'])}
  Medium:   {len([c for c in cues if c.priority == 'medium'])}
  Low:      {len([c for c in cues if c.priority == 'low'])}

Type Breakdown:
""")
            type_counts = {}
            for c in cues:
                type_counts[c.insert_type] = type_counts.get(c.insert_type, 0) + 1
            for t, count in sorted(type_counts.items(), key=lambda x: -x[1]):
                f.write(f"  {t}: {count}\n")

            f.write(f"""
{'='*70}
OUTPUT FILES GENERATED
{'='*70}

  1. course_name.txt         - Extracted course name/title
  2. course_structure.json   - Complete course structure with modules
  3. visual_cues.xlsx        - Editor's cut list (Timestamps, Context, Descriptions)
  4. visual_cues.json        - Detailed visual cue data (all fields)
  5. intro_script.txt        - Hindi introduction script
  6. outro_script.txt        - Hindi conclusion script
  7. module_intros/          - Module intro scripts (40-45 words each)
     └─ module_N_intro.txt   - Intro script for Module N
  8. intro_voiceover.mp3     - Hindi intro voiceover (if ElevenLabs key set)
  9. outro_voiceover.mp3     - Hindi outro voiceover (if ElevenLabs key set)
 10. module_intros/          - Module intro voiceovers (if ElevenLabs key set)
     └─ module_N_intro_voiceover.mp3
 11. full_transcript.txt     - Complete timestamped transcript
 12. reference_mapping.txt   - Syllabus mapping report (if reference provided)
 13. analysis_summary.txt    - This summary report

{'='*70}
""")

# @title Main Video Analyser Class
class VideoAnalyzer:
    """Main video analyzer orchestrator."""

    def __init__(self, reference_path: Optional[str] = None):
        if not config.gemini_api_key:
            raise ValueError("❌ Please set your Gemini API key in config!")

        self.audio_extractor = AudioExtractor()
        self.transcriber = Transcriber()
        self.ref_parser = ReferenceParser()

        # Parse reference material (file or folder)
        self.reference = None
        ref_path = reference_path or config.reference_folder

        if ref_path:
            path = Path(ref_path)
            if path.is_dir():
                self.reference = self.ref_parser.parse_folder(str(path))
            elif path.is_file():
                self.reference = self.ref_parser.parse_file(str(path))

        self.analyzer = Analyzer(self.reference)

        logger.info("✅ VideoAnalyzer initialized")

    def process(self, video_path: Path) -> Dict:
        """Process a single video."""
        video_name = video_path.stem
        logger.info(f"\n{'='*70}\n🎬 PROCESSING: {video_name}\n{'='*70}")

        if self.reference:
            logger.info(f"📚 Reference material: {self.reference.source_file}")

        # CHECK FOR CACHED TRANSCRIPT FIRST (before audio extraction)
        temp_audio_path = Path(config.temp_dir) / f"{video_name}.mp3"
        cached_segments = self.transcriber._load_cache(temp_audio_path)

        if cached_segments:
            logger.info("⚡ Using cached transcript - skipping audio extraction")
            segments = cached_segments

            # Get duration from video metadata (without extracting audio)
            result = subprocess.run(
                ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_format", str(video_path)],
                capture_output=True, text=True
            )
            duration = float(json.loads(result.stdout)["format"]["duration"])
            logger.info(f"📹 Video duration: {format_time(duration)}")

        else:
            # Extract audio only if no cache exists
            audio_path, duration = self.audio_extractor.extract(video_path)

            # Transcribe
            segments = self.transcriber.transcribe(audio_path)

        # ---- Step 1: Module analysis (must complete first) ----
        modules = self.analyzer.analyze_modules(segments, duration)

        # ---- Step 2: Visual cues + scripts in parallel ----
        # identify_visual_cues, generate_intro_script, generate_outro_script,
        # and generate_module_intro_scripts are independent — run concurrently.
        logger.info("⚡ Running visual cues + all scripts in parallel...")
        with ThreadPoolExecutor(max_workers=4) as executor:
            future_cues = executor.submit(
                self.analyzer.identify_visual_cues, segments, modules, duration
            )
            future_intro = executor.submit(
                self.analyzer.generate_intro_script, modules, video_name
            )
            future_outro = executor.submit(
                self.analyzer.generate_outro_script, modules
            )
            future_module_intros = executor.submit(
                self.analyzer.generate_module_intro_scripts, modules
            )

            # Collect results (exceptions propagate on .result())
            cues = future_cues.result()
            intro = future_intro.result()
            outro = future_outro.result()
            module_intros = future_module_intros.result()

        # Extract course name if not set
        if not config.course_name:
            config.course_name = self.analyzer.extract_course_name(segments, video_name)

        # Save outputs
        output = OutputGenerator(video_name, course_name=config.course_name or None)
        output.save_all(modules, cues, segments, intro, outro, duration, self.reference, module_intros)

        return {
            "video": video_name,
            "duration": format_time(duration),
            "modules": len(modules),
            "visual_cues": len(cues),
            "reference_used": self.reference.source_file if self.reference else None,
            "status": "success"
        }

    def run(self) -> List[Dict]:
        """Process all videos in input folder."""
        folder = Path(config.input_folder)
        videos = list(folder.glob("*.mp4")) + list(folder.glob("*.mkv")) + list(folder.glob("*.mov"))
        videos += list(folder.glob("*.MP4")) + list(folder.glob("*.MKV")) + list(folder.glob("*.MOV"))

        if not videos:
            logger.warning("❌ No video files found!")
            return []

        logger.info(f"📁 Found {len(videos)} video(s) to process")

        results = []

        # Add progress bar
        with tqdm(total=len(videos), desc="Processing Videos", unit="video") as pbar:
            logger.pbar = pbar  # Attach progress bar to logger

            for video in videos:
                pbar.set_description(f"Processing: {video.name[:30]}")
                try:
                    result = self.process(video)
                    results.append(result)
                    pbar.set_postfix({"Status": "✅", "Modules": result['modules']})
                except Exception as e:
                    logger.error(f"❌ Failed to process {video.name}: {e}")
                    results.append({
                        "video": video.name,
                        "status": "failed",
                        "error": str(e)
                    })
                    pbar.set_postfix({"Status": "❌"})
                pbar.update(1)

            logger.pbar = None

        self.audio_extractor.cleanup()
        return results

# @title Google Drive Watcher
class GoogleDriveWatcher:
    def __init__(self, reference_path: Optional[str] = None, once: bool = False):
        self.once = once
        self.poll_interval = config.drive_poll_interval
        self._stop = threading.Event()
        self._processed: set = set()

        if not shutil.which("rclone"):
            logger.error("rclone is not installed. Install it with: sudo dnf install rclone")
            sys.exit(1)

        remote = config.drive_remote
        base = config.drive_base_path
        self.remote_prefix = f"{remote}:{base}/" if base else f"{remote}:"
        self.to_process_remote = self.remote_prefix + "Module_division"
        self.done_remote = self.remote_prefix + "Module_division_Done"

        self.local_work = Path("/home/hots/Downloads/md_temp")
        self.local_work.mkdir(parents=True, exist_ok=True)

        self.analyzer = VideoAnalyzer(reference_path=reference_path)

    def _rclone(self, args: list, timeout: int = 300, live: bool = False, quiet: bool = False) -> str:
        cmd = ["rclone"] + args
        if not quiet:
            logger.info(f"  rclone: {' '.join(cmd)}")
        if live:
            result = subprocess.run(cmd, text=True, timeout=timeout,
                                    stdout=None, stderr=None)
            if result.returncode != 0:
                raise RuntimeError(f"rclone failed (exit {result.returncode})")
            return ""
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        if result.returncode != 0:
            raise RuntimeError(f"rclone failed: {result.stderr.strip()}")
        return result.stdout

    def validate(self) -> bool:
        try:
            self._rclone(["lsf", self.to_process_remote + "/", "--max-depth", "0"], timeout=30)
        except RuntimeError as e:
            err = str(e)
            if "didn't find section" in err or "not found" in err:
                logger.error(f"rclone remote '{config.drive_remote}' is not configured. "
                           f"Run: rclone config")
            else:
                logger.error(f"Cannot access {self.to_process_remote}: {e}")
            return False
        except FileNotFoundError:
            logger.error("rclone is not installed. Install it with: sudo dnf install rclone")
            return False
        return True

    def _discover_folders(self) -> List[str]:
        try:
            output = self._rclone(["lsf", self.to_process_remote + "/", "--dirs-only"], quiet=True)
        except RuntimeError as e:
            logger.warning(f"Error scanning Module_division: {e}")
            return []
        folders = []
        for line in output.strip().splitlines():
            name = line.strip().rstrip("/")
            if name and name not in self._processed:
                folders.append(name)
        return sorted(folders)

    def _download_folder(self, folder_name: str) -> Path:
        local_dir = self.local_work / folder_name
        remote_path = f"{self.to_process_remote}/{folder_name}"
        logger.info(f"  Downloading {folder_name} from Drive...")
        self._rclone(["copy", remote_path, str(local_dir),
                      "--progress", "--transfers", "8", "--checkers", "16",
                      "--drive-chunk-size", "64M", "--buffer-size", "64M"],
                     timeout=3600, live=True)
        return local_dir

    def _upload_results(self, folder_name: str, local_folder: Path):
        remote_base = f"{self.to_process_remote}/{folder_name}"

        for video_dir in local_folder.iterdir():
            if video_dir.is_dir():
                remote_video_dir = f"{remote_base}/{video_dir.name}"
                logger.info(f"  Uploading {video_dir.name}/ to Drive...")
                self._rclone(["copy", str(video_dir), remote_video_dir,
                              "--progress", "--transfers", "8", "--checkers", "16",
                              "--drive-chunk-size", "64M", "--buffer-size", "64M"],
                             timeout=3600, live=True)

    def _move_to_done(self, folder_name: str):
        src = f"{self.to_process_remote}/{folder_name}"
        dest = f"{self.done_remote}/{folder_name}"

        try:
            existing = self._rclone(["lsf", self.done_remote + "/", "--dirs-only"], timeout=120)
            existing_names = {l.strip().rstrip("/") for l in existing.strip().splitlines() if l.strip()}
        except (RuntimeError, subprocess.TimeoutExpired):
            existing_names = set()

        if folder_name in existing_names:
            suffix = 1
            while f"{folder_name}_{suffix}" in existing_names:
                suffix += 1
            dest = f"{self.done_remote}/{folder_name}_{suffix}"

        try:
            self._rclone(["moveto", src, dest], timeout=3600)
            logger.info(f"  Moved to Done: {dest.split('/')[-1]}")
        except RuntimeError as e:
            logger.error(f"  Could not move {folder_name} to Done: {e}")

    def _cleanup_local(self, folder_name: str):
        local_dir = self.local_work / folder_name
        if local_dir.is_dir():
            shutil.rmtree(str(local_dir), ignore_errors=True)

    def _process_folder(self, folder_name: str) -> bool:
        local_folder = self._download_folder(folder_name)

        videos = list(local_folder.glob("*.mp4")) + list(local_folder.glob("*.mkv")) + list(local_folder.glob("*.mov"))
        videos += list(local_folder.glob("*.MP4")) + list(local_folder.glob("*.MKV")) + list(local_folder.glob("*.MOV"))

        if not videos:
            logger.warning(f"  No videos found in {folder_name} -- skipping")
            self._cleanup_local(folder_name)
            return False

        logger.info(f"  Found {len(videos)} video(s) in {folder_name}")

        # Look for reference files (PDF/PPTX) in the same folder
        reference_files = list(local_folder.glob("*.pdf")) + list(local_folder.glob("*.PDF"))
        reference_files += list(local_folder.glob("*.pptx")) + list(local_folder.glob("*.PPTX"))

        reference_path = None
        if reference_files:
            # Use the first reference file found
            reference_path = str(reference_files[0])
            logger.info(f"  Using reference file: {reference_path}")

        original_input = config.input_folder
        original_output = config.output_folder

        try:
            config.input_folder = str(local_folder)
            config.output_folder = str(local_folder)

            # Create a new analyzer instance with reference for this folder
            analyzer = VideoAnalyzer(reference_path=reference_path)

            results = []
            for video in videos:
                if self._stop.is_set():
                    return False
                try:
                    logger.info(f"  Processing: {video.name}")
                    result = analyzer.process(video)
                    results.append(result)
                    logger.info(f"  ✅ Completed: {video.name}")
                except Exception as e:
                    logger.error(f"  ❌ Failed: {video.name} -- {e}")
                    results.append({"video": video.name, "status": "failed", "error": str(e)})

            # Generate voiceovers for intro/outro scripts
            successful = [r for r in results if r.get("status") == "success"]
            if successful and voiceover_config.api_key:
                generate_voiceovers(str(local_folder))

            self._upload_results(folder_name, local_folder)

            return all(r.get("status") == "success" for r in results)

        finally:
            config.input_folder = original_input
            config.output_folder = original_output

    def run(self):
        if not self.validate():
            sys.exit(1)

        logger.info("Google Drive watcher active (rclone)")
        logger.info(f"  Remote:     {self.to_process_remote}")
        logger.info(f"  Done:       {self.done_remote}")
        logger.info(f"  Local work: {self.local_work}")
        if not self.once:
            logger.info(f"  Poll:       every {self.poll_interval}s  (Ctrl+C to stop)")

        original_handler = signal.getsignal(signal.SIGINT)

        def _sigint(sig, frame):
            logger.info("\nShutting down watcher...")
            self._stop.set()

        signal.signal(signal.SIGINT, _sigint)

        try:
            while not self._stop.is_set():
                folders = self._discover_folders()
                if folders:
                    logger.info(f"Found {len(folders)} folder(s) to process")

                for folder_name in folders:
                    if self._stop.is_set():
                        break

                    logger.info(f"\n{'='*70}")
                    logger.info(f"Processing folder: {folder_name}")
                    logger.info(f"{'='*70}")

                    try:
                        success = self._process_folder(folder_name)
                        self._processed.add(folder_name)

                        if success:
                            logger.info(f"✅ Folder complete: {folder_name}")
                            self._move_to_done(folder_name)
                        else:
                            logger.warning(f"⚠️ Folder had errors: {folder_name}")

                    except Exception as e:
                        logger.error(f"❌ Folder failed: {folder_name} -- {e}")
                        self._processed.add(folder_name)

                    finally:
                        self._cleanup_local(folder_name)

                if self.once:
                    break

                if not self._stop.is_set():
                    self._stop.wait(self.poll_interval)

        finally:
            signal.signal(signal.SIGINT, original_handler)
            if self.local_work.exists():
                shutil.rmtree(str(self.local_work), ignore_errors=True)
            logger.info("Watcher stopped")

# @title Main Execution
def main(reference_path: Optional[str] = None):
    """
    Main entry point.

    Args:
        reference_path: Path to PDF/PPTX file or folder containing reference materials
    """
    import argparse

    parser = argparse.ArgumentParser(description="Hindi Educational Video Analyzer with Google Drive support")
    parser.add_argument("--drive-mode", action="store_true", help="Enable Google Drive watcher mode")
    parser.add_argument("--drive-once", action="store_true", help="Process Drive folders once and exit")
    parser.add_argument("--reference", type=str, help="Path to reference material (PDF/PPTX file or folder)")
    parser.add_argument("--skip-voiceover", action="store_true", help="Skip voiceover generation")
    args = parser.parse_args()

    if args.reference:
        reference_path = args.reference

    if args.drive_mode or args.drive_once:
        print("""
    ╔════════════════════════════════════════════════════════════════════╗
    ║     HINDI EDUCATIONAL VIDEO ANALYZER v8.0 - DRIVE MODE             ║
    ║     Google Drive Watcher for Module Division                       ║
    ╚════════════════════════════════════════════════════════════════════╝
        """, flush=True)

        watcher = GoogleDriveWatcher(reference_path=reference_path, once=args.drive_once)
        watcher.run()
        return

    print("""
    ╔════════════════════════════════════════════════════════════════════╗
    ║     HINDI EDUCATIONAL VIDEO ANALYZER v8.0                          ║
    ║     Comprehensive Output Mode - Maximum Detail & Precision         ║
    ╚════════════════════════════════════════════════════════════════════╝
    """, flush=True)

    # Uncomment for Colab
    # from google.colab import drive
    # drive.mount('/content/drive')

    analyzer = VideoAnalyzer(reference_path=reference_path)
    results = analyzer.run()

    # Summary
    print(f"\n{'='*70}")
    print("📊 PROCESSING COMPLETE")
    print(f"{'='*70}")

    successful = [r for r in results if r["status"] == "success"]
    failed = [r for r in results if r["status"] == "failed"]

    print(f"\n✅ Successful: {len(successful)}")
    print(f"❌ Failed: {len(failed)}")

    for r in successful:
        ref_info = f" | Ref: {r['reference_used']}" if r.get('reference_used') else ""
        print(f"  • {r['video']} | {r['duration']} | {r['modules']} modules | {r['visual_cues']} cues{ref_info}")

    for r in failed:
        print(f"  • {r['video']}: {r.get('error', 'Unknown error')}")

    # Generate voiceovers for intro/outro scripts
    if not args.skip_voiceover and successful:
        generate_voiceovers(config.output_folder)

    print(f"\n📁 Output folder: {config.output_folder}")
    print("\nGenerated files per video:")
    print("  1. course_name.txt         - Extracted course name/title")
    print("  2. course_structure.json   - Complete course structure")
    print("  3. visual_cues.xlsx        - Editor's cut list (Timestamps, Context, Descriptions)")
    print("  4. visual_cues.json        - Detailed visual cue data (all fields)")
    print("  5. intro_script.txt        - Hindi introduction script")
    print("  6. outro_script.txt        - Hindi outro script")
    print("  7. module_intros/          - Module intro scripts (40-45 words each)")
    print("  8. intro_voiceover.mp3     - Hindi intro voiceover (if ElevenLabs key set)")
    print("  9. outro_voiceover.mp3     - Hindi outro voiceover (if ElevenLabs key set)")
    print(" 10. module_intros/          - Module intro voiceovers (if ElevenLabs key set)")
    print(" 11. full_transcript.txt     - Complete transcript")
    print(" 12. reference_mapping.txt   - Syllabus mapping (if reference provided)")
    print(" 13. analysis_summary.txt    - Executive summary")


# @title VO GEN
"""
================================================================================
Hindi Voiceover Generator using ElevenLabs API
================================================================================

This script generates natural Hindi voiceovers for the intro and outro scripts
created by the Hindi Video Analyzer. Run this cell after the main analysis.

Requirements:
- ElevenLabs API key (get from: https://elevenlabs.io)
- Generated script files from the video analyzer

================================================================================
"""

# =============================================================================
# CELL: Hindi Voiceover Generator Code
# =============================================================================


# =============================================================================
# CONFIGURATION - MODIFY THESE VALUES
# =============================================================================

@dataclass
class VoiceoverConfig:
    """Configuration for voiceover generation."""

    # -------------------------------------------------------------------------
    # REQUIRED: Set your ElevenLabs API key
    # Get it from: https://elevenlabs.io/app/settings/api-keys
    # -------------------------------------------------------------------------
    api_key: str = os.environ.get("ELEVENLABS_API_KEY", "")  # <-- Or set directly here

    # -------------------------------------------------------------------------
    # Voice Selection for Hindi
    # -------------------------------------------------------------------------
    # Recommended multilingual voices that support Hindi:
    # Female voices:
    # - "pFZP5JQG7iQjIQuC4Bku" - Lily (Female, warm, clear)
    # - "XB0fDUnXU5powFXDhCwa" - Charlotte (Female, professional)
    # - "EXAVITQu4vr4xnSDxMaL" - Sarah (Female, soft)
    # - "mActWQg9kibLro6Z2ouY" - Riya Rao (Female)
    # Male voices:
    # - "onwK4e9ZLuTAKqWW03F9" - Daniel (Male, confident)
    # - "TX3LPaxmHKxFdv7VOQHJ" - Liam (Male, articulate)
    # - "tTZ0TVc9Q1bbWngiduLK" - Rudra (Male)

    # Default voice (used as fallback when auto-detection is inconclusive)
    voice_id: str = "tTZ0TVc9Q1bbWngiduLK"  # Rudra (Male)
    # Male/Female voices for auto-detection from subtitles
    male_voice_id: str = "tTZ0TVc9Q1bbWngiduLK"    # Rudra (Male)
    female_voice_id: str = "mActWQg9kibLro6Z2ouY"   # Riya Rao (Female)

    # -------------------------------------------------------------------------
    # Voice Settings (Fine-tune the output)
    # -------------------------------------------------------------------------
    stability: float = 0.5        # 0.0-1.0: Higher = more consistent, less expressive
    similarity_boost: float = 0.75  # 0.0-1.0: Higher = closer to original voice
    style: float = 0.4            # 0.0-1.0: Style intensity (for v2 models)
    use_speaker_boost: bool = True  # Enhance speaker clarity

    # -------------------------------------------------------------------------
    # Model Selection
    # -------------------------------------------------------------------------
    # eleven_multilingual_v2 - Best quality for Hindi (recommended)
    # eleven_turbo_v2_5 - Faster, good quality
    model_id: str = "eleven_multilingual_v2"

    # -------------------------------------------------------------------------
    # Output Settings
    # -------------------------------------------------------------------------
    # mp3_44100_128 - Good balance of quality and size
    # mp3_44100_192 - Higher quality
    # pcm_44100 - Uncompressed (largest, best quality)
    output_format: str = "mp3_44100_128"


# Initialize configuration
voiceover_config = VoiceoverConfig()


# =============================================================================
# SPEAKER GENDER DETECTION FROM HINDI SUBTITLES
# =============================================================================

def detect_speaker_gender(transcript_text: str) -> str:
    """
    Detect speaker gender from Hindi transcript using grammatical gender markers.

    Hindi verbs conjugate differently for masculine and feminine speakers.
    This function counts gendered verb forms to determine the speaker's gender.
    Works with Deepgram nova-3 Hindi (smart_format + punctuate) output.
    Does NOT modify the transcript — read-only regex matching.

    Returns: "male", "female", or "unknown"
    """
    # Masculine verb/auxiliary forms
    male_markers = [
        # Past tense perfective
        "गया", "बोला", "रहा", "बैठा", "आया", "था",
        "सोचा", "देखा", "सुना", "बनाया", "पहुँचा", "पहुंचा", "समझा",
        "बताया", "पूछा", "मिला", "लगा", "हुआ", "चुका",
        "रुका", "उठा", "चला", "पाया", "लाया", "दिया",
        "किया", "लिया", "सीखा", "माना",
        # Habitual / present (common in instructional speech)
        "करता", "जाता", "आता", "बोलता", "सुनता", "देखता",
        "समझता", "पढ़ता", "लिखता", "सकता", "चाहता", "बताता",
        "समझाता", "सिखाता", "कहता", "रखता", "मानता", "जानता",
        "सोचता", "लेता", "देता", "पूछता", "मिलता", "लगता",
        "दिखाता", "उठाता", "चलाता",
        # Adjective / participle
        "वाला",
    ]

    # Feminine verb/auxiliary forms
    female_markers = [
        # Past tense perfective
        "गई", "बोली", "रही", "बैठी", "आई", "थी",
        "सोची", "देखी", "सुनी", "बनाई", "पहुँची", "पहुंची", "समझी",
        "बताई", "पूछी", "मिली", "लगी", "हुई", "चुकी",
        "रुकी", "उठी", "चली", "पाई", "लाई", "दी",
        "सीखी", "मानी",
        # Habitual / present
        "करती", "जाती", "आती", "बोलती", "सुनती", "देखती",
        "समझती", "पढ़ती", "लिखती", "सकती", "चाहती", "बताती",
        "समझाती", "सिखाती", "कहती", "रखती", "मानती", "जानती",
        "सोचती", "लेती", "देती", "पूछती", "मिलती", "लगती",
        "दिखाती", "उठाती", "चलाती",
        # Adjective / participle
        "वाली",
    ]

    male_count = 0
    female_count = 0

    # Custom Devanagari word boundary: match marker NOT surrounded by Devanagari
    # letters/matras (U+0900-0963, U+0966-097F), excluding danda/double-danda
    # so "था।" and "था," match correctly. Does NOT modify the transcript text.
    DEVA = '[\u0900-\u0963\u0966-\u097f]'
    for marker in male_markers:
        pattern = r'(?<!' + DEVA + ')' + re.escape(marker) + r'(?!' + DEVA + ')'
        male_count += len(re.findall(pattern, transcript_text))

    for marker in female_markers:
        pattern = r'(?<!' + DEVA + ')' + re.escape(marker) + r'(?!' + DEVA + ')'
        female_count += len(re.findall(pattern, transcript_text))

    total = male_count + female_count
    print(f"   🔍 Gender markers found: male={male_count}, female={female_count}, total={total}")

    if total == 0:
        return "unknown"

    if male_count > female_count:
        return "male"
    elif female_count > male_count:
        return "female"
    else:
        return "unknown"


def get_voice_id_for_gender(gender: str) -> str:
    """Return the appropriate voice_id based on detected gender."""
    if gender == "female":
        print(f"   🔍 Speaker detected as FEMALE → using voice: {voiceover_config.female_voice_id}")
        return voiceover_config.female_voice_id
    elif gender == "male":
        print(f"   🔍 Speaker detected as MALE → using voice: {voiceover_config.male_voice_id}")
        return voiceover_config.male_voice_id
    else:
        print(f"   🔍 Speaker gender inconclusive → using default voice: {voiceover_config.voice_id}")
        return voiceover_config.voice_id


# =============================================================================
# VOICEOVER GENERATOR CLASS
# =============================================================================

class HindiVoiceoverGenerator:
    """
    Generates natural Hindi voiceovers using ElevenLabs API.
    """

    def __init__(self, config: VoiceoverConfig):
        """Initialize the generator with configuration."""
        self.config = config
        self.api_key = config.api_key
        self.base_url = "https://api.elevenlabs.io/v1"

        # Validate API key
        if self.api_key == "YOUR_ELEVENLABS_API_KEY":
            raise ValueError(
                "❌ Please set your ElevenLabs API key!\n"
                "   Get your key from: https://elevenlabs.io/app/settings/api-keys\n"
                "   Set it: voiceover_config.api_key = 'your-key-here'"
            )

        print("✅ HindiVoiceoverGenerator initialized!")

    def get_available_voices(self) -> List[Dict]:
        """Fetch all available voices from ElevenLabs."""
        print("🔍 Fetching available voices...")

        response = requests.get(
            f"{self.base_url}/voices",
            headers={"xi-api-key": self.api_key}
        )

        if response.status_code == 200:
            voices = response.json()["voices"]
            print(f"   ✅ Found {len(voices)} voices")
            return voices
        else:
            print(f"   ❌ Error: {response.status_code}")
            return []

    def list_hindi_compatible_voices(self) -> List[Dict]:
        """List voices that support Hindi (multilingual voices)."""
        voices = self.get_available_voices()

        hindi_voices = []
        for voice in voices:
            labels = voice.get("labels", {})
            description = str(voice.get("description", "")).lower()

            # Check for multilingual support
            is_multilingual = (
                "multilingual" in str(labels).lower() or
                "multilingual" in description or
                voice.get("category") == "cloned"
            )

            if is_multilingual:
                hindi_voices.append({
                    "voice_id": voice["voice_id"],
                    "name": voice["name"],
                    "category": voice.get("category", "premade"),
                    "preview_url": voice.get("preview_url")
                })

        print(f"\n🎙️ Hindi-Compatible Voices ({len(hindi_voices)}):")
        print("-" * 60)
        for v in hindi_voices[:15]:
            print(f"  • {v['name']:20} | ID: {v['voice_id']}")
        print("-" * 60)

        return hindi_voices

    def check_usage(self) -> Dict:
        """Check current API usage and character limits."""
        response = requests.get(
            f"{self.base_url}/user/subscription",
            headers={"xi-api-key": self.api_key}
        )

        if response.status_code == 200:
            data = response.json()
            used = data.get('character_count', 0)
            limit = data.get('character_limit', 0)
            remaining = limit - used

            print("\n📊 ElevenLabs Usage:")
            print(f"   Characters used:      {used:,}")
            print(f"   Character limit:      {limit:,}")
            print(f"   Characters remaining: {remaining:,}")
            print(f"   Subscription tier:    {data.get('tier', 'N/A')}")
            return data
        else:
            print(f"❌ Could not fetch usage info")
            return {}

    def generate_voiceover(
        self,
        text: str,
        output_path: str,
        voice_id: Optional[str] = None
    ) -> Tuple[bool, str]:
        """
        Generate voiceover audio from Hindi text.

        Args:
            text: Hindi text to convert to speech
            output_path: Path to save the audio file
            voice_id: Optional voice ID override

        Returns:
            Tuple of (success, output_path or error message)
        """
        voice_id = voice_id or self.config.voice_id

        print(f"\n🎙️ Generating voiceover...")
        print(f"   📝 Text length: {len(text)} characters")
        print(f"   🗣️ Voice ID: {voice_id}")
        print(f"   🎵 Model: {self.config.model_id}")

        # Prepare request
        headers = {
            "xi-api-key": self.api_key,
            "Content-Type": "application/json"
        }

        payload = {
            "text": text,
            "model_id": self.config.model_id,
            "voice_settings": {
                "stability": self.config.stability,
                "similarity_boost": self.config.similarity_boost,
                "style": self.config.style,
                "use_speaker_boost": self.config.use_speaker_boost
            }
        }

        try:
            response = requests.post(
                f"{self.base_url}/text-to-speech/{voice_id}",
                headers=headers,
                json=payload,
                params={"output_format": self.config.output_format}
            )

            if response.status_code == 200:
                # Ensure directory exists
                os.makedirs(os.path.dirname(output_path), exist_ok=True)

                # Save audio file
                with open(output_path, "wb") as f:
                    f.write(response.content)

                file_size = os.path.getsize(output_path) / 1024
                print(f"   ✅ Saved: {output_path}")
                print(f"   📁 Size: {file_size:.1f} KB")
                return True, output_path
            else:
                error_data = response.json() if response.content else {}
                error_msg = error_data.get("detail", {}).get("message", response.text)
                print(f"   ❌ API Error {response.status_code}: {error_msg}")
                return False, error_msg

        except Exception as e:
            print(f"   ❌ Exception: {str(e)}")
            return False, str(e)

    def extract_hindi_text(self, script_content: str) -> str:
        """Extract Hindi text from script file, removing headers."""
        lines = script_content.split('\n')
        script_lines = []
        skip_header = True

        for line in lines:
            line_stripped = line.strip()

            # Skip header lines
            if skip_header:
                if (line_stripped and
                    not line_stripped.startswith('=') and
                    not line_stripped.startswith('-') and
                    not line_stripped.startswith('MODULE') and
                    not line_stripped.startswith('OUTRO') and
                    not line_stripped.startswith('Video:') and
                    not line_stripped.startswith('INTRODUCTION') and
                    not line_stripped.startswith('CONCLUSION')):
                    skip_header = False
                    script_lines.append(line)
            else:
                script_lines.append(line)

        return '\n'.join(script_lines).strip()

    def process_script_file(
        self,
        script_path: str,
        output_dir: str,
        script_type: str = "intro",
        voice_id: Optional[str] = None
    ) -> Tuple[bool, str]:
        """
        Process a script file and generate voiceover.

        Args:
            script_path: Path to script text file
            output_dir: Directory to save audio
            script_type: "intro" or "outro"
            voice_id: Optional voice ID override (e.g. from gender auto-detection)
        """
        print(f"\n📄 Processing {script_type} script...")
        print(f"   File: {os.path.basename(script_path)}")

        # Read script file
        try:
            with open(script_path, 'r', encoding='utf-8') as f:
                content = f.read()
        except FileNotFoundError:
            return False, f"File not found: {script_path}"
        except Exception as e:
            return False, f"Read error: {str(e)}"

        # Extract Hindi text
        hindi_text = self.extract_hindi_text(content)

        if not hindi_text:
            return False, "No Hindi text found in script"

        print(f"   📝 Extracted {len(hindi_text)} characters of Hindi text")

        # Generate output path
        output_path = os.path.join(output_dir, f"{script_type}_voiceover.mp3")

        # Generate voiceover
        return self.generate_voiceover(hindi_text, output_path, voice_id=voice_id)

    def process_all_scripts(self, output_folder: str) -> Dict[str, List[Dict]]:
        """
        Process all script files in the analysis output folder.

        Args:
            output_folder: Path to folder with analyzed videos

        Returns:
            Results dictionary
        """
        print("\n" + "=" * 60)
        print("🎙️ GENERATING VOICEOVERS FOR ALL SCRIPTS")
        print("=" * 60)

        results = {}

        if not os.path.exists(output_folder):
            print(f"❌ Folder not found: {output_folder}")
            return results

        # Find video directories
        video_dirs = [
            d for d in os.listdir(output_folder)
            if os.path.isdir(os.path.join(output_folder, d))
        ]

        if not video_dirs:
            print("❌ No video analysis folders found!")
            return results

        print(f"\n📁 Found {len(video_dirs)} video folder(s)\n")

        for i, video_dir in enumerate(video_dirs, 1):
            video_path = os.path.join(output_folder, video_dir)
            print(f"\n{'─'*60}")
            print(f"🎬 [{i}/{len(video_dirs)}] {video_dir}")
            print(f"{'─'*60}")

            # Auto-detect speaker gender from transcript
            transcript_path = os.path.join(video_path, "full_transcript.txt")
            detected_voice_id = None
            if os.path.exists(transcript_path):
                try:
                    with open(transcript_path, 'r', encoding='utf-8') as f:
                        transcript_text = f.read()
                    gender = detect_speaker_gender(transcript_text)
                    detected_voice_id = get_voice_id_for_gender(gender)
                except Exception as e:
                    print(f"   ⚠️ Gender detection failed: {e}, using default voice")
            else:
                print(f"   ⚠️ No transcript found for gender detection, using default voice")

            video_results = []

            # Process intro script
            intro_path = os.path.join(video_path, "intro_script.txt")
            if os.path.exists(intro_path):
                success, result = self.process_script_file(intro_path, video_path, "intro", voice_id=detected_voice_id)
                video_results.append({"type": "intro", "success": success, "result": result})
            else:
                print(f"   ⚠️ Intro script not found")
                video_results.append({"type": "intro", "success": False, "result": "File not found"})

            # Process outro script
            outro_path = os.path.join(video_path, "outro_script.txt")
            if os.path.exists(outro_path):
                success, result = self.process_script_file(outro_path, video_path, "outro", voice_id=detected_voice_id)
                video_results.append({"type": "outro", "success": success, "result": result})
            else:
                print(f"   ⚠️ Outro script not found")
                video_results.append({"type": "outro", "success": False, "result": "File not found"})

            # Process module intro scripts
            module_intros_dir = os.path.join(video_path, "module_intros")
            if os.path.isdir(module_intros_dir):
                module_intro_files = sorted([
                    f for f in os.listdir(module_intros_dir)
                    if f.startswith("module_") and f.endswith("_intro.txt")
                ])
                print(f"   📁 Found {len(module_intro_files)} module intro scripts")
                for intro_file in module_intro_files:
                    intro_path = os.path.join(module_intros_dir, intro_file)
                    # Extract module number from filename (e.g., "module_1_intro.txt" -> "module_1_intro")
                    base_name = intro_file.replace(".txt", "")
                    success, result = self.process_script_file(
                        intro_path, module_intros_dir, base_name, voice_id=detected_voice_id
                    )
                    video_results.append({"type": base_name, "success": success, "result": result})
                    time.sleep(0.5)  # Brief pause between module intros

            results[video_dir] = video_results

            # Rate limiting pause
            time.sleep(1)

        return results


# =============================================================================
# MAIN FUNCTIONS - CALL THESE
# =============================================================================

def generate_voiceovers(output_folder: Optional[str] = None):
    """
    Generate voiceovers for all analyzed videos.

    Args:
        output_folder: Path to folder containing analyzed video directories.
                       Defaults to config.output_folder.
    """
    output_folder = output_folder or config.output_folder

    print(f"\n{'='*60}")
    print("🎙️ GENERATING VOICEOVERS FOR INTRO/OUTRO SCRIPTS")
    print(f"{'='*60}")

    # Validate API key
    if not voiceover_config.api_key:
        print("⚠️  Skipping voiceover generation — ELEVENLABS_API_KEY not set")
        print("   Set it: export ELEVENLABS_API_KEY='your-key-here'")
        return None

    try:
        generator = HindiVoiceoverGenerator(voiceover_config)
        generator.check_usage()
        results = generator.process_all_scripts(output_folder)

        # Summary
        print(f"\n{'─'*60}")
        print("📊 VOICEOVER SUMMARY")
        print(f"{'─'*60}")

        total_success = 0
        total_failed = 0

        for video, video_results in results.items():
            print(f"\n🎬 {video}:")
            for r in video_results:
                if r["success"]:
                    print(f"   ✅ {r['type']}: {os.path.basename(r['result'])}")
                    total_success += 1
                else:
                    print(f"   ❌ {r['type']}: {r['result']}")
                    total_failed += 1

        print(f"\n✅ Successful: {total_success} | ❌ Failed: {total_failed}")
        return results

    except Exception as e:
        print(f"❌ Voiceover generation error: {str(e)}")
        return None


def list_voices():
    """List all Hindi-compatible voices."""
    if voiceover_config.api_key == "YOUR_ELEVENLABS_API_KEY":
        print("❌ Set your API key first: voiceover_config.api_key = 'your-key'")
        return None

    generator = HindiVoiceoverGenerator(voiceover_config)
    return generator.list_hindi_compatible_voices()


def generate_custom(text: str, output_path: str, voice_id: Optional[str] = None):
    """
    Generate voiceover for custom Hindi text.

    Example:
        generate_custom(
            text="नमस्ते! यह एक टेस्ट है।",
            output_path="/content/test.mp3"
        )
    """
    if voiceover_config.api_key == "YOUR_ELEVENLABS_API_KEY":
        print("❌ Set your API key first!")
        return None

    generator = HindiVoiceoverGenerator(voiceover_config)
    return generator.generate_voiceover(text, output_path, voice_id)


def check_api_usage():
    """Check your ElevenLabs API usage and limits."""
    if voiceover_config.api_key == "YOUR_ELEVENLABS_API_KEY":
        print("❌ Set your API key first!")
        return None

    generator = HindiVoiceoverGenerator(voiceover_config)
    return generator.check_usage()


# =============================================================================
# QUICK START GUIDE
# =============================================================================

if __name__ == "__main__":
    main()
