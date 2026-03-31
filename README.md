# Hindi Video Module Analyzer

An AI-powered pipeline for analyzing Hindi educational videos. Automatically detects modules/sections, generates visual cues for video editing, creates intro/outro scripts, and produces voiceovers using TTS.

## Features

- **Automatic Module Detection**: Identifies logical sections/modules in educational videos using Gemini AI
- **Visual Cue Generation**: Creates timestamped visual cues with bullet points for video editors
- **Reference Material Grounding**: Maps video content to PDF/PPTX syllabus materials
- **Script Generation**: Auto-generates Hindi intro/outro scripts for each module
- **Voiceover Creation**: Produces natural Hindi voiceovers using ElevenLabs TTS
- **Speaker Gender Detection**: Auto-detects speaker gender from Hindi verb conjugations
- **Google Drive Integration**: Watch folders via rclone for batch processing

## Pipeline Overview

```
Video → Audio Extraction → Deepgram Transcription → Gemini Module Analysis
                                                              ↓
Voiceovers ← ElevenLabs TTS ← Script Generation ← Visual Cue Generation
```

## Installation

### Prerequisites

- Python 3.10+
- FFmpeg
- rclone (for Google Drive mode)

### Install Dependencies

```bash
pip install -r requirements.txt
```

## Configuration

Set environment variables or create a `.env` file:

```bash
GEMINI_API_KEY=your_gemini_api_key
DEEPGRAM_API_KEY=your_deepgram_api_key
ELEVENLABS_API_KEY=your_elevenlabs_api_key  # Optional, for voiceovers
```

Or modify the `Config` dataclass in `analyzer.py`:

```python
@dataclass
class Config:
    gemini_api_key: str = "your_key_here"
    deepgram_api_key: str = "your_key_here"
    input_folder: str = "./videos"
    output_folder: str = "./output"
    reference_folder: str = "./reference"  # PDF/PPTX syllabus files
```

## Usage

### Local Mode

Process videos in a local directory:

```bash
python analyzer.py
```

With reference material (PDF/PPTX):

```bash
python analyzer.py --reference /path/to/syllabus.pdf
```

### Google Drive Mode

Watch a Google Drive folder for new videos:

```bash
python analyzer.py --drive-mode
```

Process once and exit:

```bash
python analyzer.py --drive-once
```

### CLI Options

```
--drive-mode       Enable Google Drive watcher mode
--drive-once       Process Drive folders once and exit
--reference PATH   Path to reference material (PDF/PPTX file or folder)
--skip-voiceover   Skip voiceover generation
```

## Output Files

For each processed video, the pipeline generates:

| File | Description |
|------|-------------|
| `course_name.txt` | Extracted course name/title |
| `course_structure.json` | Complete course structure with modules |
| `visual_cues.xlsx` | Editor's cut list (timestamps, context, bullet points) |
| `visual_cues.json` | Detailed visual cue data (all fields) |
| `intro_script.txt` | Hindi introduction script |
| `outro_script.txt` | Hindi conclusion script |
| `module_intros/` | Module intro scripts (40-45 words each) |
| `intro_voiceover.mp3` | Hindi intro voiceover (if ElevenLabs key set) |
| `outro_voiceover.mp3` | Hindi outro voiceover (if ElevenLabs key set) |
| `full_transcript.txt` | Complete timestamped transcript |
| `reference_mapping.txt` | Syllabus mapping (if reference provided) |
| `analysis_summary.txt` | Executive summary report |

## Visual Cue Structure

Each visual cue contains:

```json
{
  "timestamp": "00:05:30",
  "end_timestamp": "00:05:55",
  "spoken_context": "Exact transcript quote",
  "visual_requirement": "Description of needed visual",
  "bullet_points": ["बुलेट पॉइंट 1", "बुलेट पॉइंट 2"],
  "insert_type": "image/chart/diagram/text_overlay/animation",
  "priority": "critical/high/medium/low",
  "search_keywords": ["keyword1", "keyword2"],
  "layout_hint": "sme_bottom_right/fullscreen_graphic",
  "transition_in": "crossfade/fade/cut",
  "transition_out": "fade/cut"
}
```

## Module Detection Logic

The analyzer follows these rules:

1. **Skip intro/conclusion** - Self-introduction and closing segments are not separate modules
2. **Duration constraints** - Modules are 3-8 minutes (preferred: 5-6 min)
3. **Natural boundaries** - Detects transitions via phrases like "अब हम देखेंगे...", "अगला विषय है..."
4. **Reference grounding** - Maps content to syllabus ToC when reference material is provided

## Hinglish Language Rules

The system enforces strict Hinglish formatting:

- Hindi words → Devanagari script (नहीं, not "nahi")
- English/technical terms → Latin script (SHG, VPRP, Portal, Training)
- Correct: "स्वयं सहायता समूह (SHG) क्या है?"
- Wrong: "Swayam Sahayata Samuh (SHG) Kya Hai?"

## Speaker Gender Detection

The voiceover system auto-detects speaker gender from Hindi verb conjugations:

- Masculine markers: था, गया, करता, रहा, etc.
- Feminine markers: थी, गई, करती, रही, etc.

Based on detection, it selects appropriate ElevenLabs voices:
- Male: Rudra (`tTZ0TVc9Q1bbWngiduLK`)
- Female: Riya Rao (`mActWQg9kibLro6Z2ouY`)

## Google Drive Setup

1. Install and configure rclone:
   ```bash
   rclone config
   ```

2. Create folder structure on Drive:
   ```
   {remote}:/
   ├── Module_division/
   │   └── <job_folder>/
   │       ├── video.mp4
   │       └── syllabus.pdf  # Optional
   └── Module_division_Done/
       └── <job_folder>/     # Moved after completion
   ```

3. Set remote in config:
   ```python
   drive_remote: str = "drive"
   drive_base_path: str = ""  # Optional subfolder
   ```

## API Keys Required

| Service | Purpose | Get Key |
|---------|---------|---------|
| Google Gemini | Module analysis, script generation | https://aistudio.google.com/ |
| Deepgram | Speech-to-text transcription | https://console.deepgram.com/ |
| ElevenLabs | Voiceover generation (optional) | https://elevenlabs.io/ |

## Performance Tips

1. **Transcription caching**: Transcripts are cached - re-running skips audio extraction
2. **Parallel processing**: Visual cues and scripts are generated concurrently
3. **Gemini rate limiting**: Built-in semaphore (5 concurrent) with exponential backoff
4. **GPU acceleration**: FFmpeg NVENC for faster audio extraction

## Troubleshooting

### "rclone is not installed"
```bash
# Fedora
sudo dnf install rclone

# Ubuntu/Debian
sudo apt install rclone

# macOS
brew install rclone
```

### "ffmpeg not found"
```bash
# Fedora
sudo dnf install ffmpeg

# Ubuntu/Debian
sudo apt install ffmpeg

# macOS
brew install ffmpeg
```

### "Gemini API error 429"
Rate limited - the system auto-retries with exponential backoff. Wait or upgrade your API tier.

### Transcription quality issues
- Ensure audio is clear with minimal background noise
- Try different Deepgram models: `nova-3` (default), `nova-2`, `enhanced`
- Check language setting: `language: "hi"` for Hindi

## Example Output

```
╔════════════════════════════════════════════════════════════════════╗
║     HINDI EDUCATIONAL VIDEO ANALYZER v8.0                          ║
╚════════════════════════════════════════════════════════════════════╝

🎬 PROCESSING: transformer_basics.mp4
══════════════════════════════════════════════════════════════════════

📚 Reference material: transformer_syllabus.pdf
🎵 Extracting audio: transformer_basics.mp4
✅ Audio extracted: 00:45:32 (2732.0s)
🎤 Transcribing with Deepgram...
✅ Transcribed: 184 segments
📊 Analyzing modules (comprehensive mode)...
✅ Identified 6 comprehensive modules
🎨 Identifying visual cues (parallel per-module mode)...
✅ Identified 87 visual cues across 8 sections (parallel)
✍️ Generating intro script...
✍️ Generating outro script...
✅ All outputs saved to: output/transformer_basics/

📊 PROCESSING COMPLETE
══════════════════════════════════════════════════════════════════════
✅ Successful: 1
  • transformer_basics | 00:45:32 | 6 modules | 87 cues | Ref: transformer_syllabus.pdf
```

## License

MIT License

## Contributing

Contributions welcome! Areas for improvement:
- Additional language support
- Alternative transcription services
- Enhanced visual cue detection
- Better reference material parsing
