# VoiceOver

Turn Ukrainian texts (10–30k+ characters) into MP3 audiobooks with **Google Cloud Text-to-Speech, Chirp 3 HD voices**.

A single Python script (standard library only) plus `ffmpeg`. Built for Windows 11; the script itself also runs on macOS/Linux.

[Українська версія](README.uk.md)

## Features

- Input: `.txt`, `.md`, `.docx`
- Splits long texts into API-sized chunks (≤ 4500 bytes) on sentence boundaries and synthesizes them in parallel
- Chapters from headings (`#` in Markdown/text, Heading styles in Word): one full MP3 plus one MP3 per chapter
- Pauses between paragraphs and chapters, plus manual pauses in the text
- Stress marks: `+` before a vowel (`зам+ок`)
- Loudness normalized to −16 LUFS
- Cache of synthesized chunks: an interrupted run resumes without spending your quota again
- Reports how many characters were sent to the API (Chirp 3 HD includes 1M free characters per month)

## Requirements

- Python 3.9+
- ffmpeg in `PATH`
- A Google Cloud project with the **Cloud Text-to-Speech API** enabled, billing linked, and an API key

On Windows:

```powershell
winget install Python.Python.3.12
winget install Gyan.FFmpeg
```

### Google Cloud setup

1. Create a project in the [Google Cloud Console](https://console.cloud.google.com/).
2. Link a billing account (required even for the free tier).
3. Enable **Cloud Text-to-Speech API**.
4. Create an API key (APIs & Services → Credentials) and restrict it to the Text-to-Speech API.

## Installation (Windows)

1. Put `voiceover.py`, `voiceover.cmd`, `install.cmd`, `install.ps1` in one folder.
2. Create a `.env` file in the same folder:
   ```
   GOOGLE_TTS_API_KEY=your_key_here
   ```
   **Never commit `.env`.** It is listed in `.gitignore`.
3. Double-click `install.cmd`. It copies the files (including `.env`) to `%LOCALAPPDATA%\VoiceOver` and adds that folder to your user `PATH`.
4. Close and reopen the terminal.

Now the `voiceover` command works from any folder. To update, replace the files and run `install.cmd` again.

### Where the key is read from

In this order: `--key` option → `GOOGLE_TTS_API_KEY` environment variable → `.env` file (current folder, the document's folder, then the script's folder). The script prints which `.env` it used.

## Usage

Working folder layout:

```
My folder\
  prepared\   ← source documents .txt / .md / .docx (required)
  mp3\        ← output (created automatically)
```

Open a terminal in `My folder` and run:

```
voiceover
```

The script lists the documents in `prepared\` (`[mp3 вже є]` marks ones already voiced). Then:

1. Enter a document number. Several (`1,3` or `2-4`) or all (`*`) are allowed; Enter exits.
2. Choose a voice by number or name; Enter means Zephyr.

Output:

- `mp3\book.mp3` — the whole text
- `mp3\book\book - 01 - Chapter title.mp3`, … — chapters, if the document has headings
- `.voiceover_cache\` — synthesized chunks; safe to delete once you are happy with the result

You can also pass a file directly: `voiceover "D:\Books\book.docx"`. The result is written next to the file.

## Options

| Option | Description |
|---|---|
| `--voice` | Voice: Puck, Alnilam, Aoede, Laomedeia, **Zephyr** (default), Achernar, Achird, Algenib |
| `--rate` | Speaking rate 0.25–2.0, default 1.0 |
| `--key` | API key (overrides env var and `.env`) |
| `--out` | Output folder (only with an explicit file) |
| `--mp3-44k` | MP3 44.1 kHz / 192 kbps instead of 24 kHz / 160 kbps |
| `--no-chapters` | Only the full file, no per-chapter files |
| `--stress strip` | Remove `+` instead of converting it to a stress mark |
| `--workers` | Parallel API requests, default 4 |
| `--dry-run` | Show chapter/chunk split only; no API calls, no audio |

Example: `voiceover --rate 0.95 --voice Puck`

## Text markup

- **Chapters:** a line starting with `#` in `.md`/`.txt`; Heading 1/2/… styles in `.docx`. The heading is read aloud.
- **Paragraphs:** blank line between them (each Word paragraph in `.docx`). 0.6 s pause.
- **Between chapters:** 1.5 s pause in the full file.
- **Manual pause:** `[pause 2s]`, `[pause 500ms]`, `[пауза 1,5с]`.
- **Stress:** `+` before the vowel: `зам+ок`, `з+амок`.

## Troubleshooting

- `API key not valid` — check the key. An old `GOOGLE_TTS_API_KEY` environment variable takes priority over `.env`; remove it with `[Environment]::SetEnvironmentVariable("GOOGLE_TTS_API_KEY", $null, "User")` and restart the terminal.
- No API key found — make sure the file is named `.env`, not `.env.txt` (enable "File name extensions" in Explorer).
- `HTTP 403 … billing` — billing is not linked to the Google Cloud project.
- ffmpeg not found / `voiceover` not recognized — restart the terminal after installing.
- Wrong Python or Microsoft Store opens — turn off the "App execution aliases" for python in Windows Settings.

## Cost

Chirp 3 HD voices: 1 million characters per month free, then billed per Google Cloud pricing. Check usage in Billing → Reports.

## Note

The program's interface messages are in Ukrainian.
