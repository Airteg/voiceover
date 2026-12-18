# -*- coding: utf-8 -*-
r"""
voiceover.py — озвучування українських текстів через Google Cloud TTS (Chirp 3 HD).

Режим теки (без аргументів): у поточній теці мають бути prepared\ (документи) і mp3\ (створюється сама).
    Скрипт показує меню документів з prepared, озвучує обраний і кладе mp3\<назва>.mp3,
    файли глав — у mp3\<назва>\.
Режим файлу: voiceover.py книга.docx — результат поруч із файлом.

Потрібно: Python 3.9+ і ffmpeg у PATH. Сторонніх Python-пакетів не треба.
API-ключ: параметр --key, змінна середовища GOOGLE_TTS_API_KEY або файл .env поруч зі скриптом.

Приклади:
    voiceover                               (меню з теки prepared)
    python voiceover.py книга.docx
    python voiceover.py книга.md --voice Puck --rate 0.95
    python voiceover.py книга.txt --dry-run      (лише показати розбивку, без API)
"""

import argparse
import base64
import concurrent.futures as cf
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import wave
import zipfile
import xml.etree.ElementTree as ET

# ------------------------------------------------------------------ налаштування

VOICES = ["Puck", "Alnilam", "Aoede", "Laomedeia", "Zephyr", "Achernar", "Achird", "Algenib"]
DEFAULT_VOICE = "Zephyr"
LANG = "uk-UA"
SAMPLE_RATE = 24000
MAX_CHUNK_BYTES = 4500          # ліміт API — 5000 байт на запит, лишаємо запас
PAUSE_PARAGRAPH = 0.6           # с між абзацами
PAUSE_CHAPTER = 1.5             # с між главами
TARGET_LUFS = -16
MP3_BITRATE = "160k"           # максимум, який дозволяє MP3 при 24 кГц
MP3_HQ = ("44100", "192k")      # --mp3-44k: 44,1 кГц / 192 кбіт/с (якість та сама, файл більший)
RETRIES = 3
API_URL = "https://texttospeech.googleapis.com/v1/text:synthesize"

VOWELS = "аеєиіїоуюяАЕЄИІЇОУЮЯ"
PAUSE_RE = re.compile(r"\[\s*(?:pause|пауза)\s+(\d+(?:[.,]\d+)?)\s*(ms|мс|s|с)?\s*\]", re.I)

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
        sys.stdin.reconfigure(encoding="utf-8")
    except Exception:
        pass


def log(msg=""):
    print(msg, flush=True)


def die(msg):
    print("ПОМИЛКА: " + msg, file=sys.stderr, flush=True)
    sys.exit(1)


# ------------------------------------------------------------------ читання файлів
# Результат читання: список (kind, text), kind = "h" (заголовок) або "p" (абзац).

def read_text_file(path):
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


MD_CLEAN = [
    (re.compile(r"!\[[^\]]*\]\([^)]*\)"), ""),             # зображення
    (re.compile(r"\[([^\]]+)\]\([^)]*\)"), r"\1"),           # посилання -> текст
    (re.compile(r"`{1,3}([^`]*)`{1,3}"), r"\1"),             # код
    (re.compile(r"(\*\*|__)(.+?)\1"), r"\2"),                # жирний
    (re.compile(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])"), r"\1"),  # курсив *
    (re.compile(r"(?<![\w_])_(?!\s)(.+?)(?<!\s)_(?![\w_])"), r"\1"),    # курсив _
    (re.compile(r"<[^>]+>"), ""),                            # html-теги
]
MD_LINE_PREFIX = re.compile(r"^\s{0,3}(?:>\s?|[-*+]\s+|\d+[.)]\s+)")


def clean_md_inline(s):
    for rx, rep in MD_CLEAN:
        s = rx.sub(rep, s)
    return s


def parse_plain(text, markdown):
    """Розбір .txt/.md: '#' на початку рядка — заголовок, порожній рядок — межа абзацу."""
    items, buf = [], []

    def flush():
        if buf:
            para = " ".join(x.strip() for x in buf if x.strip())
            if para:
                items.append(("p", para))
            buf.clear()

    for line in text.splitlines():
        s = line.rstrip()
        if not s.strip():
            flush()
            continue
        m = re.match(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$", s)
        if m:
            flush()
            title = clean_md_inline(m.group(2)) if markdown else m.group(2)
            if title.strip():
                items.append(("h", title.strip()))
            continue
        if markdown:
            if re.match(r"^\s*(?:[-*_]\s*){3,}$", s) or s.strip().startswith("```"):
                flush()                      # горизонтальна лінія / межа коду
                continue
            s = clean_md_inline(MD_LINE_PREFIX.sub("", s))
        buf.append(s)
    flush()
    return items


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def parse_docx(path):
    """Розбір .docx без сторонніх бібліотек. Заголовки — стилі Heading/Заголовок або рівень структури."""
    with zipfile.ZipFile(path) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        styles = {}
        if "word/styles.xml" in z.namelist():
            st = ET.fromstring(z.read("word/styles.xml"))
            for s in st.iter(W + "style"):
                sid = s.get(W + "styleId")
                name_el = s.find(W + "name")
                name = (name_el.get(W + "val") if name_el is not None else "") or ""
                ppr = s.find(W + "pPr")
                outline = ppr is not None and ppr.find(W + "outlineLvl") is not None
                styles[sid] = (name.lower(), outline)

    def is_heading(p):
        ppr = p.find(W + "pPr")
        if ppr is None:
            return False
        if ppr.find(W + "outlineLvl") is not None:
            lvl = ppr.find(W + "outlineLvl").get(W + "val")
            return lvl is not None and lvl != "9"
        ps = ppr.find(W + "pStyle")
        if ps is None:
            return False
        sid = ps.get(W + "val") or ""
        name, outline = styles.get(sid, ("", False))
        key = (name + " " + sid).lower()
        if key.startswith("title") or "heading" in key or "заголовок" in key or key.strip() == "назва":
            return True
        return outline

    items = []
    body = doc.find(W + "body")
    for p in body.iter(W + "p"):
        parts = []
        for el in p.iter():
            if el.tag == W + "t" and el.text:
                parts.append(el.text)
            elif el.tag == W + "tab":
                parts.append(" ")
            elif el.tag in (W + "br", W + "cr"):
                parts.append(" ")
        text = re.sub(r"\s+", " ", "".join(parts)).strip()
        if not text:
            continue
        items.append(("h" if is_heading(p) else "p", text))
    return items


def load_items(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return parse_docx(path)
    if ext in (".md", ".markdown"):
        return parse_plain(read_text_file(path), markdown=True)
    if ext == ".txt":
        return parse_plain(read_text_file(path), markdown=False)
    die("підтримуються лише .txt, .md, .docx (отримано %s)" % ext)


# ------------------------------------------------------------------ глави, наголоси, шматки

def build_chapters(items):
    """Повертає список глав: {'title': str|None, 'paras': [str, ...]} (заголовок — перший абзац глави)."""
    chapters, cur = [], None
    for kind, text in items:
        if kind == "h":
            cur = {"title": text, "paras": [text]}
            chapters.append(cur)
        else:
            if cur is None:
                cur = {"title": None, "paras": []}
                chapters.append(cur)
            cur["paras"].append(text)
    return [c for c in chapters if c["paras"]]


def apply_stress(text, mode):
    """'+' перед голосною -> знак наголосу (U+0301) після неї, або просто прибрати '+'."""
    rx = re.compile(r"\+([%s])" % VOWELS)
    if mode == "acute":
        return rx.sub(lambda m: m.group(1) + "\u0301", text)
    return rx.sub(r"\1", text)


def blen(s):
    return len(s.encode("utf-8"))


def split_long(text, limit):
    """Ділить текст на шматки <= limit байт: спершу по реченнях, далі по комах, далі по пробілах."""
    if blen(text) <= limit:
        return [text]
    for rx in (r"(?<=[.!?…»\"])\s+", r"(?<=[,;:—])\s+", r"\s+"):
        pieces = [x for x in re.split(rx, text) if x]
        if len(pieces) > 1:
            break
    else:
        # без пробілів взагалі — ріжемо по символах
        out, cur = [], ""
        for ch in text:
            if blen(cur + ch) > limit:
                out.append(cur)
                cur = ""
            cur += ch
        return out + ([cur] if cur else [])
    out, cur = [], ""
    for piece in pieces:
        cand = (cur + " " + piece).strip()
        if blen(cand) <= limit:
            cur = cand
        else:
            if cur:
                out.append(cur)
            if blen(piece) > limit:
                sub = split_long(piece, limit)
                out.extend(sub[:-1])
                cur = sub[-1]
            else:
                cur = piece
    if cur:
        out.append(cur)
    return out


def paragraph_segments(para, stress_mode):
    """Абзац -> послідовність ('t', текст) і ('s', секунди тиші) з урахуванням [pause Ns]."""
    segs, pos = [], 0
    for m in PAUSE_RE.finditer(para):
        before = para[pos:m.start()].strip()
        if before:
            segs.append(("t", before))
        val = float(m.group(1).replace(",", "."))
        unit = (m.group(2) or "s").lower()
        if unit in ("ms", "мс"):
            val /= 1000.0
        segs.append(("s", min(val, 60.0)))
        pos = m.end()
    rest = para[pos:].strip()
    if rest:
        segs.append(("t", rest))
    out = []
    for kind, val in segs:
        if kind == "t":
            val = apply_stress(val, stress_mode)
            if not re.search(r"\w", val):
                continue                      # лише розділові знаки — API відхиляє
            for chunk in split_long(val, MAX_CHUNK_BYTES):
                out.append(("t", chunk))
        else:
            out.append(("s", val))
    return out


def chapter_plan(chapter, stress_mode):
    plan = []
    for i, para in enumerate(chapter["paras"]):
        if i > 0:
            plan.append(("s", PAUSE_PARAGRAPH))
        plan.extend(paragraph_segments(para, stress_mode))
    return plan


# ------------------------------------------------------------------ синтез

class ApiError(Exception):
    pass


def synthesize(text, voice_name, rate, key):
    body = {
        "input": {"text": text},
        "voice": {"languageCode": LANG, "name": voice_name},
        "audioConfig": {"audioEncoding": "LINEAR16", "sampleRateHertz": SAMPLE_RATE,
                        "speakingRate": rate},
    }
    req = urllib.request.Request(
        API_URL, data=json.dumps(body).encode("utf-8"), method="POST",
        headers={"Content-Type": "application/json; charset=utf-8", "X-Goog-Api-Key": key})
    last = None
    for attempt in range(1, RETRIES + 1):
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                data = json.loads(r.read().decode("utf-8"))
            return base64.b64decode(data["audioContent"])
        except urllib.error.HTTPError as e:
            detail = e.read().decode("utf-8", errors="replace")
            try:
                detail = json.loads(detail)["error"]["message"]
            except Exception:
                pass
            last = "HTTP %s: %s" % (e.code, detail)
            if e.code in (400, 401, 403, 404):
                raise ApiError(last)          # повтор не допоможе
        except Exception as e:                # мережа, таймаут
            last = str(e)
        if attempt < RETRIES:
            time.sleep(3 * attempt)
    raise ApiError("після %d спроб: %s" % (RETRIES, last))


def wav_to_pcm(data):
    """LINEAR16 від API приходить як WAV; повертає сирі 16-біт моно PCM 24 кГц."""
    if data[:4] == b"RIFF":
        with wave.open(io.BytesIO(data)) as w:
            if w.getframerate() != SAMPLE_RATE or w.getnchannels() != 1 or w.getsampwidth() != 2:
                raise ApiError("неочікуваний формат аудіо від API")
            return w.readframes(w.getnframes())
    return data


def silence(sec):
    return b"\x00\x00" * int(round(sec * SAMPLE_RATE))


class Synth:
    def __init__(self, voice_name, rate, key, cache_dir, workers):
        self.voice_name, self.rate, self.key = voice_name, rate, key
        self.cache_dir, self.workers = cache_dir, workers
        os.makedirs(cache_dir, exist_ok=True)

    def cache_path(self, text):
        h = hashlib.sha1(("%s|%s|%s" % (self.voice_name, self.rate, text)).encode("utf-8")).hexdigest()
        return os.path.join(self.cache_dir, h + ".pcm")

    def get_all(self, texts):
        """Озвучує всі унікальні шматки (з кешем); повертає кількість символів, відправлених у API."""
        todo, seen = [], set()
        for t in texts:
            p = self.cache_path(t)
            if p not in seen and not os.path.exists(p):
                todo.append(t)
                seen.add(p)
        cached = len(set(map(self.cache_path, texts))) - len(todo)
        log("Шматків: %d (з кешу: %d, озвучити: %d)" % (len(set(texts)), cached, len(todo)))
        sent, done, errors = 0, 0, []

        def job(t):
            pcm = wav_to_pcm(synthesize(t, self.voice_name, self.rate, self.key))
            tmp = self.cache_path(t) + ".tmp"
            with open(tmp, "wb") as f:
                f.write(pcm)
            os.replace(tmp, self.cache_path(t))
            return len(t)

        with cf.ThreadPoolExecutor(max_workers=self.workers) as ex:
            futs = {ex.submit(job, t): t for t in todo}
            for fut in cf.as_completed(futs):
                try:
                    sent += fut.result()
                    done += 1
                    log("  озвучено %d/%d" % (done, len(todo)))
                except cf.CancelledError:
                    continue
                except ApiError as e:
                    errors.append((futs[fut], str(e)))
                    if "HTTP 40" in str(e):    # ключ/голос/доступ — далі немає сенсу
                        for f in futs:
                            f.cancel()
        if errors:
            t, e = errors[0]
            die("не вдалося озвучити %d шматк(ів). Перша помилка: %s\n  Текст: %s...\n"
                "Уже озвучене збережено в кеші — повторний запуск продовжить з місця зупинки."
                % (len(errors), e, t[:120]))
        return sent

    def pcm(self, text):
        with open(self.cache_path(text), "rb") as f:
            return f.read()


# ------------------------------------------------------------------ ffmpeg

def find_ffmpeg():
    exe = shutil.which("ffmpeg")
    if not exe:
        die("не знайдено ffmpeg. Встановіть: winget install Gyan.FFmpeg  (і перезапустіть термінал)")
    return exe


def write_wav(path, pcm_iter):
    with wave.open(path, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(SAMPLE_RATE)
        for block in pcm_iter:
            w.writeframes(block)


def wav_to_mp3_normalized(ffmpeg, wav_path, mp3_path, title=None, artist=None, hq=False):
    """Двопрохідна нормалізація EBU R128 до -16 LUFS + кодування MP3 192k/24kHz."""
    base = "loudnorm=I=%d:TP=-1.5:LRA=11" % TARGET_LUFS
    r = subprocess.run([ffmpeg, "-hide_banner", "-nostats", "-i", wav_path,
                        "-af", base + ":print_format=json", "-f", "null", "-"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    filt = base
    m = re.search(r"\{[^{}]*\"input_i\"[^{}]*\}", r.stderr)
    if m:
        st = json.loads(m.group(0))
        if st.get("input_i") not in (None, "-inf") and st.get("input_tp") not in (None, "-inf"):
            filt = (base + ":measured_I={input_i}:measured_TP={input_tp}:measured_LRA={input_lra}"
                    ":measured_thresh={input_thresh}:offset={target_offset}:linear=true").format(**st)
    cmd = [ffmpeg, "-hide_banner", "-loglevel", "error", "-y", "-i", wav_path, "-af", filt,
           "-ar", MP3_HQ[0] if hq else str(SAMPLE_RATE), "-ac", "1", "-c:a", "libmp3lame",
           "-b:a", MP3_HQ[1] if hq else MP3_BITRATE]
    if title:
        cmd += ["-metadata", "title=" + title]
    if artist:
        cmd += ["-metadata", "artist=" + artist]
    cmd.append(mp3_path)
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        die("ffmpeg не зміг створити %s:\n%s" % (mp3_path, r.stderr))


def key_from_dotenv(dirs, name="GOOGLE_TTS_API_KEY"):
    """Шукає NAME=... у файлах .env у вказаних папках. Повертає (ключ, шлях) або (None, None)."""
    seen = set()
    for d in dirs:
        path = os.path.join(os.path.abspath(d), ".env")
        if path.lower() in seen or not os.path.isfile(path):
            continue
        seen.add(path.lower())
        for line in read_text_file(path).splitlines():
            line = line.strip()
            if line.lower().startswith("export "):
                line = line[7:].strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            if k.strip() != name:
                continue
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            else:
                v = v.split(" #", 1)[0].strip()
            if v:
                return v, path
    return None, None


def safe_name(s, maxlen=60):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s).strip().rstrip(".")
    s = re.sub(r"\s+", " ", s)
    return (s[:maxlen].rstrip() or "глава")


# ------------------------------------------------------------------ головне

SUPPORTED_EXT = (".txt", ".md", ".markdown", ".docx")


def get_key(a, extra_dirs):
    """Пріоритет: --key, змінна середовища, .env (поточна папка, додаткові папки, папка скрипта)."""
    key = (a.key or "").strip() or os.environ.get("GOOGLE_TTS_API_KEY", "").strip()
    if not key:
        key, env_path = key_from_dotenv([os.getcwd()] + list(extra_dirs) +
                                        [os.path.dirname(os.path.abspath(__file__))])
        if key:
            log("Ключ:    з %s" % env_path)
    if not key:
        die("немає API-ключа. Задайте --key, змінну GOOGLE_TTS_API_KEY "
            "або рядок GOOGLE_TTS_API_KEY=... у файлі .env (у поточній теці або поруч зі скриптом)")
    return key


def full_voice(v):
    v = v.strip()
    if v.lower().startswith("uk-ua-"):
        return v
    match = [x for x in VOICES if x.lower() == v.lower()]
    return "uk-UA-Chirp3-HD-" + (match[0] if match else v[:1].upper() + v[1:])


def process_file(src, out_dir, chapters_dir, cache_dir, voice, a, ctx):
    stem = os.path.splitext(os.path.basename(src))[0]
    chapters = build_chapters(load_items(src))
    if not chapters:
        log("ПРОПУЩЕНО: у файлі немає тексту — %s" % src)
        return
    plans = [chapter_plan(c, a.stress) for c in chapters]
    texts = [v for plan in plans for k, v in plan if k == "t"]
    total_chars = sum(len(t) for t in texts)
    with_titles = sum(1 for c in chapters if c["title"])

    log("\nФайл:    %s" % src)
    log("Голос:   %s, швидкість %.2f" % (voice, a.rate))
    log("Глав:    %d (з заголовками: %d), шматків: %d, символів: %d"
        % (len(chapters), with_titles, len(texts), total_chars))

    if a.dry_run:
        for i, (c, plan) in enumerate(zip(chapters, plans), 1):
            log("\n=== Глава %d: %s" % (i, c["title"] or "(без заголовка)"))
            for k, v in plan:
                if k == "s":
                    log("   [тиша %.2f с]" % v)
                else:
                    log("   [%d байт] %s%s" % (blen(v), v[:90], "…" if len(v) > 90 else ""))
        return

    if "key" not in ctx:
        ctx["key"] = get_key(a, [os.path.dirname(src)])
        ctx["ffmpeg"] = find_ffmpeg()
    key, ffmpeg = ctx["key"], ctx["ffmpeg"]
    os.makedirs(out_dir, exist_ok=True)

    synth = Synth(voice, a.rate, key, cache_dir, max(1, a.workers))
    t0 = time.time()
    sent = synth.get_all(texts)
    log("Відправлено в API: %d символів за %.0f с" % (sent, time.time() - t0))

    def plan_pcm(plan):
        for k, v in plan:
            yield silence(v) if k == "s" else synth.pcm(v)

    tmp = tempfile.mkdtemp(prefix="voiceover_")
    try:
        # окремі файли глав
        split = with_titles > 0 and len(chapters) > 1 and not a.no_chapters
        if split:
            os.makedirs(chapters_dir, exist_ok=True)
            width = max(2, len(str(len(chapters))))
            for i, (c, plan) in enumerate(zip(chapters, plans), 1):
                title = c["title"] or "Вступ"
                name = "%s - %0*d - %s.mp3" % (stem, width, i, safe_name(title))
                wav = os.path.join(tmp, "ch%d.wav" % i)
                write_wav(wav, plan_pcm(plan))
                wav_to_mp3_normalized(ffmpeg, wav, os.path.join(chapters_dir, name),
                                      title=title, artist=voice, hq=a.mp3_44k)
                os.remove(wav)
                log("  глава %d/%d -> %s" % (i, len(chapters), os.path.join(chapters_dir, name)))

        # загальний файл
        def all_pcm():
            for i, plan in enumerate(plans):
                if i > 0:
                    yield silence(PAUSE_CHAPTER)
                yield from plan_pcm(plan)
        wav = os.path.join(tmp, "all.wav")
        write_wav(wav, all_pcm())
        full = os.path.join(out_dir, stem + ".mp3")
        wav_to_mp3_normalized(ffmpeg, wav, full, title=stem, artist=voice, hq=a.mp3_44k)
        log("Готово: %s" % full)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def ask(prompt):
    try:
        return input(prompt).strip()
    except EOFError:
        return ""


def parse_selection(ans, n):
    """'3' | '1,3' | '1 3' | '2-4' | '*' -> список індексів (0-based) або None, якщо введено щось не те."""
    if ans in ("*", "всі", "все", "all"):
        return list(range(n))
    out = []
    for part in re.split(r"[,\s]+", ans):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            return None
        lo, hi = int(m.group(1)), int(m.group(2) or m.group(1))
        if not (1 <= lo <= hi <= n):
            return None
        out.extend(x - 1 for x in range(lo, hi + 1) if x - 1 not in out)
    return out or None


def folder_mode(a, voice_arg):
    root = os.getcwd()
    prepared = os.path.join(root, "prepared")
    mp3_dir = os.path.join(root, "mp3")
    if not os.path.isdir(prepared):
        die("немає джерела: у теці %s не знайдено підтеку prepared\n"
            "Відкрийте термінал у теці, де є prepared, або створіть її й покладіть туди документи." % root)
    if not os.path.isdir(mp3_dir):
        os.makedirs(mp3_dir)
        log("Створено теку %s" % mp3_dir)

    files = sorted((f for f in os.listdir(prepared)
                    if os.path.isfile(os.path.join(prepared, f))
                    and os.path.splitext(f)[1].lower() in SUPPORTED_EXT
                    and not f.startswith("~$")),            # тимчасові файли Word
                   key=lambda f: f.lower())
    if not files:
        die("у теці prepared немає документів .txt, .md або .docx")

    log("\nДокументи в prepared:")
    width = len(str(len(files)))
    for i, f in enumerate(files, 1):
        stem = os.path.splitext(f)[0]
        mark = "  [mp3 вже є]" if os.path.exists(os.path.join(mp3_dir, stem + ".mp3")) else ""
        log("  %*d. %s%s" % (width, i, f, mark))
    log("")
    while True:
        ans = ask("Номер документа (кілька: 1,3 або 2-4; * — усі; Enter — вихід): ")
        if not ans:
            log("Вихід.")
            return
        sel = parse_selection(ans.lower(), len(files))
        if sel is not None:
            break
        log("Не зрозумів. Введіть номер від 1 до %d." % len(files))

    if voice_arg:
        voice = full_voice(voice_arg)
    elif a.dry_run:
        voice = full_voice(DEFAULT_VOICE)
    else:
        log("\nГолоси:")
        for i, v in enumerate(VOICES, 1):
            log("  %d. %s%s" % (i, v, "  (типовий)" if v == DEFAULT_VOICE else ""))
        voice = full_voice(DEFAULT_VOICE)
        while True:
            ans = ask("Голос (номер або назва; Enter — %s): " % DEFAULT_VOICE)
            if not ans:
                break
            if ans.isdigit() and 1 <= int(ans) <= len(VOICES):
                voice = full_voice(VOICES[int(ans) - 1])
                break
            if ans.lower() in (v.lower() for v in VOICES):
                voice = full_voice(ans)
                break
            log("Немає такого голосу.")

    ctx = {}
    for idx in sel:
        src = os.path.join(prepared, files[idx])
        stem = os.path.splitext(files[idx])[0]
        process_file(src, mp3_dir, os.path.join(mp3_dir, stem), os.path.join(root, ".voiceover_cache", stem),
                     voice, a, ctx)
    if not a.dry_run:
        log("\nКеш озвучених шматків: %s (можна видалити, коли результат влаштовує)"
            % os.path.join(root, ".voiceover_cache"))


def main():
    ap = argparse.ArgumentParser(
        description="Озвучування .txt/.md/.docx голосом Google Chirp 3 HD (uk-UA). "
                    "Без файлу: меню документів з підтеки prepared поточної теки, результат — у підтеку mp3.")
    ap.add_argument("input", nargs="?", default=None,
                    help="файл .txt, .md або .docx (якщо не вказано — меню з теки prepared)")
    ap.add_argument("--voice", default=None,
                    help="голос: %s (типово %s) або повна назва uk-UA-Chirp3-HD-..."
                         % (", ".join(VOICES), DEFAULT_VOICE))
    ap.add_argument("--rate", type=float, default=1.0, help="швидкість 0.25–2.0 (типово 1.0)")
    ap.add_argument("--key", default=None, help="API-ключ (інакше змінна GOOGLE_TTS_API_KEY або файл .env)")
    ap.add_argument("--out", default=None, help="лише для режиму з файлом: тека для результату")
    ap.add_argument("--stress", choices=["acute", "strip"], default="acute",
                    help="'+' перед голосною: acute — знак наголосу (типово), strip — просто прибрати")
    ap.add_argument("--workers", type=int, default=4, help="паралельних запитів до API (типово 4)")
    ap.add_argument("--mp3-44k", action="store_true",
                    help="MP3 44,1 кГц / 192 кбіт/с замість 24 кГц / 160 кбіт/с")
    ap.add_argument("--no-chapters", action="store_true", help="не робити окремі файли глав")
    ap.add_argument("--dry-run", action="store_true", help="лише показати розбивку, без API і без аудіо")
    a = ap.parse_args()

    if not 0.25 <= a.rate <= 2.0:
        die("--rate має бути від 0.25 до 2.0")

    if a.input is None:
        folder_mode(a, a.voice)
        return

    src = os.path.abspath(a.input)
    if not os.path.isfile(src):
        die("файл не знайдено: " + src)
    stem = os.path.splitext(os.path.basename(src))[0]
    out_dir = os.path.abspath(a.out) if a.out else os.path.dirname(src)
    cache_dir = os.path.join(out_dir, stem + "_cache")
    process_file(src, out_dir, out_dir, cache_dir, full_voice(a.voice or DEFAULT_VOICE), a, {})
    if not a.dry_run:
        log("Кеш озвучених шматків: %s (можна видалити, коли результат влаштовує)" % cache_dir)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        die("перервано користувачем. Озвучене збережено в кеші.")
