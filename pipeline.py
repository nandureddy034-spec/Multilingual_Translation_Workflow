import os
import re
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed

from openpyxl import Workbook, load_workbook
from faster_whisper import WhisperModel
from sarvamai import SarvamAI
from saaras_stt import transcribe as saaras_transcribe
from sarvamai.play import save

# ============================================================
#                       CONSTANTS
# ============================================================

SENTENCE_SPLIT_REGEX = re.compile(r"(?<=[.!?])\s+")
ENV_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")


def load_env_value(name):
    """Read a single value from the local .env file without extra packages."""

    if not os.path.isfile(ENV_FILE):
        return None

    with open(ENV_FILE, encoding="utf-8") as env_file:
        for line in env_file:
            line = line.strip()

            if not line or line.startswith("#") or "=" not in line:
                continue

            key, value = line.split("=", 1)

            if key.strip() == name:
                return value.strip().strip('"').strip("'") or None

    return None


def get_whisper_model():

    print("\nWhisper Model")
    print("1. Small")
    print("2. Medium")

    choice = ask_choice("\nEnter choice : ", {"1", "2"})

    models = {
        "1": "small",
        "2": "medium",
    }

    return models[choice]


def get_stt_engine():

    print("\nSpeech To Text Engine")
    print("1. Whisper")
    print("2. Saaras v4")

    choice = ask_choice("\nEnter choice : ", {"1", "2"})

    if choice == "1":
        return "whisper"

    return "saaras"


MASTER_EXCEL = "Master_Transcript.xlsx"

MASTER_HEADERS = ["File Name", "Source Transcript"]

AUDIO_EXTENSIONS = (".wav", ".mp3", ".flac", ".aac", ".m4a", ".ogg")

# Caches the chosen sheet name per file path, so the user is only asked once
# per file even though the pipeline reopens the same workbook in several
# places (translate_language, get_tts_text_map_for_preview, generate_audio...).
_SHEET_CACHE = {}


def get_sheet(wb, path):
    """
    Returns the worksheet the pipeline should read/write.

    If the workbook has only one sheet, that sheet is used automatically.
    If it has multiple sheets, the user is shown the sheet names and asked
    to pick one (only the first time for a given file path — the choice is
    then cached and reused for later opens of the same file).
    """

    if path in _SHEET_CACHE:
        return wb[_SHEET_CACHE[path]]

    sheet_names = wb.sheetnames

    if len(sheet_names) == 1:
        _SHEET_CACHE[path] = sheet_names[0]
        return wb[sheet_names[0]]

    print(f"\nMultiple sheets found in {os.path.basename(path)}:")

    for index, name in enumerate(sheet_names, 1):
        print(f"{index}. {name}")

    choice = ask_choice(
        "Select sheet : ", {str(i) for i in range(1, len(sheet_names) + 1)}
    )

    chosen = sheet_names[int(choice) - 1]

    _SHEET_CACHE[path] = chosen

    return wb[chosen]


LANGUAGES = {
    "0": {"name": "English", "code": "en-IN", "prefix": "en"},
    "1": {"name": "Hindi", "code": "hi-IN", "prefix": "hi"},
    "2": {"name": "Telugu", "code": "te-IN", "prefix": "te"},
    "3": {"name": "Marathi", "code": "mr-IN", "prefix": "mr"},
    "4": {"name": "Punjabi", "code": "pa-IN", "prefix": "pa"},
    "5": {"name": "Tamil", "code": "ta-IN", "prefix": "ta"},
    "6": {"name": "Bengali", "code": "bn-IN", "prefix": "bn"},
    "7": {"name": "Kannada", "code": "kn-IN", "prefix": "kn"},
    "8": {"name": "Gujarati", "code": "gu-IN", "prefix": "gu"},
}

TRANSLATION_MODES = {
    "1": {"name": "Formal", "value": "formal"},
    "2": {"name": "Classic Colloquial", "value": "classic-colloquial"},
    "3": {"name": "Modern Colloquial", "value": "modern-colloquial"},
    "4": {"name": "Code Mixed", "value": "code-mixed"},
}

# ============================================================
#                     INPUT HELPERS
# ============================================================


def ask_non_empty(message):

    while True:

        value = input(message).strip()

        if value:
            return value

        print("Cannot be empty.")


def ask_choice(message, choices):

    while True:

        value = input(message).strip()

        if value in choices:
            return value

        print("Invalid choice.")


def get_pace():
    while True:
        try:
            value = input("Pace (Default 1.0): ").strip()
            if value == "":
                return 1.0
            value = float(value)
            if 0.5 <= value <= 2.0:
                return value
        except ValueError:
            pass
        print("Enter a value between 0.5 and 2.0.")


# ============================================================
#                     USER INPUT
# ============================================================


def get_api_key():

    api_key = os.environ.get("SARVAM_API_KEY") or load_env_value("SARVAM_API_KEY")

    if api_key:
        print("\nUsing Sarvam API key from .env.")
        return api_key

    return ask_non_empty("\nSarvam API Key : ")


def get_input_type():

    print("\nInput Type")
    print("1. Audio")
    print("2. Transcript")

    choice = ask_choice("\nEnter choice : ", {"1", "2"})

    return "audio" if choice == "1" else "transcript"


def get_project_folder():

    while True:

        folder = input("\nProject Folder : ").strip().strip('"')

        if os.path.isdir(folder):
            return os.path.abspath(folder)

        print("Folder not found.")


def get_transcript_excel():

    while True:

        excel = input("\nTranscript Excel Path : ").strip().strip('"')

        if not os.path.isfile(excel):
            print("File not found.")
            continue

        if not excel.lower().endswith(".xlsx"):
            print("Please select an .xlsx file.")
            continue

        return os.path.abspath(excel)


def get_translation_mode():

    print("\nTranslation Style\n")

    for key, value in TRANSLATION_MODES.items():
        print(f"{key}. {value['name']}")

    choice = ask_choice("\nEnter choice : ", TRANSLATION_MODES.keys())

    return TRANSLATION_MODES[choice]["value"]


def get_transcript_language():

    print("\nTranscript Language\n")

    for key, value in LANGUAGES.items():
        print(f"{key}. {value['name']}")

    choice = ask_choice("\nEnter choice : ", LANGUAGES.keys())

    return LANGUAGES[choice]["code"]


def get_target_languages():

    print("\nTarget Languages\n")

    for key, value in LANGUAGES.items():

        print(f"{key}. {value['name']}")

    while True:

        raw = input("\nEnter comma separated values : ").replace(" ", "")

        ids = raw.split(",")

        if len(ids) != len(set(ids)):
            print("Duplicate languages selected.")
            continue

        if all(i in LANGUAGES for i in ids):
            return ids

        print("Invalid selection.")


def get_audio_format():

    print("\nOutput Audio Format")

    print("1. OGG (Recommended for Unity)")
    print("2. MP3")
    print("3. WAV")

    choice = ask_choice("\nEnter choice : ", {"1", "2", "3"})

    formats = {"1": "ogg", "2": "mp3", "3": "wav"}

    return formats[choice]


def configure_languages(language_ids, transcript_excel=None, input_type="audio"):

    jobs = []
    cached_headers = None

    if input_type == "transcript" and transcript_excel:
        source_wb = load_workbook(transcript_excel, read_only=True)
        source_ws = get_sheet(source_wb, transcript_excel)
        cached_headers = validate_file_name_header(source_ws)
        source_wb.close()

    for language_id in language_ids:

        lang = LANGUAGES[language_id]

        print(f"\n========== {lang['name']} ==========")

        mode = ask_choice("Mode (T / A / TA) : ", {"T", "A", "TA"}).upper()

        if input_type == "transcript":

            file_column = select_column(cached_headers, "File Name Column")

            text_column = select_column(cached_headers, "Input Text Column")

        else:

            file_column = "File Name"
            text_column = "Source Transcript"

        speaker = None

        if mode in ("A", "TA"):

            speaker = ask_non_empty("Speaker : ").lower()
            pace = get_pace()

        else:
            pace = 1.0

        jobs.append(
            {
                "name": lang["name"],
                "code": lang["code"],
                "prefix": lang["prefix"],
                "mode": mode,
                "file_column": file_column,
                "text_column": text_column,
                "speaker": speaker,
                "pace": pace,
            }
        )

    return jobs


# ============================================================
#                  PROJECT HELPERS
# ============================================================


def master_excel(project):

    return os.path.join(project, MASTER_EXCEL)


def language_folder(project, job):

    return os.path.join(project, job["name"])


def get_working_excel(project, transcript_excel, input_type):

    if input_type == "audio":
        return master_excel(project)

    return transcript_excel


def audio_folder(project, job):

    return os.path.join(language_folder(project, job), "Audio")


def preview_folder(project, job):

    return os.path.join(audio_folder(project, job), "Preview")


def project_exists(project):

    return os.path.exists(master_excel(project))


def get_project_mode(project):

    if not project_exists(project):
        return "fresh"

    print("\nExisting Project Found")
    print("1. Resume")
    print("2. Start Fresh")

    choice = ask_choice("\nEnter choice : ", {"1", "2"})

    if choice == "1":
        return "resume"

    if os.path.exists(master_excel(project)):
        os.remove(master_excel(project))

    for lang in LANGUAGES.values():

        folder = os.path.join(project, lang["name"])

        if os.path.exists(folder):
            shutil.rmtree(folder)

    return "fresh"


def create_output_structure(project, jobs, working_excel):

    for job in jobs:

        folder = language_folder(project, job)

        os.makedirs(folder, exist_ok=True)

        if job["mode"] in ("A", "TA"):

            os.makedirs(audio_folder(project, job), exist_ok=True)

            os.makedirs(preview_folder(project, job), exist_ok=True)

        job["folder"] = folder
        job["excel"] = working_excel
        job["audio_folder"] = audio_folder(project, job)
        job["preview_folder"] = preview_folder(project, job)


# ============================================================
#                     VALIDATION
# ============================================================


def validate_audio_project(project):

    files = [f for f in os.listdir(project) if f.lower().endswith(AUDIO_EXTENSIONS)]

    if not files:

        raise Exception("No audio files found in project folder.")


def validate_headers(ws, required):

    headers = get_worksheet_headers(ws)

    for item in required:

        if item not in headers:

            raise Exception(f"Missing header : {item}")

    return headers


def get_worksheet_headers(ws):

    headers = {}

    for col in range(1, ws.max_column + 1):

        value = ws.cell(row=1, column=col).value

        if value:
            headers[str(value).strip()] = col

    return headers


def validate_file_name_header(ws):

    headers = get_worksheet_headers(ws)

    if "File Name" not in headers:

        raise Exception("Missing header : File Name")

    return headers


def select_column(headers, title):

    options = list(headers.keys())

    if title == "Input Text Column":
        options = [x for x in options if x != "File Name"]

    indexed = {}

    print(f"\n{title}\n")

    for index, name in enumerate(options, 1):
        print(f"{index}. {name}")
        indexed[str(index)] = name

    choice = ask_choice("\nEnter choice : ", indexed.keys())

    return indexed[choice]


def get_tts_column_name(job):

    if job["mode"] == "A":
        return job["text_column"]

    return job["name"]


# ============================================================
#                 WHISPER / SARVAM
# ============================================================


def load_whisper(model_name):

    print(f"\nLoading Whisper ({model_name})...")

    cpu_cores = os.cpu_count() or 2
    model = WhisperModel(
        model_name,
        device="cpu",
        compute_type="int8",
        cpu_threads=cpu_cores,
        num_workers=1,
    )

    print(f"Whisper Ready (CPU threads={cpu_cores}, int8 quantization).")

    return model


def create_sarvam_client(api_key):

    return SarvamAI(api_subscription_key=api_key)


def convert_audio(input_file, output_format):

    if output_format == "wav":
        return input_file

    output_file = os.path.splitext(input_file)[0] + f".{output_format}"

    subprocess.run(
        ["ffmpeg", "-y", "-i", input_file, output_file],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=True,
    )

    if os.path.exists(input_file):
        os.remove(input_file)

    return output_file


# ============================================================
#                  MASTER EXCEL
# ============================================================


def create_master_excel(project):

    path = master_excel(project)

    if os.path.exists(path):
        return

    wb = Workbook()

    ws = wb.active

    ws.append(MASTER_HEADERS)

    wb.save(path)

    wb.close()


def load_master(project):

    path = master_excel(project)

    wb = load_workbook(path)

    return wb, get_sheet(wb, path)


# ============================================================
#                  AUDIO DISCOVERY
# ============================================================


def get_audio_files(project):

    return sorted(
        [
            os.path.join(project, file)
            for file in os.listdir(project)
            if file.lower().endswith(AUDIO_EXTENSIONS)
        ]
    )


# ============================================================
#             AUDIO -> MASTER TRANSCRIPT
# ============================================================


def transcribe_audio(project, stt_engine, whisper=None, client=None):

    wb, ws = load_master(project)

    headers = validate_headers(ws, MASTER_HEADERS)

    file_col = headers["File Name"]

    completed = {
        ws.cell(row=row, column=file_col).value for row in range(2, ws.max_row + 1)
    }

    audio_files = get_audio_files(project)

    total = len(audio_files)

    skipped = 0
    processed_count = 0
    save_interval = 5

    for index, audio in enumerate(audio_files, 1):

        filename = os.path.basename(audio)

        if filename in completed:
            skipped += 1
            continue

        print(f"[{index}/{total}] {filename}")

        if stt_engine == "whisper":

            segments, info = whisper.transcribe(
                audio,
                beam_size=1,
                best_of=1,
                vad_filter=True,
            )

            transcript = " ".join(s.text.strip() for s in segments)

        else:

            transcript = saaras_transcribe(audio, client)

        ws.append([filename, transcript])
        processed_count += 1

        if processed_count % save_interval == 0:
            wb.save(master_excel(project))

    if processed_count > 0:
        wb.save(master_excel(project))

    wb.close()

    print(f"Transcription finished. Processed: {processed_count}, Skipped: {skipped}")


# ============================================================
#          TRANSCRIPT -> MASTER TRANSCRIPT
# ============================================================


def import_transcript_excel(project, transcript_excel):

    source = load_workbook(transcript_excel, read_only=True)

    source_ws = get_sheet(source, transcript_excel)

    source_headers = validate_file_name_header(source_ws)

    if "Source Transcript" not in source_headers:

        source.close()
        raise Exception("Missing header : Source Transcript")

    master_wb, master_ws = load_master(project)

    master_headers = validate_headers(master_ws, MASTER_HEADERS)

    existing = {
        master_ws.cell(row=row, column=master_headers["File Name"]).value
        for row in range(2, master_ws.max_row + 1)
    }

    file_idx = source_headers["File Name"]
    trans_idx = source_headers["Source Transcript"]

    for row in source_ws.iter_rows(min_row=2, values_only=True):

        if not row:
            continue

        filename = row[file_idx - 1]
        transcript = row[trans_idx - 1]

        if filename and filename not in existing:
            master_ws.append([filename, transcript])
            existing.add(filename)

    master_wb.save(master_excel(project))

    source.close()
    master_wb.close()


# ============================================================
#                    TRANSLATION
# ============================================================


MAX_TRANSLATE_CHARS = 1000


def split_into_chunks(text, max_chars=MAX_TRANSLATE_CHARS):
    """
    Splits text into chunks no longer than max_chars, breaking on
    sentence boundaries ('.', '!', '?') so no sentence gets cut in half.
    """
    sentences = SENTENCE_SPLIT_REGEX.split(text.strip())

    chunks = []
    current = ""

    for sentence in sentences:

        if not sentence:
            continue

        candidate = f"{current} {sentence}".strip() if current else sentence

        if len(candidate) <= max_chars:
            current = candidate
            continue

        if current:
            chunks.append(current)
            current = ""

        if len(sentence) <= max_chars:
            current = sentence
            continue

        words = sentence.split(" ")
        piece = ""

        for word in words:

            candidate_piece = f"{piece} {word}".strip() if piece else word

            if len(candidate_piece) <= max_chars:
                piece = candidate_piece
                continue

            if piece:
                chunks.append(piece)

            piece = word

        if piece:
            current = piece

    if current:
        chunks.append(current)

    return chunks


def translate_text(client, text, job):
    """
    Translates text of any length by chunking it if needed (splitting on
    sentence boundaries), then stitching the translated pieces back into
    one final string.
    """
    if len(text) <= MAX_TRANSLATE_CHARS:

        response = client.text.translate(
            input=text,
            source_language_code=job["transcript_language"],
            target_language_code=job["code"],
            model="mayura:v1",
            mode=job["translation_mode"],
        )

        return response.translated_text

    chunks = split_into_chunks(text)
    translated_chunks = []

    for chunk in chunks:

        response = client.text.translate(
            input=chunk,
            source_language_code=job["transcript_language"],
            target_language_code=job["code"],
            model="mayura:v1",
            mode=job["translation_mode"],
        )

        translated_chunks.append(response.translated_text)

    return " ".join(translated_chunks)


def translate_language(client, job, max_workers=6):

    if job["mode"] == "A":
        return

    wb = load_workbook(job["excel"])
    ws = get_sheet(wb, job["excel"])

    headers = validate_file_name_header(ws)

    if job["text_column"] not in headers:
        wb.close()
        raise Exception(f"Missing header : {job['text_column']}")

    file_col = headers["File Name"]
    text_col = headers[job["text_column"]]

    language = job["name"]

    if language not in headers:
        new_col = ws.max_column + 1
        ws.cell(row=1, column=new_col).value = language
        headers[language] = new_col
        wb.save(job["excel"])

    trans_col = headers[language]

    tasks = []
    skipped = 0

    for row in range(2, ws.max_row + 1):

        filename = ws.cell(row=row, column=file_col).value
        source_text = ws.cell(row=row, column=text_col).value
        translated = ws.cell(row=row, column=trans_col).value

        if translated:
            skipped += 1
            continue

        if not source_text or not str(source_text).strip():
            skipped += 1
            continue

        tasks.append((row, filename, str(source_text).strip()))

    total_tasks = len(tasks)

    if total_tasks == 0:
        wb.close()
        print(f"[{job['name']}] All items already translated (Skipped: {skipped}).")
        return

    print(f"\n[{job['name']}] Translating {total_tasks} items concurrently ({max_workers} threads)...")

    def _translate_worker(task):
        row_idx, fname, text = task
        if job["transcript_language"] == job["code"]:
            return row_idx, fname, text, None
        try:
            res = translate_text(client, text, job)
            return row_idx, fname, res, None
        except Exception as err:
            return row_idx, fname, None, err

    completed = 0
    save_counter = 0
    save_interval = 15

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_map = {executor.submit(_translate_worker, t): t for t in tasks}
        for future in as_completed(future_map):
            row_idx, fname, trans_res, err = future.result()
            if err:
                print(f"[{job['name']}] Error on {fname}: {err}")
            else:
                ws.cell(row=row_idx, column=trans_col).value = trans_res
                completed += 1
                save_counter += 1
                print(f"[{job['name']}] [{completed}/{total_tasks}] : {fname}")

                if save_counter >= save_interval:
                    wb.save(job["excel"])
                    save_counter = 0

    wb.save(job["excel"])
    wb.close()

    print(f"{job['name']} Finished. Completed: {completed}, Skipped: {skipped}")


# ============================================================
#                  AUDIO PREVIEW / REVIEW
# ============================================================


def open_preview_folder(path):

    if sys.platform == "win32":
        os.startfile(path)
        return

    if sys.platform == "darwin":
        subprocess.run(["open", path], check=False)
        return

    subprocess.run(["xdg-open", path], check=False)


def parse_regenerate_indices(raw, total):

    if not raw:
        return []

    indices = []

    for part in raw.replace(" ", "").split(","):

        if not part.isdigit():
            raise ValueError(f"Invalid entry : {part}")

        index = int(part)

        if index < 1 or index > total:
            raise ValueError(f"Out of range : {index}")

        indices.append(index)

    return sorted(set(indices))


def get_preview_files(job, audio_format):

    folder = job["preview_folder"]

    if not os.path.isdir(folder):
        return []

    extension = f".{audio_format}"

    return sorted(
        [name for name in os.listdir(folder) if name.lower().endswith(extension)]
    )


def get_tts_text_map_for_preview(job):
    """
    Loads all TTS text from Excel once into memory for fast lookups.
    """
    wb = load_workbook(job["excel"], read_only=True)
    ws = get_sheet(wb, job["excel"])

    headers = validate_file_name_header(ws)
    tts_column_name = get_tts_column_name(job)

    if tts_column_name not in headers:
        wb.close()
        raise Exception(f"Missing header : {tts_column_name}")

    file_col = headers["File Name"]
    tts_col = headers[tts_column_name]

    text_map = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < max(file_col, tts_col):
            continue
        filename = row[file_col - 1]
        tts_text = row[tts_col - 1]
        if filename:
            base = os.path.splitext(str(filename))[0]
            text_map[base] = tts_text

    wb.close()
    return text_map


def synthesize_preview_audio(client, job, base, tts_text, audio_format):

    temp_output = os.path.join(job["preview_folder"], f"{job['prefix']}_{base}.wav")

    audio = client.text_to_speech.convert(
        text=tts_text,
        target_language_code=job["code"],
        model="bulbul:v3",
        speaker=job["speaker"],
        pace=job["pace"],
    )

    save(audio, temp_output)

    return convert_audio(temp_output, audio_format)


def finalize_preview_file(job, preview_name):

    source = os.path.join(job["preview_folder"], preview_name)

    destination = os.path.join(job["audio_folder"], preview_name)

    shutil.move(source, destination)


def review_generated_audio(client, job, audio_format):

    if job["mode"] == "T":
        return

    while True:

        preview_files = get_preview_files(job, audio_format)

        if not preview_files:
            return

        print(f"\n========== {job['name']} Audio Review ==========")
        print("Preview files are ready. Click any file in the folder to play it.\n")

        for index, name in enumerate(preview_files, 1):

            path = os.path.join(job["preview_folder"], name)

            print(f"{index}. {name}")
            print(f"   {path}")

        print(f"\nOpening preview folder...")
        open_preview_folder(job["preview_folder"])
        print(
            "Double-click files in File Explorer to listen. "
            "Come back here when you're done."
        )

        input("\nPress Enter when you're finished listening...")

        while True:

            raw = input(
                "\nEnter comma-separated numbers to REGENERATE "
                "(empty = save all remaining) : "
            ).strip()

            try:
                regenerate_indices = parse_regenerate_indices(raw, len(preview_files))
                break
            except ValueError as error:
                print(error)

        if not regenerate_indices:

            for name in preview_files:
                finalize_preview_file(job, name)
                print(f"Saved : {name}")

            if not os.listdir(job["preview_folder"]):
                os.rmdir(job["preview_folder"])

            return

        regenerate_names = {preview_files[index - 1] for index in regenerate_indices}

        for name in preview_files:

            if name in regenerate_names:
                continue

            finalize_preview_file(job, name)
            print(f"Saved : {name}")

        text_map = get_tts_text_map_for_preview(job)

        for name in sorted(regenerate_names):

            stem = os.path.splitext(name)[0]
            prefix = f"{job['prefix']}_"
            base = stem[len(prefix):] if stem.startswith(prefix) else stem

            preview_path = os.path.join(job["preview_folder"], name)

            if os.path.exists(preview_path):
                os.remove(preview_path)

            tts_text = text_map.get(base)

            if not tts_text:

                print(f"Cannot regenerate (missing text) : {name}")
                continue

            print(f"Regenerating : {name}")

            try:

                synthesize_preview_audio(client, job, base, tts_text, audio_format)

            except Exception as error:
                print(error)


# ============================================================
#                       TTS
# ============================================================


def generate_audio(client, job, audio_format, max_workers=4):

    if job["mode"] == "T":
        return

    wb = load_workbook(job["excel"], read_only=True)
    ws = get_sheet(wb, job["excel"])

    headers = validate_file_name_header(ws)

    tts_column_name = get_tts_column_name(job)

    if tts_column_name not in headers:
        wb.close()
        raise Exception(f"Missing header : {tts_column_name}")

    file_col = headers["File Name"]
    tts_col = headers[tts_column_name]

    items_to_generate = []
    skipped = 0

    for row in ws.iter_rows(min_row=2, values_only=True):

        if not row or len(row) < max(file_col, tts_col):
            continue

        filename = row[file_col - 1]
        tts_text = row[tts_col - 1]

        if not filename or not tts_text:
            continue

        base = os.path.splitext(str(filename))[0]

        preview_output = os.path.join(
            job["preview_folder"], f"{job['prefix']}_{base}.{audio_format}"
        )

        final_output = os.path.join(
            job["audio_folder"], f"{job['prefix']}_{base}.{audio_format}"
        )

        if os.path.exists(final_output) or os.path.exists(preview_output):
            skipped += 1
            continue

        items_to_generate.append((str(filename), base, str(tts_text)))

    wb.close()

    total = len(items_to_generate)

    if total == 0:
        print(f"[{job['name']}] All audio already generated (Skipped: {skipped}).")
        return

    print(f"\n[{job['name']}] Generating {total} audio files concurrently ({max_workers} threads)...")

    def _tts_worker(item):
        fname, base, text = item
        temp_output = os.path.join(
            job["preview_folder"], f"{job['prefix']}_{base}.wav"
        )
        audio = client.text_to_speech.convert(
            text=text,
            target_language_code=job["code"],
            model="bulbul:v3",
            speaker=job["speaker"],
            pace=job["pace"],
        )
        save(audio, temp_output)
        convert_audio(temp_output, audio_format)
        return fname

    completed = 0

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_map = {executor.submit(_tts_worker, item): item for item in items_to_generate}
        for future in as_completed(future_map):
            try:
                fname = future.result()
                completed += 1
                print(f"[{job['name']}] TTS [{completed}/{total}] : {fname}")
            except Exception as e:
                print(f"[{job['name']}] Audio generation error: {e}")

    print(f"[{job['name']}] Audio generation finished. Completed: {completed}, Skipped: {skipped}")


def process_language(api_key, project, job, audio_format=None):

    try:

        client = create_sarvam_client(api_key)

        translate_language(client, job)

        if job["mode"] in ("A", "TA"):
            generate_audio(client, job, audio_format)

            review_generated_audio(client, job, audio_format)

        print(f"{job['name']} Finished.")

    except Exception as e:

        print(f"{job['name']} Failed : {e}")


# ============================================================
#                PIPELINE RUNNER
# ============================================================


def run_pipeline(api_key, project, jobs, audio_format=None):

    for job in jobs:

        process_language(api_key, project, job, audio_format)


# ============================================================
#                        MAIN
# ============================================================


def main():

    input_type = get_input_type()

    transcript_language = None

    transcript_excel = None

    if input_type == "audio":
        stt_engine = get_stt_engine()
        project = get_project_folder()
        project_mode = get_project_mode(project)
        create_master_excel(project)
        validate_audio_project(project)
    else:
        stt_engine = None
        transcript_excel = get_transcript_excel()
        project = os.path.dirname(transcript_excel)
        project_mode = get_project_mode(project)

    whisper = None
    stt_client = None

    if input_type == "audio":

        if stt_engine == "whisper":

            whisper_model = get_whisper_model()
            whisper = load_whisper(whisper_model)

        else:

            api_key = get_api_key()
            stt_client = create_sarvam_client(api_key)

        transcribe_audio(project, stt_engine, whisper, stt_client)

    transcript_excel = get_working_excel(project, transcript_excel, input_type)

    api_key = os.environ.get("SARVAM_API_KEY") or load_env_value("SARVAM_API_KEY")

    if api_key:
        print("\nUsing Sarvam API key from .env.")
    else:
        api_key = input("\nSarvam API Key (Press Enter to skip): ").strip()

    if not api_key:

        print("\nSkipping Translation / TTS.")
        print(" Pipeline Completed Successfully ")

        return

    language_ids = get_target_languages()

    jobs = configure_languages(language_ids, transcript_excel, input_type)

    needs_translation = any(job["mode"] in ("T", "TA") for job in jobs)

    if needs_translation:
        transcript_language = get_transcript_language()
        translation_mode = get_translation_mode()
    else:
        transcript_language = None
        translation_mode = None

    for job in jobs:
        job["translation_mode"] = translation_mode
        job["transcript_language"] = transcript_language

    needs_audio = any(job["mode"] in ("A", "TA") for job in jobs)

    audio_format = get_audio_format() if needs_audio else None

    create_output_structure(project, jobs, transcript_excel)

    run_pipeline(api_key, project, jobs, audio_format)

    print(" Pipeline Completed Successfully ")


if __name__ == "__main__":

    main()

# =================== END OF FILE ===================
