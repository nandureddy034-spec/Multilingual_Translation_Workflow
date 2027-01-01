import os
import re
from openpyxl import load_workbook

AUDIO_EXTENSIONS = (
    ".mp3",
    ".wav",
    ".aac",
    ".m4a",
    ".flac",
    ".ogg"
)


def natural_key(text):
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r'(\d+)', text)
    ]


# -----------------------------
# INPUTS
# -----------------------------

excel_path = input("Transcript Excel (.xlsx): ").strip().strip('"')
audio_folder = input("Audio Folder: ").strip().strip('"')

# -----------------------------
# AUDIO FILES
# -----------------------------

audio_files = sorted(
    [
        f for f in os.listdir(audio_folder)
        if f.lower().endswith(AUDIO_EXTENSIONS)
    ],
    key=natural_key
)

# -----------------------------
# EXCEL
# -----------------------------

wb = load_workbook(excel_path)
ws = wb.active

headers = {}

for col in range(1, ws.max_column + 1):
    value = ws.cell(row=1, column=col).value
    if value:
        headers[str(value).strip()] = col

if "File Name" not in headers:
    raise Exception("Missing 'File Name' column.")

if "Source Transcript" not in headers:
    raise Exception("Missing 'Source Transcript' column.")

file_col = headers["File Name"]
text_col = headers["Source Transcript"]

rows = []

for row in range(2, ws.max_row + 1):

    transcript = ws.cell(row=row, column=text_col).value

    if transcript is None:
        continue

    if not str(transcript).strip():
        continue

    rows.append(row)

print(f"\nTranscript Rows : {len(rows)}")
print(f"Audio Files     : {len(audio_files)}")

if len(rows) != len(audio_files):
    print("\nERROR")
    print("Transcript row count and audio file count do not match.")
    wb.close()
    exit()

print("\nMapping...")

for row, audio in zip(rows, audio_files):
    ws.cell(row=row, column=file_col).value = audio

output = os.path.join(
    os.path.dirname(excel_path),
    "Mapped_Transcript.xlsx"
)

wb.save(output)
wb.close()

print("\nDone.")
print(f"Saved : {output}")