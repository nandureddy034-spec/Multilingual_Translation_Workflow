# Multilingual Translation Workflow

An interactive Python workflow for transcribing recordings, translating transcripts, and producing speech audio. It accepts an audio folder or an Excel workbook and can resume work in an existing project.

## Setup

- Python 3.10 or later
- FFmpeg on your PATH for audio conversion
- A Sarvam AI API key for Saaras transcription, translation, or text-to-speech

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe pipeline.py
```

Set `SARVAM_API_KEY` in your environment or in a local `.env` file beside `pipeline.py`. The pipeline also accepts a key at its prompt. Keep keys and user data outside version control. For local Whisper transcription only, leave the translation key prompt blank.

## Run a project

- **Audio.** Put supported recordings in a project folder and choose CPU Whisper (small or medium) or Sarvam Saaras v4. This creates `Master_Transcript.xlsx` in the project folder.
- **Transcript.** Select an `.xlsx` workbook with a `File Name` column. The workflow lets you select a worksheet and the text column used for translation or speech. `Source Transcript` is the standard input column.
- **Translation and speech.** Choose each target language, then select translation only, speech only, or both. The workflow supports English, Hindi, Telugu, Marathi, Punjabi, Tamil, Bengali, Kannada, and Gujarati. Outputs are written beside the input in language folders. Speech can be reviewed in a preview folder and saved as OGG, MP3, or WAV.
- **Filename mapping.** Run `python Map_FileName.py` if you need to fill the `File Name` column from naturally sorted audio filenames. The source workbook must contain `File Name` and `Source Transcript`. The script verifies the row count and creates `Mapped_Transcript.xlsx`.

Choose **Resume** to keep existing work. In audio mode, **Start Fresh** deletes the master transcript and existing language output folders. Keep a backup of any output you need before selecting it.

Whisper transcribes on the local CPU. Saaras sends audio to Sarvam AI. Translation and speech synthesis send the selected text to Sarvam AI. Use data you are authorized to process with the selected service.
