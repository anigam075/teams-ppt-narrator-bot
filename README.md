# Teams PPT Narration Bot

This project automates part of a Microsoft Teams meeting workflow:

1. Join a Teams meeting from an invite link
2. Open meeting chat
3. Wait for the command `start ppt`
4. Detect a PPT/PPTX attachment posted in chat
5. Download the attachment to the local `attachments/` folder

The repository also includes Azure AI helper modules to:

- Generate narration text from slide content with Azure OpenAI
- Convert narration text to WAV audio with Azure Speech TTS

## Project Structure

- `teams_login_save_state.py`: One-time manual login helper to create `storage_state.json`
- `teams_join_meeting.py`: Main Teams automation script (join, watch chat, download PPT)
- `azure_llm.py`: Azure OpenAI client wrapper for narration generation
- `azure_tts.py`: Azure Speech TTS client wrapper for WAV output
- `app.py`: Simple local demo for LLM + TTS flow
- `attachments/`: Download destination for meeting chat attachments
- `versions.txt`: Notes for project changes

## Prerequisites

- Python 3.10+
- Microsoft Teams account that can join the target meeting
- A Chromium-compatible Playwright setup
- Azure OpenAI resource and deployment
- Azure Speech resource

## Install

```bash
python -m venv env
# Windows
env\Scripts\activate

pip install playwright openai requests
python -m playwright install
```

## Configuration

Create `config.json` in the project root with:

```json
{
  "azure_openai_endpoint": "https://<your-resource>.cognitiveservices.azure.com/",
  "azure_openai_api_key": "<your-azure-openai-key>",
  "azure_openai_deployment": "<your-deployment-name>",
  "azure_openai_api_version": "2025-01-01-preview",
  "speech_region": "<your-speech-region>",
  "speech_key": "<your-speech-key>"
}
```

Do not commit `config.json` or any credential files.

## Usage

### 1) Save Teams login session

```bash
python teams_login_save_state.py
```

Complete login in the opened browser, then press Enter in terminal. This generates `storage_state.json`.

### 2) Start meeting automation

```bash
python teams_join_meeting.py
```

Then:

1. Paste full Teams meeting invite URL
2. Wait for bot to join and open chat
3. Send `start ppt` in the meeting chat
4. Upload a `.ppt` or `.pptx` file in meeting chat
5. Bot downloads the file into `attachments/`

## Notes and Limitations

- Current download flow is built for uploaded chat attachments (file card + menu download), not universal cloud-preview link downloads.
- Teams UI selectors can change over time and may require updates.
- Browser external protocol dialogs (for opening desktop Teams) cannot be controlled directly by Playwright.

## Security

If secrets were ever committed to git history, rotate those keys immediately in Azure.

## Next Development Step

The current codebase downloads PPT files but does not yet parse slide content and connect that output directly to `azure_llm.py` and `azure_tts.py` in a single automated pipeline.
