import json
import requests

def load_config():
    with open("config.json", "r", encoding="utf-8") as f:
        return json.load(f)

def get_token(region, key):
    url = f"https://{region}.api.cognitive.microsoft.com/sts/v1.0/issueToken"
    r = requests.post(url, headers={"Ocp-Apim-Subscription-Key": key})
    r.raise_for_status()
    return r.text

def text_to_wav(text, filename):
    cfg = load_config()

    token = get_token(cfg["speech_region"], cfg["speech_key"])

    url = f"https://{cfg['speech_region']}.tts.speech.microsoft.com/cognitiveservices/v1"

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/ssml+xml",
        "X-Microsoft-OutputFormat": "riff-24khz-16bit-mono-pcm"
    }

    ssml = f"""
<speak version='1.0' xml:lang='en-US'>
<voice name='en-US-JennyNeural'>
{text}
</voice>
</speak>
"""

    r = requests.post(url, headers=headers, data=ssml.encode("utf-8"))
    r.raise_for_status()

    with open(filename, "wb") as f:
        f.write(r.content)