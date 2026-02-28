import json
from openai import AzureOpenAI

def load_config():
    with open("config.json", "r", encoding="utf-8") as f:
        return json.load(f)

def generate_narration(slide_text: str) -> str:
    """
    Generates a natural speaking script from slide text using Azure OpenAI.
    Uses the AzureOpenAI client style (same as your portal sample snippet).
    """
    cfg = load_config()

    endpoint = cfg["azure_openai_endpoint"]
    deployment = cfg["azure_openai_deployment"]  # MUST be deployment name from Deployments tab
    api_key = cfg["azure_openai_api_key"]

    # Use the same api_version pattern as your Azure sample snippet
    api_version = cfg.get("azure_openai_api_version", "2025-01-01-preview")

    client = AzureOpenAI(
        azure_endpoint=endpoint,
        api_key=api_key,
        api_version=api_version,
    )

    # Keep it simple: ask for a 20-40 second narration, no extra facts.
    user_text = (
        "Convert the following PPT slide content into a natural speaking narration.\n"
        "Rules:\n"
        "- Sound like a presenter speaking in a meeting\n"
        "- 20 to 40 seconds\n"
        "- Do NOT add facts not present in the slide\n"
        "- If the slide is short, gently elaborate ONLY by rephrasing\n\n"
        f"SLIDE CONTENT:\n{slide_text}\n\nNARRATION:"
    )

    try:
        completion = client.chat.completions.create(
            model=deployment,
            messages=[
                {
                    "role": "system",
                    "content": [{"type": "text", "text": "You are a helpful presentation narrator."}],
                },
                {
                    "role": "user",
                    "content": [{"type": "text", "text": user_text}],
                },
            ],
            # Some deployments support max_completion_tokens; others support max_tokens.
            # We'll use max_completion_tokens to match your sample.
            max_completion_tokens=500,
            stream=False,
        )
    except Exception as e:
        # Give a very actionable error
        raise RuntimeError(
            "Azure OpenAI call failed.\n\n"
            "Most common causes:\n"
            "1) azure_openai_deployment is NOT the Deployment Name from Azure OpenAI -> Deployments\n"
            "2) endpoint is pointing to a different Azure OpenAI resource than where the deployment exists\n"
            "3) your deployment is not a chat-capable model\n\n"
            f"Details: {e}"
        )

    return completion.choices[0].message.content.strip()