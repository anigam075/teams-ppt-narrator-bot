from azure_llm import generate_narration
from azure_tts import text_to_wav

slide_text = """
Title: AI Growth Strategy
- Expand global markets
- Invest in research
- Improve customer experience
"""

print("Generating narration using Azure OpenAI...")
script = generate_narration(slide_text)
print("\nNarration:\n", script)

print("\nGenerating speech audio using Azure Speech...")
text_to_wav(script, "output.wav")

print("\nDONE. Audio saved as output.wav")