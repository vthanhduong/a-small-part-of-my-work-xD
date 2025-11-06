from pathlib import Path

def _load_prompt() -> str:
    """Loads the prompt text from the prompt.txt file."""
    try:
        prompt_path = Path(__file__).parent / "prompt.txt"
        with open(prompt_path, "r", encoding="utf-8") as f:
            return f.read()
    except FileNotFoundError:
        print("Error: prompt.txt not found. Please create it in the app/constants/ directory.")
        return ""
    except Exception as e:
        print(f"An unexpected error occurred while loading the prompt: {e}")
        return ""

PROMPT = _load_prompt()
