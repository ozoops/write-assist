import os
from collections.abc import Mapping
from functools import lru_cache
from typing import Optional

from openai import OpenAI
from dotenv import load_dotenv

load_dotenv()

def _clean_key(value: Optional[str]) -> Optional[str]:
    if not value:
        return None
    cleaned = value.strip()
    return cleaned or None


def _read_api_key_from_streamlit() -> Optional[str]:
    try:
        import streamlit as st
    except ModuleNotFoundError:
        return None
    except Exception:
        return None

    secrets = st.secrets
    for key in ("OPENAI_API_KEY", "openai_api_key"):
        if key in secrets:
            secret_value = _clean_key(secrets[key])
            if secret_value:
                return secret_value

    if "openai" in secrets:
        nested = secrets["openai"]
        if isinstance(nested, Mapping):
            for key in ("api_key", "API_KEY", "OPENAI_API_KEY"):
                if key in nested:
                    secret_value = _clean_key(nested[key])
                    if secret_value:
                        return secret_value

    return None


def get_openai_api_key() -> str:
    """Resolve the OpenAI API key from the environment or Streamlit secrets."""
    for key in ("OPENAI_API_KEY", "openai_api_key"):
        env_value = _clean_key(os.environ.get(key))
        if env_value:
            return env_value

    secret_value = _read_api_key_from_streamlit()
    if secret_value:
        os.environ.setdefault("OPENAI_API_KEY", secret_value)
        return secret_value

    raise RuntimeError(
        "OpenAI API key not found. Set the OPENAI_API_KEY environment variable "
        "or add it to your Streamlit secrets."
    )


def get_openai_client() -> OpenAI:
    """Create a single OpenAI client instance after the API key is resolved."""
    api_key = get_openai_api_key()
    return OpenAI(api_key=api_key)


def ask_chatGPT(messages):
    """Calls the OpenAI GPT model."""
    client = get_openai_client()
    response = client.chat.completions.create(
        model="gpt-4o",
        messages=messages,
    )
    return response.choices[0].message.content

def generate_article(prompt: str, model_choice: str):
    """
    Generates an article using the selected AI model (GPT or Gemini).
    """
    if model_choice == "GPT-4o":
        messages = [{'role': 'user', 'content': prompt}]
        return ask_chatGPT(messages)
    elif model_choice == "Gemini":
        raise ValueError("Gemini model should be handled by LangChain's ChatGoogleGenerativeAI.")
    else:
        raise ValueError("Unknown model choice")
