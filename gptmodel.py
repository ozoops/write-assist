import os
from openai import OpenAI
from typing import List

# OpenAI client
client = OpenAI()

def ask_chatGPT(messages):
    """Calls the OpenAI GPT model."""
    response = client.chat.completions.create(model='gpt-4o',
                                              messages=messages)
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

