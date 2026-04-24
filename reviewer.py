import json
import os
import time

import google.generativeai as genai
from dotenv import load_dotenv

# Load API key
load_dotenv()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")
if GOOGLE_API_KEY:
    genai.configure(api_key=GOOGLE_API_KEY)


def _resolve_model_candidates():
    """
    Returns an ordered list of candidate Gemini models for generate_content.
    """
    preferred = [
        os.getenv("GEMINI_MODEL"),
        "gemini-2.5-flash",
    ]
    preferred = [m for m in preferred if m]

    try:
        discovered = []
        for model in genai.list_models():
            methods = getattr(model, "supported_generation_methods", []) or []
            if "generateContent" in methods and model.name.startswith("models/"):
                discovered.append(model.name.split("/", 1)[1])

        ordered = [m for m in preferred if m in discovered]
        ordered += [m for m in discovered if m.startswith("gemini-") and m not in ordered]
        if ordered:
            return ordered
    except Exception:
        pass

    return preferred


def get_ai_review(pdf_path):
    """
    Upload the PDF to Gemini for a strict Senior Editor review.
    """
    print(f"[-] Uploading PDF to AI Reviewer: {pdf_path}")
    if not GOOGLE_API_KEY:
        return {
            "formatting_score": "-",
            "content_score": "-",
            "decision": "AI Connection Error",
            "formatting_issues": ["GOOGLE_API_KEY is not set."],
            "content_weaknesses": ["Missing API key in environment."],
            "suggestions": ["Set GOOGLE_API_KEY in .env and retry."],
        }

    file_obj = None
    try:
        # 1. Upload file
        file_obj = genai.upload_file(path=pdf_path)

        # 2. Wait for processing
        deadline = time.time() + int(os.getenv("GEMINI_FILE_MAX_WAIT_SECONDS", "120"))
        while file_obj.state.name == "PROCESSING":
            if time.time() >= deadline:
                raise TimeoutError("Gemini file processing timed out.")
            time.sleep(1)
            file_obj = genai.get_file(file_obj.name)

        if file_obj.state.name == "FAILED":
            raise ValueError("AI file processing failed.")

        # 3. Prompt
        prompt = """
        You are a strict Senior Editor for the IEEE International Conference.
        Review the attached PDF manuscript. You must check for both FORMATTING compliance and CONTENT quality.

        TASK 1: FORMATTING CHECK (Visual)
        - Does it strictly follow the 2-column IEEE layout?
        - Are the Abstract and Index Terms bold/italicized correctly?
        - Are section headers formatted correctly (Roman Numerals I, II...)?
        - Do citations look standard (e.g., [1], [2])?

        TASK 2: CONTENT CHECK (Logical)
        - Is the Abstract a good summary (Problem -> Method -> Result)?
        - Is the flow logical?
        - Does the Conclusion effectively wrap up the paper?

        OUTPUT:
        Return a valid JSON object with the following structure (do NOT use Markdown):
        {
            "formatting_score": "X/10",
            "content_score": "X/10",
            "decision": "Accept / Weak Accept / Reject",
            "formatting_issues": ["Issue 1", "Issue 2"],
            "content_weaknesses": ["Weakness 1", "Weakness 2"],
            "suggestions": ["Actionable Advice 1", "Actionable Advice 2"]
        }
        """

        # 4. Generate with model fallback
        response = None
        last_error = None
        for model_name in _resolve_model_candidates():
            try:
                print(f"[-] Trying Gemini model: {model_name}")
                model = genai.GenerativeModel(model_name=model_name)
                response = model.generate_content(
                    [file_obj, prompt],
                    generation_config={"response_mime_type": "application/json"},
                )
                break
            except Exception as model_error:
                last_error = model_error
                print(f"[!] Model failed ({model_name}): {model_error}")

        if response is None:
            raise RuntimeError(
                "No compatible Gemini model available for generateContent. "
                f"Last error: {last_error}"
            )

        # 5. Parse response
        try:
            return json.loads(response.text)
        except Exception:
            # Fallback if model returns non-JSON text unexpectedly
            return {
                "formatting_score": "-",
                "content_score": "-",
                "decision": "Parsing Error",
                "formatting_issues": ["Model did not return valid JSON."],
                "content_weaknesses": [str(response.text)[:500]],
                "suggestions": ["Retry analysis with the same PDF."],
            }

    except Exception as e:
        print(f"[!] AI Review Failed: {e}")
        return {
            "formatting_score": "-",
            "content_score": "-",
            "decision": "AI Connection Error",
            "formatting_issues": ["Could not connect to Gemini API."],
            "content_weaknesses": [str(e)],
            "suggestions": ["Check your API key, model availability, and quota."],
        }
    finally:
        # Best effort cleanup of uploaded file in Gemini storage.
        if file_obj is not None:
            try:
                genai.delete_file(file_obj.name)
            except Exception:
                pass

