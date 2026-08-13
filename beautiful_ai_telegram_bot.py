#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Beautiful.ai Telegram Bot
==========================

A production-ready Telegram bot that turns a user's natural-language prompt into a
fully designed presentation using the Beautiful.ai API, then delivers the final
.pptx file directly back into the active Telegram chat.

Flow implemented:
    1. User sends /start  -> greeting + request for a presentation topic/outline
    2. User sends a text prompt (e.g. "Create a 5-slide pitch deck for an eco-friendly
       clothing brand") -> acknowledgement message
    3. Bot calls POST /generatePresentation with the prompt
    4. Bot polls POST /getPresentation until the deck is ready (status check)
    5. Bot calls POST /exportPresentation to obtain a signed .pptx download URL
    6. Bot downloads the .pptx securely to a temporary local directory
    7. Bot sends the file to the user via Telegram's native send_document method
    8. Temp files are cleaned up, and the user is offered a friendly follow-up caption

Error handling covers: missing/invalid API keys (401), bad requests (400), rate
limits (429), server errors (5xx), network timeouts, transient generation states,
and generic network failures. All user-facing errors are reported as friendly
messages; detailed traces are logged server-side only.

Security:
    - API keys are never hard-coded; they are loaded from environment variables
      via python-dotenv (os.getenv), with BEAUTIFUL_AI_API_KEY as the placeholder
      name used in this script.
    - Telegram's Bot API token is loaded from TELEGRAM_BOT_TOKEN.
    - Downloads are stored in a per-request temp file inside a fixed temp dir and
      are deleted immediately after delivery (or on failure).

Author: Manus AI
"""

from __future__ import annotations

import asyncio
import logging
import os
import re
import secrets
import tempfile
import time
import uuid
from datetime import datetime, timezone

import requests  # sync HTTP client; all calls run inside asyncio.to_thread
from dotenv import load_dotenv
from telegram import Update
from telegram.error import TelegramError
from telegram.ext import (
    Application,
    ApplicationBuilder,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ---------------------------------------------------------------------------
# 0. Environment & logging setup
# ---------------------------------------------------------------------------

# Load .env from the script's directory (supports running from other cwd).
load_dotenv(dotenv_path=os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("beautiful_ai_telegram_bot")

# Required secrets -----------------------------------------------------------

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
BEAUTIFUL_AI_API_KEY = os.getenv("BEAUTIFUL_AI_API_KEY", "").strip()

if not TELEGRAM_BOT_TOKEN:
    raise RuntimeError(
        "TELEGRAM_BOT_TOKEN environment variable is not set. "
        "Create a .env file based on .env.example and set your bot token."
    )
if not BEAUTIFUL_AI_API_KEY:
    raise RuntimeError(
        "BEAUTIFUL_AI_API_KEY environment variable is not set. "
        "Create a .env file based on .env.example and set your Beautiful.ai API key."
    )

# ---------------------------------------------------------------------------
# 1. Beautiful.ai API client
# ---------------------------------------------------------------------------

API_BASE_URL = "https://www.beautiful.ai/api/v1"

# Sensible defaults for presentation generation.
DEFAULT_IMAGE_SOURCE = "ai"      # ai | web | stock | none
DEFAULT_LANGUAGE = "English"

# Polling configuration: how long to wait for a deck to be generated.
POLL_INTERVAL_SECONDS = 10       # seconds between status polls
MAX_POLL_ATTEMPTS = 60           # ~10 minutes total wait time


class BeautifulAIError(Exception):
    """Raised when the Beautiful.ai API returns an error or the request fails."""


def _headers() -> dict:
    """Return the authentication headers used for all Beautiful.ai requests.

    The Beautiful.ai API accepts the key via `X-Api-Key` (preferred) or as a
    Bearer token. We send both to maximise compatibility with current and
    legacy endpoints.
    """
    return {
        "X-Api-Key": BEAUTIFUL_AI_API_KEY,
        "Authorization": f"Bearer {BEAUTIFUL_AI_API_KEY}",
        "Content-Type": "application/json",
        "User-Agent": "beautiful-ai-telegram-bot/1.0",
    }


def _request(method: str, path: str, payload: dict | None = None) -> dict:
    """Execute a single authenticated request against the Beautiful.ai API.

    Raises:
        BeautifulAIError: for non-2xx responses, timeouts, or network failures.
    """
    url = f"{API_BASE_URL}{path}"
    try:
        response = requests.request(
            method,
            url,
            headers=_headers(),
            json=payload,
            timeout=120,  # generous timeout: deck generation is async on the server
        )
    except requests.exceptions.Timeout as exc:
        raise BeautifulAIError("The Beautiful.ai API did not respond in time.") from exc
    except requests.exceptions.ConnectionError as exc:
        raise BeautifulAIError(
            "Could not reach the Beautiful.ai API. Please check your network "
            "connection and try again."
        ) from exc
    except requests.exceptions.RequestException as exc:
        raise BeautifulAIError("A network error occurred while contacting the Beautiful.ai API.") from exc

    if response.status_code == 200:
        try:
            return response.json()
        except ValueError as exc:
            raise BeautifulAIError("Received an unexpected (non-JSON) response from the Beautiful.ai API.") from exc

    # Translate HTTP errors into descriptive exceptions -----------------------

    detail = ""
    try:
        detail = response.json().get("message", "")
    except ValueError:
        detail = response.text[:200]

    if response.status_code == 400:
        raise BeautifulAIError(f"Invalid request: {detail or 'check the payload and try again.'}")
    if response.status_code == 401:
        raise BeautifulAIError(
            "Unauthorized (401): the Beautiful.ai API key is missing or invalid. "
            "Please verify BEAUTIFUL_AI_API_KEY."
        )
    if response.status_code == 403:
        raise BeautifulAIError(
            "Forbidden (403): your API key is valid, but API access is not enabled "
            "on your Beautiful.ai plan."
        )
    if response.status_code == 429:
        raise BeautifulAIError(
            "Rate limit exceeded (429): the Beautiful.ai API is temporarily "
            "limiting requests. Please try again in a minute."
        )
    if response.status_code >= 500:
        raise BeautifulAIError(
            f"The Beautiful.ai API returned a server error ({response.status_code}). "
            f"{detail or 'Please try again shortly.'}"
        )
    raise BeautifulAIError(
        f"The Beautiful.ai API returned an unexpected HTTP {response.status_code} response. {detail}"
    )


def generate_presentation(prompt: str, theme_id: str = "team") -> dict:
    """Step 1: kick off deck generation from a natural-language prompt.

    POST /generatePresentation
    Required body field: `prompt` (max 10,000 chars).
    Optional fields used here: `themeId` and `imageSource`.
    Response contains at minimum: presentationId, status, playerUrl.
    """
    payload = {
        "prompt": prompt,
        "themeId": theme_id,
        "imageSource": DEFAULT_IMAGE_SOURCE,
        "language": DEFAULT_LANGUAGE,
    }
    data = _request("POST", "/generatePresentation", payload)

    if not data.get("presentationId"):
        raise BeautifulAIError("The API response did not contain a presentationId.")
    return data


def get_presentation(presentation_id: str) -> dict:
    """Step 2: poll deck readiness.

    POST /getPresentation with body {"presentationId": ...}
    The presentation is ready to export once exportSupported is True (or the
    presentation is in `created` mode).
    """
    payload = {"presentationId": presentation_id}
    return _request("POST", "/getPresentation", payload)


def export_presentation(presentation_id: str, fmt: str = "pptx") -> dict:
    """Step 3: request a .pptx export.

    POST /exportPresentation
    Required body fields: presentationId, format ("pptx" or "pdf").
    Response contains a temporary signed downloadUrl plus fileName and expiresAt.
    """
    payload = {
        "presentationId": presentation_id,
        "format": fmt,
    }
    data = _request("POST", "/exportPresentation", payload)
    for field in ("downloadUrl", "fileName"):
        if not data.get(field):
            raise BeautifulAIError(f"The export response did not contain a {field}.")
    return data


def wait_for_presentation(presentation_id: str) -> dict:
    """Poll /getPresentation until the deck is ready, then return the export URL.

    Blocks synchronously for up to ~10 minutes. Returns the export response
    dict (presentationId, format, downloadUrl, fileName, expiresAt).
    """
    # Use time.monotonic() for the deadline so polling is robust to clock
    # changes and has no event-loop dependency (safe to run inside a thread).
    deadline = time.monotonic() + POLL_INTERVAL_SECONDS * MAX_POLL_ATTEMPTS

    while time.monotonic() < deadline:
        data = get_presentation(presentation_id)

        status = data.get("status") or "unknown"
        if status == "failed":
            raise BeautifulAIError(
                "Beautiful.ai failed to generate the presentation. "
                "Try rephrasing your prompt or simplifying the request."
            )

        # Export is supported as soon as the deck is finished building.
        if data.get("exportSupported") is True or data.get("availableExports"):
            title = data.get("title") or "presentation"
            logger.info("Presentation ready: %s (%s)", title, presentation_id)
            return export_presentation(presentation_id, "pptx")

        if status == "completed":
            logger.info("Status completed but not yet exported; exporting now: %s", presentation_id)
            return export_presentation(presentation_id, "pptx")

        logger.info(
            "Presentation %s still being generated (status=%s); polling in %ds",
            presentation_id, status, POLL_INTERVAL_SECONDS,
        )
        # Sleep without blocking the asyncio event loop used by python-telegram-bot.
        # (When run via asyncio.to_thread, the caller's event loop is not blocked
        # because this function executes in a separate thread.)
        time.sleep(POLL_INTERVAL_SECONDS)

    raise BeautifulAIError(
        "Presentation generation took longer than expected (~10 minutes). "
        "The deck may still be processing; you can check it in your Beautiful.ai "
        "account later."
    )


def download_pptx(download_url: str, suggested_filename: str, dest_dir: str) -> str:
    """Step 4: securely download the .pptx from the temporary signed URL.

    The file is saved as a sanitised, unique filename inside dest_dir.
    The signed URL expires (expiresAt), so we download promptly.
    """
    try:
        response = requests.get(download_url, timeout=180, stream=True)
        response.raise_for_status()
    except requests.exceptions.Timeout as exc:
        raise BeautifulAIError("The presentation file download timed out. Please try again.") from exc
    except requests.exceptions.RequestException as exc:
        raise BeautifulAIError("Could not download the presentation file. Please try again.") from exc

    # Sanitise the filename: keep only word chars, hyphens, dots; ensure .pptx.
    safe_name = re.sub(r"[^\w.\-]", "_", suggested_filename or "presentation")
    safe_name = re.sub(r"_+", "_", safe_name).strip("_.")
    if not safe_name.lower().endswith(".pptx"):
        safe_name = f"{safe_name}.pptx"

    unique_filename = f"{secrets.token_hex(4)}_{safe_name}"
    dest_path = os.path.join(dest_dir, unique_filename)

    try:
        with open(dest_path, "wb") as file_handle:
            for chunk in response.iter_content(chunk_size=1024 * 1024):  # 1 MB chunks
                if chunk:
                    file_handle.write(chunk)
    except OSError as exc:
        # Clean up a partial write immediately.
        if os.path.exists(dest_path):
            os.remove(dest_path)
        raise BeautifulAIError("Could not save the presentation file to disk.") from exc

    logger.info("Downloaded presentation to %s", dest_path)
    return dest_path


# ---------------------------------------------------------------------------
# 2. Presentation pipeline (one orchestrating function)
# ---------------------------------------------------------------------------

def build_presentation(prompt: str, temp_dir: str) -> str:
    """Run the full Beautiful.ai pipeline for `prompt` and return the local
    path to the downloaded .pptx file.

    Raises BeautifulAIError on any failure; never raises raw requests exceptions.
    """
    logger.info("Starting presentation generation for prompt: %s", prompt[:80])

    gen = generate_presentation(prompt)
    presentation_id = gen["presentationId"]
    logger.info("Generation started; presentationId=%s", presentation_id)

    export = wait_for_presentation(presentation_id)
    file_path = download_pptx(export["downloadUrl"], export.get("fileName"), temp_dir)
    return file_path


# ---------------------------------------------------------------------------
# 3. Telegram bot handlers
# ---------------------------------------------------------------------------


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Handle /start: greet, explain, and prompt for a presentation request."""
    greeting = (
        "👋 *Hello! I'm your presentation assistant.*\n\n"
        "I can generate a complete, professionally designed PowerPoint "
        "presentation for you using Beautiful.ai — right here in Telegram.\n\n"
        "*How it works:*\n"
        "1\\. Send me a description of the presentation you need "
        "(topic, number of slides, target audience, tone, etc.)\n"
        "2\\. I'll generate the deck and send it back as a \\`.pptx\\` file "
        "you can open and edit in PowerPoint\n\n"
        "*Example request:*\n"
        "_\"Create a 5-slide pitch deck for an eco-friendly clothing brand\"_\n\n"
        "Go ahead and send me your presentation topic or outline!"
    )
    await update.effective_message.reply_text(greeting, parse_mode="Markdown")


async def _notify_generation(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Send the acknowledgement message that generation has begun."""
    await update.effective_message.reply_text(
        "⏳ Generating your presentation, please wait...\n"
        "This usually takes 2–5 minutes. I'll send the file here as soon as it's ready."
    )


async def _notify_error(update: Update, error: BeautifulAIError) -> None:
    """Send a user-friendly error message for a BeautifulAIError."""
    await update.effective_message.reply_text(
        f"⚠️ Something went wrong while generating your presentation:\n\n"
        f"_{error.args[0]}_\n\n"
        "Please try again. If the problem persists, let me know the exact "
        "prompt you sent."
    )


async def handle_text_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Handle free-text user messages: validate, acknowledge, generate, deliver."""
    text = (update.message.text or "").strip()

    # ---- Validate input -----------------------------------------------------
    if not text:
        await update.effective_message.reply_text(
            "🤔 I didn't receive any text. Please describe the presentation you'd like, "
            "for example: \"Create a 5-slide pitch deck for an eco-friendly clothing brand\"."
        )
        return
    if len(text) < 10:
        await update.effective_message.reply_text(
            "🤔 That's a bit too short for me to build a deck from. Please describe the "
            "presentation in a little more detail, for example:\n\n"
            "_\"Create a 5-slide pitch deck for an eco-friendly clothing brand, "
            "including problem, solution, market size, and business model\"_"
        )
        return
    if len(text) > 9500:
        await update.effective_message.reply_text(
            "📝 Your message is longer than the API allows (10,000 characters). "
            "Please trim it down and send it again."
        )
        return

    # ---- Acknowledge --------------------------------------------------------
    # Edit-in-place typing indicator and acknowledgement message.
    try:
        # NOTE: python-telegram-bot >= 21 removed the `ChatAction` enum class;
        #       `send_chat_action` now accepts the plain string value directly.
        await update.effective_message.chat.send_chat_action("typing")
    except TelegramError:
        pass  # non-fatal: some chats restrict typing indicators

    # Run the long generation pipeline in a background task so the bot stays
    # responsive to other users while this deck is being built.
    asyncio.create_task(_generate_and_deliver(update, context, text))


async def _generate_and_deliver(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    prompt: str,
) -> None:
    """Background task: generate the deck, download the .pptx, and send it back."""
    chat_id = update.effective_chat.id
    temp_dir = tempfile.mkdtemp(prefix="bai_bot_")
    pptx_path = None

    try:
        await _notify_generation(update, context)

        # The Beautiful.ai client is synchronous; run it in a thread to avoid
        # blocking the asyncio event loop of python-telegram-bot.
        pptx_path = await asyncio.to_thread(build_presentation, prompt, temp_dir)

        # ---- Deliver the file -----------------------------------------------
        timestamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M")
        safe_uuid = uuid.uuid4().hex[:6]
        caption = (
            "🎉 Here is your presentation! Let me know if you need any adjustments.\n\n"
            "You can open and edit the file in Microsoft PowerPoint or "
            "Google Slides."
        )

        try:
            with open(pptx_path, "rb") as pptx_file:
                await context.bot.send_document(
                    chat_id=chat_id,
                    document=pptx_file,
                    filename=f"presentation_{timestamp}_{safe_uuid}.pptx",
                    caption=caption,
                    parse_mode="HTML",
                    write_timeout=240,   # large uploads need extra time
                    read_timeout=120,
                    connect_timeout=60,
                )
            logger.info("Delivered presentation to chat %s", chat_id)
        except TelegramError as telegram_exc:
            logger.exception("Failed to send document to Telegram")
            await update.effective_message.reply_text(
                "✅ Your presentation was generated successfully, but I couldn't "
                "upload it to the chat (possibly a temporary Telegram issue).\n\n"
                "Please send the /start command and your request again, and I'll "
                "retry."
            )
            # NOTE: In a production deployment you would store the file
            # persistently (e.g., S3) here so retries never lose the deck.

    except BeautifulAIError as error:
        logger.warning("BeautifulAIError for chat %s: %s", chat_id, error)
        await _notify_error(update, error)
    except asyncio.TimeoutError:
        logger.exception("Pipeline timed out for chat %s", chat_id)
        await update.effective_message.reply_text(
            "⚠️ The presentation request took too long to complete. "
            "Please try again — if it keeps failing, your prompt may be too "
            "complex for a single request."
        )
    except Exception:  # pylint: disable=broad-except
        logger.exception("Unexpected error for chat %s", chat_id)
        await update.effective_message.reply_text(
            "⚠️ An unexpected error occurred while generating your presentation. "
            "Please try again in a moment."
        )
    finally:
        # ---- Clean up the temporary file ------------------------------------
        if pptx_path and os.path.exists(pptx_path):
            try:
                os.remove(pptx_path)
                logger.info("Removed temp file %s", pptx_path)
            except OSError:
                logger.warning("Could not remove temp file %s", pptx_path)
        if temp_dir and os.path.isdir(temp_dir):
            try:
                os.rmdir(temp_dir)
            except OSError:
                logger.warning("Could not remove temp directory %s", temp_dir)


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Global error handler for telegram.ext."""
    logger.exception("Exception while handling an update:", context.error)
    if isinstance(context.error, TelegramError):
        logger.error("Telegram error: %s", context.error)


# ---------------------------------------------------------------------------
# 4. Application bootstrap
# ---------------------------------------------------------------------------

def main() -> None:
    """Build and run the Telegram bot application."""
    application: Application = (
        ApplicationBuilder()
        .token(TELEGRAM_BOT_TOKEN)
        .get_updates_read_timeout(60)
        .get_updates_connect_timeout(30)
        .build()
    )

    # Conversation flow: /start + any text message (commands are excluded so
    # that future commands don't trigger deck generation).
    application.add_handler(CommandHandler("start", cmd_start))
    application.add_handler(
        MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text_message)
    )
    application.add_error_handler(error_handler)

    logger.info("Bot started — polling Telegram for updates...")
    application.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
    main()
