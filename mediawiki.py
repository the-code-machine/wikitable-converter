"""Tiny MediaWiki API client — only what we need: parse wikitext to HTML."""

import requests

DEFAULT_API = "https://en.wikipedia.org/w/api.php"
USER_AGENT = "CommonsWikitableConverter/0.1 (https://github.com/the-code-machine/wikitable-converter; User:Status_401)"

session = requests.Session()
session.headers.update({"User-Agent": USER_AGENT})


def parse_wikitext(text: str, api_url: str = DEFAULT_API, timeout: int = 15) -> dict:
    """
    POST to action=parse so payloads >6KB don't blow URL limits.
    Returns {"html": "...", "warnings": [...]} or raises requests exceptions.
    """
    resp = session.post(
        api_url,
        data={
            "action": "parse",
            "format": "json",
            "contentmodel": "wikitext",
            "prop": "text",
            "disableeditsection": "true",
            "disabletoc": "true",
            "text": text,
        },
        timeout=timeout,
    )
    resp.raise_for_status()
    data = resp.json()

    if "error" in data:
        return {"html": "", "error": data["error"].get("info", "Unknown API error")}

    html = (data.get("parse", {}).get("text", {}) or {}).get("*", "")
    return {"html": html, "warnings": data.get("warnings", {})}