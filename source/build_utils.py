"""Shared utilities for all build scripts."""
import os

def get_yt_key():
    """Read YouTube API key from .env in project root."""
    env_path = os.path.join(os.path.dirname(__file__), "..", ".env")
    try:
        for line in open(env_path, encoding="utf-8"):
            line = line.strip()
            if line.startswith("YOUTUBE_API_KEY="):
                key = line.split("=", 1)[1].strip()
                if key and key != "paste_your_key_here":
                    return key
    except FileNotFoundError:
        pass
    return ""

def load_qbank(*files):
    """Load and merge question bank Python files into a single dict."""
    merged = {}
    for f in files:
        ns = {}
        exec(open(f, encoding="utf-8").read(), ns)
        merged.update(ns.get("QUESTIONS", {}))
    return merged
