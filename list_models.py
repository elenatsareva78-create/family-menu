#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Показать модели Gemini, доступные для вашего API-ключа."""

import json
import urllib.request
from pathlib import Path


def main() -> None:
    cfg_path = Path(__file__).resolve().parent / "config.json"
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    key = cfg["gemini_api_key"]
    url = f"https://generativelanguage.googleapis.com/v1beta/models?key={key}"
    with urllib.request.urlopen(url, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    names = []
    for m in data.get("models", []):
        methods = m.get("supportedGenerationMethods", [])
        if "generateContent" in methods:
            names.append(m["name"].replace("models/", ""))

    print(f"Доступно моделей с generateContent: {len(names)}\n")
    for name in sorted(names):
        if "flash" in name.lower() or "lite" in name.lower():
            print(f"  {name}")

    preferred = [
        "gemini-2.5-flash-lite",
        "gemini-2.5-flash",
        "gemini-2.0-flash-001",
    ]
    print("\nРекомендуемые для config.json:")
    for p in preferred:
        mark = "OK" if p in names else "нет"
        print(f"  {p} — {mark}")


if __name__ == "__main__":
    main()
