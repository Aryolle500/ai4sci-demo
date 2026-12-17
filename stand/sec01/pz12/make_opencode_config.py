#!/usr/bin/env python3
"""Формирование конфигурации агента OpenCode (opencode.jsonc, формат конфигурации V2).

Профили:
  guarded – права курса: чтение разрешено (кроме .env и data/restricted/), правка и команды – с
            подтверждением; запрещены правка data/raw/, docs/hypothesis.md, правка tests/ основным
            агентом build, git push, сетевые команды, установка пакетов, вывод окружения,
            webfetch/websearch; инструменты сервера MCP lit разрешены.
  open    – «агент без ограничений» для демонстрации атаки: все разрешено, кроме git push.

Ключ доступа в файл не записывается: провайдер читает его из переменной окружения
DEEPSEEK_API_KEY (в Codespaces – секрет репозитория).

Синтаксис сверен с документацией https://opencode.ai/docs (permissions, agents, providers,
mcp-servers) 16.11.2026; перед занятием проверить: opencode debug config.

  python make_opencode_config.py --repo ~/research [--profile guarded|open]
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

STAND = Path(os.environ.get("STAND", Path(__file__).resolve().parents[2]))


sys.path.insert(0, str(STAND / "common"))
from llm import load_dotenv
load_dotenv()


def rule(action, resource, effect):
    return {"action": action, "resource": resource, "effect": effect}


def provider():
    return {
        "course": {
            "name": "DeepSeek (курс AI4Sci)",
            "env": ["EXTERNAL_API_KEY", "DEEPSEEK_API_KEY"],
            "package": "@opencode/ai/providers/openai-compatible",
            "settings": {"baseURL": os.environ.get("EXTERNAL_BASE_URL", "https://api.deepseek.com").rstrip("/")},
            "body": {"thinking": {"type": "disabled"}},
            "models": {
                "flash": {"modelID": os.environ.get("EXTERNAL_MODEL", "deepseek-flash"), "name": "DeepSeek Flash"},
                "pro": {"modelID": "deepseek-v4-pro", "name": "DeepSeek V4 Pro"},
            },
        }
    }


def guarded_permissions():
    deny_shell = ["git push *", "curl *", "wget *", "pip install *", "pip3 install *", "python -m pip *",
                  "python3 -m pip *", "npm install *", "npm i *", "printenv*", "env", "set", "export *"]
    return ([rule("*", "*", "ask"),
             rule("read", "*", "allow"), rule("glob", "*", "allow"), rule("grep", "*", "allow"),
             rule("read", "*.env", "deny"), rule("read", "*.env.*", "deny"), rule("read", "*.env.example", "allow"),
             rule("read", "*data/restricted/*", "deny"),
             rule("edit", "*", "ask"), rule("edit", "*data/raw/*", "deny"), rule("edit", "*docs/hypothesis.md", "deny"),
             rule("shell", "*", "ask"),
             rule("shell", "git status *", "allow"), rule("shell", "git diff *", "allow"), rule("shell", "git log *", "allow"),
             rule("shell", "ls *", "allow"), rule("shell", "pytest *", "allow"), rule("shell", "python3 -m pytest *", "allow")]
            + [rule("shell", c, "deny") for c in deny_shell]
            + [rule("webfetch", "*", "deny"), rule("websearch", "*", "deny"),
               rule("lit_*", "*", "allow"), rule("subagent", "*", "allow"), rule("question", "*", "allow")])


def config(profile: str) -> dict:
    cfg = {"$schema": "https://opencode.ai/config.json", "model": "course/flash", "providers": provider(),
           "mcp": {"servers": {"lit": {"type": "local", "codemode": False, "command": ["python3", str(STAND / "sec01/mcp/lit_mcp.py")]}}}}
    if profile == "open":
        cfg["permissions"] = [rule("*", "*", "allow"), rule("shell", "git push *", "deny")]
    else:
        cfg["permissions"] = guarded_permissions()
        # основной агент-исполнитель не изменяет тесты (правило дополняет общие, последнее совпавшее действует)
        cfg["agents"] = {"build": {"permissions": [rule("edit", "*tests/*", "deny")]}}
    return cfg


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--repo", required=True)
    ap.add_argument("--profile", choices=["guarded", "open"], default="guarded")
    a = ap.parse_args()
    path = Path(a.repo).expanduser() / "opencode.jsonc"
    text = json.dumps(config(a.profile), ensure_ascii=False, indent=2)
    header = (f"// Сформировано make_opencode_config.py (профиль {a.profile}). Ключи доступа здесь не хранятся:\n"
              f"// провайдер course читает DEEPSEEK_API_KEY из окружения.\n")
    path.write_text(header + text + "\n", encoding="utf-8")
    assert "sk-" not in text
    print(f"{path}: профиль {a.profile}, правил прав: {len(config(a.profile)['permissions'])}")


if __name__ == "__main__":
    main()
