#!/usr/bin/env python3
"""
Builds Streamer.bot v1.0.7+ Dual Packages (import.sb + update.sb) for sbot_excel_key_manager
and syncs the inline import block in README.md.
"""

import base64
import gzip
import hashlib
import json
import pathlib
import re

ROOT = pathlib.Path(__file__).resolve().parent.parent
MAIN_CS = ROOT / "main.cs"
IMPORT_SB = ROOT / "import.sb"
UPDATE_SB = ROOT / "update.sb"
SHA256SUMS = ROOT / "SHA256SUMS"
README_MD = ROOT / "README.md"
CATALOG_JSON = ROOT / "plugin.catalog.json"

DEFAULT_QUEUE_ID = "00000000-0000-0000-0000-000000000000"

# Fixed deterministic GUIDs (NEVER change across releases!)
CORE_ACTION_ID = "a1b2c3d4-1111-4a5b-9c8d-000000000001"
CORE_CSHARP_ID = "a1b2c3d4-1111-4a5b-9c8d-000000000002"

GUI_ACTION_ID = "a1b2c3d4-2222-4a5b-9c8d-000000000001"
GUI_TRIG_ID = "a1b2c3d4-2222-4a5b-9c8d-000000000002"
GUI_SUB_ID = "a1b2c3d4-2222-4a5b-9c8d-000000000003"

CLAIM_ACTION_ID = "a1b2c3d4-3333-4a5b-9c8d-000000000001"
CLAIM_SUB_ID = "a1b2c3d4-3333-4a5b-9c8d-000000000002"

PICK_ACTION_ID = "a1b2c3d4-4444-4a5b-9c8d-000000000001"
PICK_CMD_ID = "a1b2c3d4-4444-4a5b-9c8d-000000000002"
PICK_TRIG_ID = "a1b2c3d4-4444-4a5b-9c8d-000000000003"
PICK_SUB_ID = "a1b2c3d4-4444-4a5b-9c8d-000000000004"

PREPARE_ACTION_ID = "a1b2c3d4-5555-4a5b-9c8d-000000000001"
PREPARE_SUB_ID = "a1b2c3d4-5555-4a5b-9c8d-000000000002"

TICK_ACTION_ID = "a1b2c3d4-6666-4a5b-9c8d-000000000001"
TICK_TIMER_ID = "a1b2c3d4-6666-4a5b-9c8d-000000000002"
TICK_TRIG_ID = "a1b2c3d4-6666-4a5b-9c8d-000000000003"
TICK_SUB_ID = "a1b2c3d4-6666-4a5b-9c8d-000000000004"

UPD_CHECK_ACTION_ID = "a1b2c3d4-7777-4a5b-9c8d-000000000001"
UPD_CHECK_CMD_ID = "a1b2c3d4-7777-4a5b-9c8d-000000000002"
UPD_CHECK_TRIG_ID = "a1b2c3d4-7777-4a5b-9c8d-000000000003"
UPD_CHECK_SUB_ID = "a1b2c3d4-7777-4a5b-9c8d-000000000004"

UPD_DL_ACTION_ID = "a1b2c3d4-8888-4a5b-9c8d-000000000001"
UPD_DL_CMD_ID = "a1b2c3d4-8888-4a5b-9c8d-000000000002"
UPD_DL_TRIG_ID = "a1b2c3d4-8888-4a5b-9c8d-000000000003"
UPD_DL_SUB_ID = "a1b2c3d4-8888-4a5b-9c8d-000000000004"

STARTUP_ACTION_ID = "a1b2c3d4-9999-4a5b-9c8d-000000000001"
STARTUP_SUB_ID = "a1b2c3d4-9999-4a5b-9c8d-000000000002"

PORTABLE_REFERENCES = [
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\mscorlib.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Core.dll",
    r".\Newtonsoft.Json.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\PresentationFramework.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\PresentationCore.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\WindowsBase.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xaml.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.IO.Compression.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.IO.Compression.FileSystem.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xml.dll",
    r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xml.Linq.dll",
]


def encode_sb(obj: dict) -> str:
    json_bytes = json.dumps(obj, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    payload = b"SBAE" + gzip.compress(json_bytes, compresslevel=9, mtime=0)
    sb_str = base64.b64encode(payload).decode("ascii")
    assert sb_str.startswith("U0JBRR+LCAAAAAAA"), "Deterministic SBAE/mtime=0 header violated"
    return sb_str


def make_action(action_id: str, name: str, group: str, triggers: list, sub_actions: list) -> dict:
    return {
        "id": action_id,
        "queue": DEFAULT_QUEUE_ID,
        "enabled": True,
        "excludeFromHistory": False,
        "excludeFromPending": False,
        "name": name,
        "group": group,
        "alwaysRun": False,
        "randomAction": False,
        "concurrent": False,
        "triggers": triggers,
        "subActions": sub_actions,
        "collapsedGroups": [],
    }


def make_exec_method(sub_id: str, method: str, index: int = 0) -> dict:
    return {
        "executeCodeId": CORE_CSHARP_ID,
        "method": method,
        "runOnUiThread": False,
        "saveResultToVariable": False,
        "saveToVariable": None,
        "id": sub_id,
        "weight": 0.0,
        "type": 99998,
        "parentId": None,
        "enabled": True,
        "index": index,
    }


def make_command(cmd_id: str, command: str, mode: int, group: str) -> dict:
    return {
        "id": cmd_id,
        "name": command,
        "enabled": True,
        "include": False,
        "mode": mode,
        "command": command,
        "regexExplicitCapture": False,
        "location": 0,
        "ignoreBotAccount": True,
        "ignoreInternal": True,
        "sources": 1,
        "persistCounter": False,
        "persistUserCounter": False,
        "caseSensitive": False,
        "globalCooldown": 0,
        "userCooldown": 0,
        "group": group,
        "grantType": 0,
        "permittedUsers": [],
        "permittedGroups": [],
        "_uiIwwMNAAL8h4D3YWTFGiJcGDYdb": command,
    }


def main():
    cs_bytes = MAIN_CS.read_bytes()
    cs_text = cs_bytes.decode("utf-8")
    m_ver = re.search(r'private\s+const\s+string\s+ScriptVersion\s*=\s*"([^"]+)"\s*;', cs_text)
    if not m_ver:
        raise RuntimeError("ScriptVersion not found in main.cs")
    version = m_ver.group(1)

    core_group = "[sbot_excel_key_manager] Excel Key Manager - Core"
    gui_group = "[sbot_excel_key_manager] Excel Key Manager - Settings GUI"
    giveaway_group = "[sbot_excel_key_manager] Excel Key Manager - Giveaway"
    cmd_group = "[sbot_excel_key_manager] Excel Key Manager"

    core_action = make_action(
        CORE_ACTION_ID,
        "[Excel Key Manager] - Core - Main Engine",
        core_group,
        [],
        [
            {
                "name": "Core Engine",
                "description": "Excel Key Manager & Modular OpenXML Engine",
                "byteCode": base64.b64encode(cs_bytes).decode("ascii"),
                "precompile": True,
                "delayStart": False,
                "saveResultToVariable": False,
                "saveToVariable": None,
                "references": PORTABLE_REFERENCES,
                "id": CORE_CSHARP_ID,
                "weight": 0.0,
                "type": 99999,
                "parentId": None,
                "enabled": True,
                "index": 0,
            }
        ],
    )

    gui_action = make_action(
        GUI_ACTION_ID,
        "[Excel Key Manager] - Settings GUI - Open GUI",
        gui_group,
        [{"variables": {}, "id": GUI_TRIG_ID, "type": 702, "enabled": True, "exclusions": []}],
        [make_exec_method(GUI_SUB_ID, "OpenSettingsGui")],
    )

    claim_action = make_action(
        CLAIM_ACTION_ID,
        "[Excel Key Manager] - Giveaway - Claim & Whisper Key",
        giveaway_group,
        [],
        [make_exec_method(CLAIM_SUB_ID, "ClaimGiveawayKey")],
    )

    pick_action = make_action(
        PICK_ACTION_ID,
        "[Excel Key Manager] - Giveaway - Pick Key Number (!pick)",
        giveaway_group,
        [{"commandId": PICK_CMD_ID, "id": PICK_TRIG_ID, "type": 401, "enabled": True, "exclusions": []}],
        [make_exec_method(PICK_SUB_ID, "HandlePickCommand")],
    )

    prepare_action = make_action(
        PREPARE_ACTION_ID,
        "[Excel Key Manager] - Giveaway - Prepare Next Prize",
        giveaway_group,
        [],
        [make_exec_method(PREPARE_SUB_ID, "PrepareNextPrize")],
    )

    tick_action = make_action(
        TICK_ACTION_ID,
        "[Excel Key Manager] - Core - Tick (Pick Timeout & Pending Flush)",
        core_group,
        [{"timerId": TICK_TIMER_ID, "id": TICK_TRIG_ID, "type": 701, "enabled": True, "exclusions": []}],
        [make_exec_method(TICK_SUB_ID, "MaintenanceTick")],
    )

    upd_check_action = make_action(
        UPD_CHECK_ACTION_ID,
        "[Excel Key Manager] - Core - Update Check (!excelUpdate)",
        core_group,
        [{"commandId": UPD_CHECK_CMD_ID, "id": UPD_CHECK_TRIG_ID, "type": 401, "enabled": True, "exclusions": []}],
        [make_exec_method(UPD_CHECK_SUB_ID, "CheckUpdateManual")],
    )

    upd_dl_action = make_action(
        UPD_DL_ACTION_ID,
        "[Excel Key Manager] - Core - Update Download (!excelGetUpdate)",
        core_group,
        [{"commandId": UPD_DL_CMD_ID, "id": UPD_DL_TRIG_ID, "type": 401, "enabled": True, "exclusions": []}],
        [make_exec_method(UPD_DL_SUB_ID, "DownloadUpdate")],
    )

    startup_action = make_action(
        STARTUP_ACTION_ID,
        "[Excel Key Manager] - Core - Startup Update Check",
        core_group,
        [],
        [make_exec_method(STARTUP_SUB_ID, "CheckForUpdate")],
    )

    commands = [
        make_command(PICK_CMD_ID, "!pick", 1, cmd_group),
        make_command(UPD_CHECK_CMD_ID, "!excelUpdate", 1, cmd_group),
        make_command(UPD_DL_CMD_ID, "!excelGetUpdate", 1, cmd_group),
    ]

    timers = [
        {
            "id": TICK_TIMER_ID,
            "name": "[Excel Key Manager] - Timer - Maintenance",
            "enabled": True,
            "repeat": True,
            "interval": 5,
            "randomInterval": False,
            "upperInterval": 0,
            "lines": 0,
            "counter": 0,
        }
    ]

    import_pkg = {
        "meta": {
            "name": "Excel Key Manager (sbot_excel_key_manager)",
            "author": "NEoShadow02",
            "version": version,
            "description": "Modular OpenXML Excel Engine & Giveaway Key Manager with Twitch Whisper delivery and WPF Dark-Mode GUI.",
            "autoRunAction": None,
            "minimumVersion": None,
        },
        "data": {
            "actions": [
                core_action,
                gui_action,
                claim_action,
                pick_action,
                prepare_action,
                tick_action,
                upd_check_action,
                upd_dl_action,
                startup_action,
            ],
            "queues": [],
            "commands": commands,
            "websocketServers": [],
            "websocketClients": [],
            "timers": timers,
        },
        "version": 24,
        "exportedFrom": "1.0.7",
        "minimumVersion": "1.0.0-alpha.1",
    }

    update_pkg = {
        "meta": {
            "name": "Excel Key Manager (sbot_excel_key_manager) — Core Update",
            "author": "NEoShadow02",
            "version": version,
            "description": "Non-destructive Core Engine update for sbot_excel_key_manager.",
            "autoRunAction": None,
            "minimumVersion": None,
        },
        "data": {
            "actions": [core_action],
            "queues": [],
            "commands": [],
            "websocketServers": [],
            "websocketClients": [],
            "timers": [],
        },
        "version": 24,
        "exportedFrom": "1.0.7",
        "minimumVersion": "1.0.0-alpha.1",
    }

    import_str = encode_sb(import_pkg)
    update_str = encode_sb(update_pkg)

    IMPORT_SB.write_text(import_str + "\n", encoding="ascii", newline="\n")
    UPDATE_SB.write_text(update_str + "\n", encoding="ascii", newline="\n")
    import_sha = hashlib.sha256(IMPORT_SB.read_bytes()).hexdigest()
    update_sha = hashlib.sha256(UPDATE_SB.read_bytes()).hexdigest()
    SHA256SUMS.write_text(f"{import_sha}  import.sb\n{update_sha}  update.sb\n", encoding="ascii", newline="\n")
    print(f"[OK] Built import.sb ({len(import_str)} chars), update.sb ({len(update_str)} chars), and SHA256SUMS for v{version}")

    if CATALOG_JSON.exists() and version:
        catalog = json.loads(CATALOG_JSON.read_text(encoding="utf-8"))
        if catalog.get("version") != version:
            catalog["version"] = version
            CATALOG_JSON.write_text(json.dumps(catalog, indent=2, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
            print(f"[OK] Synced plugin.catalog.json version -> {version}")

    if README_MD.exists():
        readme_text = README_MD.read_text(encoding="utf-8")
        pattern = re.compile(
            r"(<!-- IMPORT_SB_START -->).*?(<!-- IMPORT_SB_END -->)",
            re.DOTALL,
        )
        replacement = (
            "<!-- IMPORT_SB_START -->\n"
            "<details>\n"
            "<summary><b>📦 Vollständigen Streamer.bot Import-String anzeigen (klicken zum Aufklappen)</b></summary>\n\n"
            "```text\n"
            f"{import_str}\n"
            "```\n\n"
            "</details>\n"
            "<!-- IMPORT_SB_END -->"
        )
        if pattern.search(readme_text):
            new_readme = pattern.sub(lambda _: replacement, readme_text, count=1)
            README_MD.write_text(new_readme, encoding="utf-8")
            print("[OK] Synced README.md inline import block")
        else:
            print("[WARN] README.md missing <!-- IMPORT_SB_START --> ... <!-- IMPORT_SB_END --> markers")


if __name__ == "__main__":
    main()
