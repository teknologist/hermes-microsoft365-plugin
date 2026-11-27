#!/usr/bin/env python3
"""Smoke-test native plugin admission and dispatch on an isolated Hermes 0.23.4."""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import sysconfig
import tempfile
from pathlib import Path

PLUGIN_SOURCE = Path(__file__).resolve().parents[1] / "microsoft365"
MAILBOX = "a1b2c3d4-e5f6-4a7b-8c9d-0e1f2a3b4c5d"

PROBE = """
import importlib.metadata as metadata
import json
import os
from pathlib import Path

import hermes_bootstrap
from hermes_cli.plugins import discover_plugins, get_plugin_manager
from hermes_cli.version_info import get_version_info
from model_tools import handle_function_call
from tools.registry import registry

assert get_version_info().base_version == "0.23.4"
discover_plugins()
assert metadata.version("msgraph-sdk") == "1.64.0"
assert metadata.version("azure-identity") == "1.26.0"
home = Path(os.environ["HERMES_HOME"]).resolve()
plugin = get_plugin_manager()._plugins["microsoft365"]
assert plugin.enabled, plugin.error
assert Path(plugin.manifest.path).resolve() == home / "plugins" / "microsoft365", plugin.manifest.path

preflight = json.loads(handle_function_call("microsoft365_preflight", {}))
assert preflight["sdk_available"] is True, preflight
assert preflight["locally_ready"] is False, preflight
assert preflight["configuration_errors"] == [], preflight
assert preflight["selected_operations"] == ["outlook.search"], preflight

name = "microsoft365_outlook"
args = {"action": "search", "user_id": "deadbeef-0000-4000-8000-0000000000ff"}
blocked = json.loads(handle_function_call(name, args))
assert "outside the configured Outlook mailbox allowlist" in blocked["error"], blocked
direct = json.loads(registry.dispatch(name, args))
assert direct["error"] == "validation_error", direct
assert "outside the configured Outlook mailbox allowlist" in direct["message"], direct
print("Hermes 0.23.4: native admission, configured preflight and mailbox refusal passed")
"""


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("host_source", type=Path, help="local Hermes 0.23.4 checkout")
    source = parser.parse_args().host_source.resolve()
    with tempfile.TemporaryDirectory(prefix="hermes-m365-native-smoke-") as temp:
        home = Path(temp)
        hermes_home = home / ".hermes"
        shutil.copytree(PLUGIN_SOURCE, hermes_home / "plugins" / "microsoft365",
                        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        config = {"plugins": {"isolation": "in_process", "entries": {"microsoft365": {
            "settings": {
                "allowed_mailbox_ids": [MAILBOX],
                "capabilities": {"outlook": {"search": True}},
            },
        }}}}
        (hermes_home / "config.yaml").write_text(json.dumps(config), encoding="utf-8")
        # Pass no caller Hermes/Azure credentials or Python import paths into the host.
        env = {"HOME": temp, "HERMES_HOME": str(hermes_home), "PATH": os.environ["PATH"]}
        launcher = Path(sysconfig.get_path("scripts")) / "hermes"
        subprocess.run(
            [str(launcher), "plugins", "enable", "microsoft365", "--no-allow-tool-override"],
            cwd=source, env=env, check=True,
        )
        subprocess.run([sys.executable, "-c", PROBE], cwd=source, env=env, check=True)


if __name__ == "__main__":
    main()
