#!/usr/bin/env python3
"""Writes a copy of the MCP server's manifest stamped with a release version.

The in-tree manifest (tools/mcp-server/.mcp/server.json) keeps the placeholder version 0.0.0.
Two things need a real one: the NuGet package, which carries the manifest inside it
(scripts/pack-mcp-server.sh), and the MCP registry entry (publish-mcp-registry.yml).

Usage: scripts/stamp-mcp-manifest.py <version> <target>
"""
import json
import sys
from pathlib import Path

SOURCE = Path(__file__).resolve().parent.parent / "tools/mcp-server/.mcp/server.json"

if len(sys.argv) != 3:
    sys.exit("usage: stamp-mcp-manifest.py <version> <target>")
version, target = sys.argv[1:]

manifest = json.loads(SOURCE.read_text(encoding="utf-8"))
manifest["version"] = version
for package in manifest["packages"]:
    package["version"] = version
with open(target, "w", encoding="utf-8", newline="\n") as f:
    json.dump(manifest, f, indent=2)
    f.write("\n")
