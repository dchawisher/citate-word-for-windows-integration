#!/usr/bin/env bash

set -euo pipefail

script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
integration_dir="$(cd -- "$script_dir/.." && pwd)"
ps_script="$script_dir/test-inline-macro-word.ps1"
dll="$integration_dir/install/libzoteroWinWordIntegration_x64.dll"

if ! command -v wslpath >/dev/null 2>&1; then
	echo "wslpath is required; run this focused test from WSL on Windows." >&2
	exit 1
fi

powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass \
	-File "$(wslpath -w "$ps_script")" \
	-DllPath "$(wslpath -w "$dll")"
