#!/usr/bin/env bash

set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
XML_ROOT="$(cd -- "$SCRIPT_DIR/.." && pwd)"
READER="$XML_ROOT/read_xml.py"

args=("--directory" "$SCRIPT_DIR")
while (($#)); do
    arg="$1"
    if [[ "$arg" != -* && -n "$arg" && "$arg" != /* ]]; then
        if [[ -e "$arg" ]]; then
            args+=("$arg")
        elif [[ -e "$SCRIPT_DIR/$arg" ]]; then
            args+=("$SCRIPT_DIR/$arg")
        elif [[ -e "$XML_ROOT/$arg" ]]; then
            args+=("$XML_ROOT/$arg")
        else
            args+=("$arg")
        fi
    else
        args+=("$arg")
    fi
    shift
done

python3 "$READER" "${args[@]}"
