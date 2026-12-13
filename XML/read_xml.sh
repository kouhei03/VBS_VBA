#!/usr/bin/env bash

set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
REPOSITORY_DIR="$(cd -- "$SCRIPT_DIR/.." && pwd)"

args=()
while (($#)); do
    arg="$1"
    if [[ "$arg" != -* && -n "$arg" && "$arg" != /* ]]; then
        if [[ -e "$arg" ]]; then
            args+=("$arg")
        elif [[ -e "$REPOSITORY_DIR/$arg" ]]; then
            args+=("$REPOSITORY_DIR/$arg")
        else
            args+=("$arg")
        fi
    else
        args+=("$arg")
    fi
    shift
done

python3 "$SCRIPT_DIR/read_xml.py" "${args[@]}"
