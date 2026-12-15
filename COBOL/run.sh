#!/usr/bin/env bash
set -euo pipefail

if [[ $# -ne 1 || ! "$1" =~ ^[0-9]{3}$ ]]; then
    echo "Usage: $0 <sample-number: 001-300>" >&2
    exit 2
fi

sample_number=$1
sample_dir=$(
    find "$(cd "$(dirname "$0")" && pwd)" -mindepth 2 -maxdepth 2 -type d \
        -name "${sample_number}_*" -print -quit
)

if [[ -z "$sample_dir" ]]; then
    echo "Sample ${sample_number} was not found." >&2
    exit 1
fi

mapfile -t sources < <(
    find "$sample_dir" -maxdepth 1 -type f \
        \( -name '*.cbl' -o -name '*.cob' \) -print | sort
)

if [[ ${#sources[@]} -eq 0 ]]; then
    echo "No COBOL source (.cbl or .cob) found in: $sample_dir" >&2
    exit 1
fi

if [[ ${#sources[@]} -gt 1 ]]; then
    echo "Expected one COBOL source in $sample_dir; found ${#sources[@]}." >&2
    exit 1
fi

source_name=$(basename "${sources[0]}")
program_name="${source_name%.*}"

cd "$sample_dir"
if grep -Eiq '>>[[:space:]]*SOURCE[[:space:]]+FORMAT[[:space:]]+(FREE|IS[[:space:]]+FREE)' "$source_name"; then
    cobc -x -free -o "$program_name" "$source_name"
else
    cobc -x -o "$program_name" "$source_name"
fi
exec "./$program_name"
