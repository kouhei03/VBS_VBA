#!/usr/bin/env sh
set -eu

cd "$(dirname "$0")"
cobc -x -free -o account_open_close ACCOUNT_OPEN_CLOSE.cbl
./account_open_close
