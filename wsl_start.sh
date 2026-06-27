#!/usr/bin/env bash
cd "$(dirname "$0")"
export $(grep -v '^#' .env | tr -d '\r' | xargs)
/usr/local/go/bin/go run ./cmd/hive serve
