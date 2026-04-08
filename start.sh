#!/bin/bash
set -e

exec uvicorn app:app --host 0.0.0.0 --port "${PORT:-18080}"
