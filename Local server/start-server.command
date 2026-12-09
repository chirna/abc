#!/bin/sh
cd "$(dirname "$0")"
if ! command -v node >/dev/null 2>&1; then echo "Node.js is required to run this website. Install it from https://nodejs.org"; exit 1; fi
[ -d node_modules/mysql2 ] || npm install --no-audit --no-fund
node form-server.js
