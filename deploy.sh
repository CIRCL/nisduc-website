#!/bin/bash
# Build the Hugo site and deploy it.
# Usage: ./deploy.sh <deploy-user>
set -euo pipefail

if [ $# -ne 1 ] || [ -z "$1" ]; then
    echo "Usage: $0 <deploy-user>" >&2
    exit 1
fi

DEPLOY_USER="$1"
DEPLOY_HOST="cra.circl.lu"
DEPLOY_PATH="/var/www/html/nisduc/www.nisduc.eu/"

cd "$(dirname "$0")"

# Prefer the pinned Hugo from scripts/install-hugo.sh, fall back to PATH.
if [ -x .tools/hugo/hugo ]; then
    HUGO=.tools/hugo/hugo
else
    HUGO=hugo
fi

rm -rf public
"$HUGO" --panicOnWarning

rsync --include ".*" -v -rz --checksum public/ "${DEPLOY_USER}@${DEPLOY_HOST}:${DEPLOY_PATH}"
