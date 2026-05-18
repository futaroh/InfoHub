#!/bin/bash
# clasp push スクリプト（ログイン済み前提）
source /home/futaroh/.nvm/nvm.sh
CLASP=/home/futaroh/.nvm/versions/node/v24.15.0/bin/clasp
cd /mnt/c/Users/tyama/OneDrive/Claude/InfoHub
"$CLASP" push --force 2>&1
