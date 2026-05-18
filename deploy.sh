#!/bin/bash
# InfoHub GAS デプロイセットアップスクリプト
# 使い方: bash /mnt/c/Users/tyama/OneDrive/Claude/InfoHub/deploy.sh

source /home/futaroh/.nvm/nvm.sh
CLASP=/home/futaroh/.nvm/versions/node/v24.15.0/bin/clasp
PROJECT_DIR=/mnt/c/Users/tyama/OneDrive/Claude/InfoHub

# 1. ログイン確認
echo "=== clasp ログイン確認 ==="
"$CLASP" login 2>&1
if [ $? -ne 0 ]; then
  echo "ログインに失敗しました。"
  exit 1
fi

# 2. GAS プロジェクト作成
echo ""
echo "=== GAS プロジェクト作成 ==="
TMPDIR_CLASP=/tmp/clasp-infohub
mkdir -p "$TMPDIR_CLASP" && cd "$TMPDIR_CLASP"
"$CLASP" create --title InfoHub 2>&1
SCRIPT_ID=$(grep scriptId .clasp.json 2>/dev/null | sed 's/.*"scriptId": *"\([^"]*\)".*/\1/')

if [ -z "$SCRIPT_ID" ]; then
  echo "scriptId の取得に失敗しました。"
  exit 1
fi
echo "scriptId: $SCRIPT_ID"

# 3. プロジェクトの .clasp.json に scriptId を書き込む
echo ""
echo "=== .clasp.json を更新 ==="
cd "$PROJECT_DIR"
sed -i "s/\"scriptId\": \"[^\"]*\"/\"scriptId\": \"$SCRIPT_ID\"/" .clasp.json
echo "更新後の .clasp.json:"
cat .clasp.json

# 4. push
echo ""
echo "=== clasp push ==="
"$CLASP" push --force 2>&1

echo ""
echo "=== 完了 ==="
echo "次に GAS エディタでデプロイしてください:"
echo "https://script.google.com/home/projects/$SCRIPT_ID/edit"
