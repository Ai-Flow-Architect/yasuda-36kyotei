#!/usr/bin/env bash
# 竹の試し画面を Cloud Run（当方のGCP・本番とは別）へ載せる。今のブランチの中身を一時フォルダへ書き出して送る。
# 使い方: bash tools/demo_cloudrun/deploy.sh <鍵のJSON> <JSONの中の名前>
#   パスワードは画面の入口に使う（APP_PASSWORD）。ファイルから読み、画面にもログにも出さない。
# 止める: gcloud run services delete "$SERVICE" --region asia-northeast1 --project "$PROJECT"
set -eu
PROJECT="${DEMO_PROJECT:-ai-flow-architect-491801}"
SERVICE="${DEMO_SERVICE:-client-c-36kyotei-take-demo}"
REGION=asia-northeast1
KEYJSON="${1:?鍵のJSONを指定してください}"
KEYNAME="${2:?JSONの中の名前を指定してください}"
cd "$(dirname "$0")/../.."
WORK="$(mktemp -d)"
git archive HEAD | tar -x -C "$WORK"
cp tools/demo_cloudrun/Dockerfile "$WORK/Dockerfile"
printf '.git\ntests\ntest_output*\ndemo_data\n' > "$WORK/.dockerignore"
ENVF="$(mktemp)"
chmod 600 "$ENVF"
python3 -c 'import json,sys; v=json.load(open(sys.argv[1]))[sys.argv[2]]; open(sys.argv[3],"w").write("APP_PASSWORD: " + json.dumps(v) + "\n")' "$KEYJSON" "$KEYNAME" "$ENVF"
gcloud run deploy "$SERVICE" --project "$PROJECT" --region "$REGION" --source "$WORK" \
  --allow-unauthenticated --max-instances 1 --min-instances 0 --memory 2Gi --cpu 1 --timeout 900 \
  --env-vars-file "$ENVF" --quiet
rm -f "$ENVF"
gcloud run services describe "$SERVICE" --project "$PROJECT" --region "$REGION" --format "value(status.url)"
