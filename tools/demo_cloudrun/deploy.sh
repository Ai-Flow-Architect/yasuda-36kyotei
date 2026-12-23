#!/usr/bin/env bash
# 竹の試し画面を Cloud Run（当方のGCP・本番とは別）へ載せる。今のブランチの中身を一時フォルダへ書き出して送る。
# 使い方: bash tools/demo_cloudrun/deploy.sh <鍵のJSON> <JSONの中の名前>
#   パスワードは画面の入口に使う（APP_PASSWORD）。ファイルから読み、画面にもログにも出さない。
#   載せ直しで今のパスワードを変えない時は <鍵のJSON> に keep と書く（鍵のファイルを読まない）
#   表を直接読む時: DEMO_SHEET_ID=<表のID> DEMO_SA=<読み取り専用のサービスアカウントのメール> を付ける
#   （画面にそのアカウントを付ける＝鍵のJSONはどこにも置かない。表はそのメールへ閲覧者で共有しておく）
# 止める: gcloud run services delete "$SERVICE" --region asia-northeast1 --project "$PROJECT"
set -eu
PROJECT="${DEMO_PROJECT:-ai-flow-architect-491801}"
SERVICE="${DEMO_SERVICE:-client-c-36kyotei-take-demo}"
REGION=asia-northeast1
KEYJSON="${1:?鍵のJSONを指定してください}"
KEYNAME="${2:-}"
cd "$(dirname "$0")/../.."
WORK="$(mktemp -d)"
git archive HEAD | tar -x -C "$WORK"
cp tools/demo_cloudrun/Dockerfile "$WORK/Dockerfile"
printf '.git\ntests\ntest_output*\ndemo_data\n' > "$WORK/.dockerignore"
ENVF="$(mktemp)"
chmod 600 "$ENVF"
EXTRA=()
ENVMODE=--env-vars-file
if [ "$KEYJSON" = keep ]; then
  ENVMODE=--update-env-vars   # 今の APP_PASSWORD は残し、下の値だけ足す・変える
  : > "$ENVF"
else
  [ -n "$KEYNAME" ] || { echo "JSONの中の名前を指定してください" >&2; exit 2; }
  python3 -c 'import json,sys; v=json.load(open(sys.argv[1]))[sys.argv[2]]; open(sys.argv[3],"w").write("APP_PASSWORD: " + json.dumps(v) + "\n")' "$KEYJSON" "$KEYNAME" "$ENVF"
fi
if [ -n "${DEMO_SHEET_ID:-}" ] && [ -n "${DEMO_SA:-}" ]; then
  EXTRA=(--service-account "$DEMO_SA")
  if [ "$ENVMODE" = --update-env-vars ]; then
    EXTRA+=(--update-env-vars "SCHEDULE_SHEET_ID=$DEMO_SHEET_ID,SCHEDULE_USE_RUNTIME_ACCOUNT=1")
  else
    printf 'SCHEDULE_SHEET_ID: "%s"\nSCHEDULE_USE_RUNTIME_ACCOUNT: "1"\n' "$DEMO_SHEET_ID" >> "$ENVF"
  fi
fi
ENVARGS=()
[ "$ENVMODE" = --env-vars-file ] && ENVARGS=(--env-vars-file "$ENVF")
gcloud run deploy "$SERVICE" --project "$PROJECT" --region "$REGION" --source "$WORK" \
  --allow-unauthenticated --max-instances 1 --min-instances 0 --memory 2Gi --cpu 1 --timeout 900 \
  "${ENVARGS[@]}" "${EXTRA[@]}" --quiet
rm -f "$ENVF"
gcloud run services describe "$SERVICE" --project "$PROJECT" --region "$REGION" --format "value(status.url)"
