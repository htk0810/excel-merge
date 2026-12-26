#!/bin/bash
# 가짜 메일 서버, 연결 서버, n8n을 켠다. Docker가 켜져 있어야 한다.
cd "$(dirname "$0")" || exit 1
docker info >/dev/null 2>&1 || { echo "Docker를 먼저 켜 주세요."; exit 1; }
if ! ls 작업/*/규칙.xlsx >/dev/null 2>&1; then
  mkdir -p 작업/비품/받은파일 && cp ../예시/비품/규칙.xlsx 작업/비품/
fi
docker compose build -q service || exit 1
HASH=$(cat 흐름/*.json | shasum | cut -c1-12)
if [ "$(cat 작업/.흐름지문 2>/dev/null)" != "$HASH" ] || ! docker volume inspect excel-merge-mail_n8n >/dev/null 2>&1; then
  echo "n8n 흐름을 새로 넣습니다. n8n 화면에서 직접 고친 내용이 있으면 저장소의 흐름으로 바뀝니다."
  docker compose stop n8n 2>/dev/null
  docker compose run --rm --no-deps -T --entrypoint sh n8n -c '
    n8n import:credentials --input=/flows/credentials.json || exit 1
    for f in /flows/[0-9]_*.json; do n8n import:workflow --input=$f || exit 1; done
    for f in /flows/[0-9]_*.json; do
      n8n publish:workflow --id=$(node -p "JSON.parse(require(\"fs\").readFileSync(\"$f\")).id") || exit 1
    done' >작업/.흐름넣기.log 2>&1 || { cat 작업/.흐름넣기.log; exit 1; }
  echo "$HASH" > 작업/.흐름지문
fi
docker compose up -d || exit 1
for _ in $(seq 60); do
  curl -sf localhost:5680/healthz/readiness >/dev/null && curl -sf localhost:8090 >/dev/null && break
  sleep 1
done
echo "현황:   http://localhost:8090/dashboard"
echo "메일함: http://localhost:8090"
echo "n8n:    http://localhost:5680"
echo "끄기:   docker compose -f \"$PWD/compose.yaml\" down   (가짜 메일함의 메일은 지워집니다)"
