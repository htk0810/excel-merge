#!/bin/bash
# 가짜 메일 서버, 연결 서버, n8n을 켠다. Docker가 켜져 있어야 한다.
cd "$(dirname "$0")" || exit 1
docker info >/dev/null 2>&1 || { echo "Docker를 먼저 켜 주세요."; exit 1; }
if ! ls 작업/*/규칙.xlsx >/dev/null 2>&1; then
  mkdir -p 작업/비품/받은파일 && cp ../예시/비품/규칙.xlsx 작업/비품/
fi
docker compose build -q service || exit 1
docker compose run --rm --no-deps -T --entrypoint sh n8n -c '
  [ -f ~/.n8n/excel-ready ] && exit 0
  echo "처음 실행이라 n8n 흐름을 넣습니다."
  n8n import:credentials --input=/flows/credentials.json &&
  n8n import:workflow --input=/flows/receive.json &&
  n8n import:workflow --input=/flows/merge.json &&
  n8n publish:workflow --id=excelReceive0001 &&
  n8n publish:workflow --id=excelMerge000001 && touch ~/.n8n/excel-ready' || exit 1
docker compose up -d || exit 1
for _ in $(seq 60); do
  curl -sf localhost:5680/healthz/readiness >/dev/null && curl -sf localhost:8090 >/dev/null && break
  sleep 1
done
echo "메일함: http://localhost:8090"
echo "n8n:    http://localhost:5680"
echo "끄기:   docker compose -f \"$PWD/compose.yaml\" down   (가짜 메일함의 메일은 지워집니다)"
