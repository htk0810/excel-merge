"""n8n 흐름 두 개와 시험용 메일 계정 연결값을 만든다. 노드를 바꿀 때만 다시 돌린다."""
import json
from pathlib import Path

여기 = Path(__file__).resolve().parent / "흐름"


def 노드(이름, 종류, 판, x, y, 값, **더):
    return {"id": 이름, "name": 이름, "type": f"n8n-nodes-base.{종류}",
            "typeVersion": 판, "position": [x, y], "parameters": 값, **더}


def 호출(이름, 주소, x, y, 본문):
    return 노드(이름, "httpRequest", 4.2, x, y, {
        "method": "POST", "url": f"http://service:8090/{주소}", "sendBody": True, "specifyBody": "json",
        "jsonBody": 본문, "options": {"timeout": 120000}}, retryOnFail=True, maxTries=3, waitBetweenTries=2000)


def 나누기(x, y):
    return 노드("초안마다 나누기", "splitOut", 1, x, y, {"fieldToSplitOut": "drafts", "options": {}})


def 잇기(*쌍들):
    길 = {}
    for a, b in 쌍들:
        길.setdefault(a, {"main": [[]]})["main"][0].append({"node": b, "type": "main", "index": 0})
    return 길


def 저장(파일, 번호, 이름, 노드들, 길):
    흐름 = {"id": 번호, "name": 이름, "nodes": 노드들, "connections": 길, "active": False,
          "settings": {"executionOrder": "v1", "timezone": "Asia/Seoul"}}
    (여기 / 파일).write_text(json.dumps(흐름, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


첨부정리 = """// 메일 한 통을 연결 서버가 받는 모양으로 바꾼다
const 결과 = [];
for (const [i, item] of $input.all().entries()) {
  const attachments = [];
  for (const [key, file] of Object.entries(item.binary ?? {})) {
    const data = await this.helpers.getBinaryDataBuffer(i, key);
    attachments.push({ name: file.fileName ?? '', data: data.toString('base64') });
  }
  결과.push({ json: {
    message_id: item.json.messageId ?? '',
    from: item.json.from?.value?.[0]?.address ?? '',
    subject: item.json.subject ?? '',
    attachments,
  }, pairedItem: { item: i } });
}
return 결과;"""

초안본문 = "={{ JSON.stringify({ id: $json.id }) }}"
저장("receive.json", "excelReceive0001", "엑셀 취합 1. 메일 접수", [
    노드("새 메일 받기", "emailReadImap", 2.1, 0, 0, {
        "mailbox": "INBOX", "postProcessAction": "read", "format": "resolved",
        "dataPropertyAttachmentsPrefixName": "attachment_", "options": {}},
        credentials={"imap": {"id": "excelImap0000001", "name": "시험용 메일함"}}),
    노드("첨부파일 정리", "code", 2, 220, 0, {"jsCode": 첨부정리}),
    호출("작업 폴더에 저장", "receive", 440, 0, "={{ JSON.stringify($json) }}"),
    나누기(660, 0),
    호출("임시보관함에 초안", "draft", 880, 0, 초안본문),
], 잇기(("새 메일 받기", "첨부파일 정리"), ("첨부파일 정리", "작업 폴더에 저장"),
      ("작업 폴더에 저장", "초안마다 나누기"), ("초안마다 나누기", "임시보관함에 초안")))

저장("merge.json", "excelMerge000001", "엑셀 취합 2. 취합과 요청 초안", [
    노드("평일 18시", "scheduleTrigger", 1.2, 0, -100, {"rule": {"interval": [{"field": "cronExpression", "expression": "0 18 * * 1-5"}]}}),
    노드("지금 취합", "webhook", 2, 0, 100, {"httpMethod": "POST", "path": "merge", "responseMode": "lastNode",
                                      "responseData": "allEntries", "options": {}}, webhookId="excel-merge-now"),
    호출("바뀐 작업 취합", "merge", 220, 0, "{}"),
    나누기(440, 0),
    호출("임시보관함에 초안", "draft", 660, 0, 초안본문),
], 잇기(("평일 18시", "바뀐 작업 취합"), ("지금 취합", "바뀐 작업 취합"),
      ("바뀐 작업 취합", "초안마다 나누기"), ("초안마다 나누기", "임시보관함에 초안")))

(여기 / "credentials.json").write_text(json.dumps([{
    "id": "excelImap0000001", "name": "시험용 메일함", "type": "imap",
    "data": {"user": "manager", "password": "test-only", "host": "mail", "port": 3143, "secure": False}}],
    ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
