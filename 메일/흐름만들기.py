"""n8n 흐름 일곱 개와 시험용 메일 계정 연결값을 만든다. 흐름을 바꿀 때만 다시 돌린다.

n8n 화면에서 고친 내용은 여기 반영되지 않는다. 흐름을 왜 이렇게 나눴는지는 docs/spec-메일연결.md 4번에 있다.
"""
import json
from pathlib import Path

여기 = Path(__file__).resolve().parent / "흐름"
공통, 오류 = "excelDraft000001", "excelError000001"


def 노드(이름, 종류, 판, x, y, 값, **더):
    return {"id": 이름, "name": 이름, "type": f"n8n-nodes-base.{종류}", "typeVersion": 판, "position": [x, y], "parameters": 값, **더}


def 메모(이름, x, y, 너비, 높이, 글, 색=7):
    return 노드(이름, "stickyNote", 1, x, y, {"content": 글, "width": 너비, "height": 높이, "color": 색})


def 호출(이름, 주소, x, y, 본문):
    return 노드(이름, "httpRequest", 4.2, x, y, {
        "method": "POST", "url": f"http://service:8090/{주소}", "sendBody": True, "specifyBody": "json",
        "jsonBody": 본문, "options": {"timeout": 120000}}, retryOnFail=True, maxTries=3, waitBetweenTries=2000)


def 초안저장(이름, x, y):
    return 노드(이름, "executeWorkflow", 1.2, x, y, {
        "workflowId": {"__rl": True, "mode": "id", "value": 공통},
        "workflowInputs": {"mappingMode": "defineBelow", "value": {}, "schema": []}, "options": {"waitForSubWorkflow": True}})


def 시각(이름, x, y, 식):
    return 노드(이름, "scheduleTrigger", 1.2, x, y, {"rule": {"interval": [{"field": "cronExpression", "expression": 식}]}})


def 주소호출(이름, 길, x, y):
    return 노드(이름, "webhook", 2, x, y, {"httpMethod": "POST", "path": 길, "responseMode": "onReceived",
                                    "options": {"responseData": "시작했습니다. 결과는 임시보관함에서 확인해 주세요."}}, webhookId=f"excel-{길}")


def 기준값(x, y, 이름, 값):
    return 노드("기준값", "set", 3.4, x, y, {"assignments": {"assignments": [
        {"id": 이름, "name": 이름, "value": 값, "type": "number"}]}, "options": {}})


def 조건(왼, 종류, 연산, 오른):
    return {"options": {"caseSensitive": True, "leftValue": "", "typeValidation": "strict", "version": 2}, "combinator": "and",
            "conditions": [{"id": f"{왼}{오른}", "leftValue": 왼, "rightValue": 오른, "operator": {"type": 종류, "operation": 연산}}]}


def 분기(이름, x, y, 갈래):
    return 노드(이름, "switch", 3.2, x, y, {"rules": {"values": [
        {"conditions": 조건(*c), "renameOutput": True, "outputKey": k} for k, c in 갈래]}, "options": {}})


def 표준비(이름, 표, x, y, 칸들):
    return 노드(이름, "dataTable", 1.1, x, y, {
        "resource": "table", "operation": "create", "tableName": 표,
        "columns": {"column": [{"name": k, "type": t} for k, t in 칸들]}, "options": {"createIfNotExists": True}}, executeOnce=True)


def 표쓰기(이름, 표, x, y, 칸들):
    return 노드(이름, "dataTable", 1.1, x, y, {
        "resource": "row", "operation": "insert", "dataTableId": {"__rl": True, "mode": "name", "value": 표},
        "columns": {"mappingMode": "defineBelow", "value": {k: 식 for k, _, 식 in 칸들}, "matchingColumns": [],
                    "schema": [{"id": k, "displayName": k, "required": False, "defaultMatch": False, "display": True,
                                "type": t, "canBeUsedToMatch": True} for k, t, _ in 칸들]}, "options": {}})


def 저장(파일, 번호, 이름, 노드들, *길들, **더설정):
    """길은 (출발, 도착) 또는 (출발, 도착, 출구 번호)."""
    길 = {}
    for a, b, *출구 in 길들:
        칸 = 길.setdefault(a, {"main": []})["main"]
        n = 출구[0] if 출구 else 0
        칸 += [[] for _ in range(n + 1 - len(칸))]
        칸[n].append({"node": b, "type": "main", "index": 0})
    이름들 = {n["name"] for n in 노드들}
    assert {x for g in 길들 for x in g[:2]} <= 이름들, 이름
    설정 = {"executionOrder": "v1", "timezone": "Asia/Seoul"} | ({} if 번호 in (공통, 오류) else {"errorWorkflow": 오류}) | 더설정
    (여기 / 파일).write_text(json.dumps({"id": 번호, "name": 이름, "nodes": 노드들, "connections": 길, "active": False, "settings": 설정},
                                   ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


# ── 공통. 초안 저장 ──
저장("0_draft.json", 공통, "엑셀 취합 공통. 초안 저장", [
    메모("설명", -40, -200, 700, 150, "## 초안을 임시보관함에 넣는 곳은 여기 하나\n다른 흐름이 모두 이 흐름을 부릅니다. 실패하면 세 번까지 다시 하고, 이미 넣은 초안은 연결 서버가 걸러 냅니다.\n**메일을 보내는 노드는 없습니다.**", 4),
    노드("다른 흐름이 부름", "executeWorkflowTrigger", 1.1, 0, 0, {"inputSource": "passthrough"}),
    노드("초안마다 나누기", "splitOut", 1, 240, 0, {"fieldToSplitOut": "drafts", "options": {}}),
    호출("임시보관함에 넣기", "draft", 480, 0, "={{ JSON.stringify({ id: $json.id }) }}"),
], ("다른 흐름이 부름", "초안마다 나누기"), ("초안마다 나누기", "임시보관함에 넣기"))

# ── 1. 메일 접수 ──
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
접수칸 = [("task", "string", "={{ $json.task }}"), ("sender", "string", "={{ $json.from }}"), ("files", "string", "={{ $json.files.join(', ') }}")]
저장("1_receive.json", "excelReceive0001", "엑셀 취합 1. 메일 접수", [
    메모("설명", -40, -260, 660, 170, "## 1. 받은 메일을 작업 폴더에 저장\n제목에 `[비품]`처럼 작업 이름이 있어야 제출 메일로 봅니다.\n같은 사람이 다시 보내면 새 파일로 바꾸고, 다른 사람의 파일은 덮어쓰지 않습니다.", 4),
    메모("분기 설명", 660, -260, 560, 170, "## 결과별로 갈 곳이 다름\n**저장함** → 이력만 남김\n**엑셀 없음** → 다시 보내 달라는 초안\n**제출 메일 아님** → 답장하지 않고 끝"),
    노드("새 메일 받기", "emailReadImap", 2.1, 0, 0, {
        "mailbox": "INBOX", "postProcessAction": "read", "format": "resolved",
        "dataPropertyAttachmentsPrefixName": "attachment_", "options": {}},
        credentials={"imap": {"id": "excelImap0000001", "name": "시험용 메일함"}}),
    노드("첨부파일 정리", "code", 2, 220, 0, {"jsCode": 첨부정리}),
    호출("작업 폴더에 저장", "receive", 440, 0, "={{ JSON.stringify($json) }}"),
    표준비("접수 이력표 준비", "접수 이력", 700, -60, [(k, t) for k, t, _ in 접수칸]),
    분기("접수 결과별로 나누기", 700, 140, [
        ("저장함", ("={{ $json.status }}", "string", "equals", "saved")),
        ("엑셀 없음", ("={{ $json.status }}", "string", "equals", "no_excel")),
        ("제출 메일 아님", ("={{ $json.status }}", "string", "equals", "ignored"))]),
    표쓰기("접수 이력 남기기", "접수 이력", 1000, 0, 접수칸),
    초안저장("재요청 초안 저장", 1000, 160),
    노드("답장하지 않고 끝", "noOp", 1, 1000, 320, {}),
], ("새 메일 받기", "첨부파일 정리"), ("첨부파일 정리", "작업 폴더에 저장"), ("작업 폴더에 저장", "접수 이력표 준비"),
    ("작업 폴더에 저장", "접수 결과별로 나누기"), ("접수 결과별로 나누기", "접수 이력 남기기", 0),
    ("접수 결과별로 나누기", "재요청 초안 저장", 1), ("접수 결과별로 나누기", "답장하지 않고 끝", 2))

# ── 2. 취합과 요청 초안 ──
취합칸 = [("task", "string"), ("status", "string"), ("files", "number"), ("rows", "number"), ("passed", "number"),
       ("to_check", "number"), ("unread", "number"), ("missing", "number"), ("ratio", "number")]
기준 = "={{ $('기준값').first().json.hold_limit }}"
저장("2_merge.json", "excelMerge000001", "엑셀 취합 2. 취합과 요청 초안", [
    메모("설명", -40, -300, 660, 140, "## 2. 바뀐 작업만 취합\n평일 18시에 돌고, 급하면 주소를 불러 바로 돌립니다.\n지난 취합 뒤에 파일이나 규칙이 바뀐 작업만 처리하므로 여러 번 불러도 초안이 늘지 않습니다.", 4),
    메모("보류 설명", 1000, 420, 760, 150, "## 확인할 행이 기준 이상이면 보류\n열 이름이나 계산식 하나만 틀려도 정상 행이 모두 오류가 됩니다. 이때 요청을 만들면 모든 부서에 잘못된 메일이 갈 수 있어, 담당자에게 규칙부터 보라고 알립니다.\n기준은 앞쪽 `기준값`에서 바꿉니다.", 3),
    시각("평일 18시", 0, -80, "0 18 * * 1-5"),
    주소호출("지금 취합", "merge", 0, 100),
    기준값(220, 0, "hold_limit", 50),
    호출("바뀐 작업 취합", "merge", 440, 0, "{}"),
    표준비("취합 이력표 준비", "취합 이력", 700, -220, 취합칸),
    노드("작업마다 나누기", "splitOut", 1, 700, 0, {"fieldToSplitOut": "tasks", "options": {}}),
    초안저장("지난번에 못 넣은 초안 저장", 700, 240),
    표쓰기("취합 이력 남기기", "취합 이력", 1040, -160, [(k, t, f"={{{{ $json.{k} }}}}") for k, t in 취합칸]),
    분기("요청할지 보류할지", 1040, 60, [
        ("규칙 오류", ("={{ $json.status }}", "string", "equals", "rule_error")),
        ("보류", ("={{ $json.ratio }}", "number", "gte", 기준)),
        ("요청", ("={{ $json.ratio }}", "number", "lt", 기준))]),
    초안저장("규칙 오류 알림 저장", 1340, -80),
    호출("요청 대신 보류 알림", "hold", 1340, 80, "={{ JSON.stringify({ task: $json.task, ratio: $json.ratio, limit: $('기준값').first().json.hold_limit }) }}"),
    초안저장("보류 알림 저장", 1580, 80),
    초안저장("요청과 요약 초안 저장", 1340, 230),
], ("평일 18시", "기준값"), ("지금 취합", "기준값"), ("기준값", "바뀐 작업 취합"),
    ("바뀐 작업 취합", "취합 이력표 준비"), ("바뀐 작업 취합", "작업마다 나누기"), ("바뀐 작업 취합", "지난번에 못 넣은 초안 저장"),
    ("작업마다 나누기", "취합 이력 남기기"), ("작업마다 나누기", "요청할지 보류할지"),
    ("요청할지 보류할지", "규칙 오류 알림 저장", 0), ("요청할지 보류할지", "요청 대신 보류 알림", 1), ("요청할지 보류할지", "요청과 요약 초안 저장", 2),
    ("요청 대신 보류 알림", "보류 알림 저장"))

# ── 3. 미제출 알림 ──
저장("3_remind.json", "excelRemind00001", "엑셀 취합 3. 미제출 알림", [
    메모("설명", -40, -300, 900, 150, "## 3. 아직 내지 않은 곳에 보낼 알림 초안\n`규칙.xlsx`의 제출처 시트에 이메일과 마감일을 적은 곳만 봅니다. 마감 전, 당일, 마감 뒤에 한 번씩, 많아야 세 번입니다.\n파일을 내면 다음부터 만들지 않습니다.", 4),
    시각("평일 10시", 0, -80, "0 10 * * 1-5"),
    주소호출("지금 확인", "remind", 0, 100),
    기준값(220, 0, "days_before", 1),
    호출("미제출한 곳 찾기", "remind", 440, 0, "={{ JSON.stringify({ days_before: $json.days_before }) }}"),
    초안저장("알림 초안 저장", 680, 0),
], ("평일 10시", "기준값"), ("지금 확인", "기준값"), ("기준값", "미제출한 곳 찾기"), ("미제출한 곳 찾기", "알림 초안 저장"))

# ── 4. 주간 보고 ──
보고글 = """// 같은 작업을 여러 번 취합하면 같은 행이 겹쳐 세어진다. 그래서 더하지 않고 작업마다 마지막 상태를 쓴다
const 작업들 = new Map();
for (const { json } of $input.all().sort((a, b) => new Date(a.json.createdAt) - new Date(b.json.createdAt))) {
  const 앞 = 작업들.get(json.task);
  작업들.set(json.task, { 처음: 앞?.처음 ?? json, 마지막: json, 횟수: (앞?.횟수 ?? 0) + 1 });
}
const 줄들 = [...작업들].map(([이름, { 처음, 마지막, 횟수 }]) => 마지막.status === 'rule_error'
  ? `[${이름}] 규칙 파일에 고칠 곳이 있어 취합이 멈춰 있습니다.`
  : `[${이름}] ${횟수}번 취합했습니다. 통과 ${마지막.passed}행, 확인할 행 ${처음.to_check} → ${마지막.to_check}행, 미제출 ${마지막.missing}곳`);
const 오늘 = $now.toFormat('yyyy-MM-dd');
return [{ json: { key: `주간보고/${오늘}`, subject: `엑셀 취합 주간 보고 (${오늘})`, body: `최근 7일 동안 취합한 작업입니다.\\n\\n${줄들.join('\\n')}\\n` } }];"""
저장("4_report.json", "excelReport00001", "엑셀 취합 4. 주간 보고", [
    메모("설명", -40, -300, 900, 150, "## 4. 최근 7일의 이력을 담당자에게\n`취합 이력` 표에 쌓인 건수로 만듭니다. 확인할 행이 처음보다 얼마나 줄었는지 작업별로 보여 줍니다.\n취합한 기록이 없는 주에는 만들지 않습니다.", 4),
    시각("금요일 17시", 0, -80, "0 17 * * 5"),
    주소호출("지금 보고", "report", 0, 100),
    노드("취합 이력 읽기", "dataTable", 1.1, 220, 0, {"resource": "row", "operation": "get", "dataTableId": {"__rl": True, "mode": "name", "value": "취합 이력"},
                                             "returnAll": True}, executeOnce=True),
    노드("최근 7일만", "filter", 2.2, 440, 0, {"conditions": 조건("={{ $json.createdAt }}", "dateTime", "after", "={{ $now.minus({ days: 7 }).toISO() }}")
                                        | {"options": {"caseSensitive": True, "leftValue": "", "typeValidation": "loose", "version": 2}}, "looseTypeValidation": True, "options": {}}),
    노드("작업별로 정리", "code", 2, 660, 0, {"jsCode": 보고글}),
    호출("보고 초안 준비", "notice", 880, 0, "={{ JSON.stringify($json) }}"),
    초안저장("보고 초안 저장", 1100, 0),
], ("금요일 17시", "취합 이력 읽기"), ("지금 보고", "취합 이력 읽기"), ("취합 이력 읽기", "최근 7일만"), ("최근 7일만", "작업별로 정리"),
    ("작업별로 정리", "보고 초안 준비"), ("보고 초안 준비", "보고 초안 저장"))

# ── 5. 오류 알림 ──
오류글 = """={{ JSON.stringify({
  key: `오류/${$('흐름이 실패함').first().json.execution?.id ?? $now.toISO()}`,
  subject: `[자동화 오류] ${$('흐름이 실패함').first().json.workflow.name}`,
  body: `멈춘 단계: ${$('흐름이 실패함').first().json.execution?.lastNodeExecuted ?? '시작할 때'}\\n이유: ${$('흐름이 실패함').first().json.execution?.error?.message ?? $('흐름이 실패함').first().json.trigger?.error?.message ?? '알 수 없음'}\\n\\nn8n의 Executions에서 실패한 실행을 열어 원인을 고친 뒤 다시 실행해 주세요.\\n`
}) }}"""
저장("5_error.json", 오류, "엑셀 취합 5. 오류 알림", [
    메모("설명", -40, -220, 900, 170, "## 5. 다른 흐름이 멈추면 담당자에게 알림\n1~4번의 설정에 오류 흐름으로 연결되어 있습니다. 연결 서버가 잠깐 꺼진 경우가 많아 30초 기다렸다가 알립니다.\n더 오래 꺼져 있으면 알림도 만들 수 없습니다. 그때 놓친 메일은 다음 취합 때 따로 알립니다.", 3),
    노드("흐름이 실패함", "errorTrigger", 1, 0, 0, {}),
    노드("30초 기다리기", "wait", 1.1, 220, 0, {"amount": 30, "unit": "seconds"}, webhookId="excel-error-wait"),
    호출("오류 초안 준비", "notice", 440, 0, 오류글),
    초안저장("오류 초안 저장", 660, 0),
], ("흐름이 실패함", "30초 기다리기"), ("30초 기다리기", "오류 초안 준비"), ("오류 초안 준비", "오류 초안 저장"))

# ── 6. 이력 내주기 ──
저장("6_history.json", "excelHistory0001", "엑셀 취합 6. 이력 내주기", [
    메모("설명", -40, -220, 800, 150, "## 6. 대시보드에 취합 이력 건네기\n대시보드를 열 때마다 연결 서버가 이 주소를 부릅니다. 읽기만 합니다.\n표가 아직 없으면 빈 표부터 만듭니다. 새로고침할 때마다 쌓이지 않도록 성공한 실행은 기록하지 않습니다.", 4),
    노드("대시보드가 부름", "webhook", 2, 0, 0, {"httpMethod": "GET", "path": "history", "responseMode": "lastNode", "responseData": "allEntries", "options": {}}, webhookId="excel-history"),
    표준비("취합 이력표 준비", "취합 이력", 240, 0, 취합칸),
    노드("취합 이력 모두 읽기", "dataTable", 1.1, 480, 0, {"resource": "row", "operation": "get", "dataTableId": {"__rl": True, "mode": "name", "value": "취합 이력"},
                                                "returnAll": True}, executeOnce=True, alwaysOutputData=True),
], ("대시보드가 부름", "취합 이력표 준비"), ("취합 이력표 준비", "취합 이력 모두 읽기"), saveDataSuccessExecution="none")

(여기 / "credentials.json").write_text(json.dumps([{
    "id": "excelImap0000001", "name": "시험용 메일함", "type": "imap",
    "data": {"user": "manager", "password": "test-only", "host": "mail", "port": 3143, "secure": False}}],
    ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
