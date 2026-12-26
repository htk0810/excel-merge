"""예시/비품의 파일을 부서마다 다른 주소로 가짜 메일 서버에 보낸다. 실행: .venv/bin/python 메일/시험메일.py"""
import smtplib
from email.message import EmailMessage
from email.utils import make_msgid
from pathlib import Path

폴더 = Path(__file__).resolve().parent.parent / "예시" / "비품" / "받은파일"


def 보내기(보낸이, 제목, 첨부=()):
    메일 = EmailMessage()
    메일["From"], 메일["To"], 메일["Subject"] = 보낸이, "manager@example.test", 제목
    메일["Message-ID"] = make_msgid(domain="example.test")
    메일.set_content("파일 보냅니다.")
    for 이름, 내용 in 첨부:
        메일.add_attachment(내용, maintype="application", subtype="octet-stream", filename=이름)
    with smtplib.SMTP("127.0.0.1", 3025, timeout=10) as 서버:
        서버.send_message(메일)


if __name__ == "__main__":
    파일들 = sorted(폴더.glob("*.xlsx"))
    for i, f in enumerate(파일들, 1):
        보내기(f"dept{i}@example.test", f"[비품] {f.stem}", [(f.name, f.read_bytes())])
    보내기("forgot@example.test", "[비품] 물류팀 제출합니다")
    보내기("friend@example.test", "오늘 점심 어때요?", [("메뉴.xlsx", b"x")])
    print(f"메일 {len(파일들) + 2}통을 보냈습니다. http://localhost:8090 에서 볼 수 있습니다.")
