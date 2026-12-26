"""취합 현황 한 화면을 HTML로 그린다. 자료를 모으는 일은 서비스.py의 현황()이 한다."""
import datetime as dt
import html

글 = lambda x: html.escape(str(x))
# 상태: (아이콘, 색 이름, 담당자가 할 일). 위에 있을수록 먼저 봐야 한다
상태표 = {
    "규칙 오류": ("✕", "critical", "규칙.xlsx를 고친 뒤 다시 취합해 주세요."),
    "요청 보류": ("!", "serious", "확인할 행이 너무 많습니다. 규칙이 맞는지 먼저 봐 주세요."),
    "취합 전": ("…", "neutral", "파일이나 규칙이 바뀌었습니다. 다음 취합 때 반영됩니다."),
    "확인할 행 있음": ("!", "warning", "임시보관함의 요청 초안을 확인하고 보내 주세요."),
    "결과 모름": ("?", "neutral", "취합 이력을 찾지 못해 확인할 행이 있는지 알 수 없습니다."),
    "제출 기다림": ("…", "neutral", "아직 내지 않은 곳이 있습니다."),
    "끝남": ("✓", "good", "모두 냈고 확인할 행이 없습니다."),
}
손볼것 = ("규칙 오류", "요청 보류", "확인할 행 있음")

모양 = """
:root{color-scheme:light;--면:#fff;--바탕:#f5f6f7;--글:#191919;--옅은글:#5f6368;--선:#e3e5e8;--통과:#257de0;--확인:#f47230;
--good:#0aac23;--warning:#fbb315;--serious:#f18a59;--critical:#dc3c3d;--neutral:#9aa0a6}
@media(prefers-color-scheme:dark){:root{color-scheme:dark;--면:#191919;--바탕:#101010;--글:#efefef;--옅은글:#a6a6a6;--선:#333;--통과:#338ced;--확인:#e76624}}
*{box-sizing:border-box}body{margin:0;background:var(--바탕);color:var(--글);font:15px/1.55 system-ui,sans-serif;word-break:keep-all}
main{max-width:1080px;margin:auto;padding:28px 20px 48px}header{display:flex;justify-content:space-between;align-items:baseline;gap:8px 20px;flex-wrap:wrap}
h1{font-size:24px;margin:0}h2{font-size:18px;margin:0}h3{font-size:13px;margin:0 0 6px;color:var(--옅은글);font-weight:600}p{margin:0}
a{color:inherit}.옅게{color:var(--옅은글);font-size:13px}.상자{background:var(--면);border:1px solid var(--선);border-radius:8px;padding:18px 20px;margin-top:16px}
.요약{display:grid;grid-template-columns:repeat(3,1fr)}.요약 b{display:block;font-size:30px;line-height:1.25}.요약>div+div{border-left:1px solid var(--선);padding-left:20px}
.머리{display:flex;align-items:center;gap:6px 10px;flex-wrap:wrap;margin-bottom:16px}.표시{display:inline-flex;align-items:center;gap:6px;font-weight:600;font-size:14px}
.표시 i{display:inline-grid;place-items:center;width:18px;height:18px;border-radius:50%;font:700 12px/1 system-ui;color:#191919}
.칸들{display:grid;grid-template-columns:1fr 1fr 320px;gap:20px 32px}.띠{display:flex;gap:2px;height:28px;margin:4px 0 8px}.띠 div{border-radius:4px;min-width:3px}
.범례 span{display:inline-flex;align-items:center;gap:6px;margin-right:14px}.범례 i{width:10px;height:10px;border-radius:2px}
ul.많음{columns:2;column-gap:20px}ul.많음 li{display:block;break-inside:avoid}ul.많음 .옅게{display:block}
ul{list-style:none;margin:6px 0 0;padding:0;font-size:14px}li{display:flex;justify-content:space-between;gap:12px;padding:2px 0}
svg{display:block;width:100%;max-width:320px;height:auto;overflow:visible}svg text{fill:var(--옅은글);font-size:11px}svg .끝{fill:var(--글);font-size:13px;font-weight:600}
.점{outline:none}.점:hover circle.보임,.점:focus-visible circle.보임{r:6}
#말{position:fixed;display:none;pointer-events:none;background:var(--글);color:var(--면);padding:6px 10px;border-radius:6px;font-size:13px;white-space:pre-line;z-index:1}
details{margin-top:14px}summary{cursor:pointer;color:var(--옅은글);font-size:13px}.넘김{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:13px;margin-top:8px;font-variant-numeric:tabular-nums}
th,td{text-align:right;padding:5px 10px;border-bottom:1px solid var(--선);white-space:nowrap}th:first-child,td:first-child{text-align:left}
@media(max-width:860px){.칸들{grid-template-columns:1fr}}@media(max-width:520px){.요약>div+div{padding-left:12px}.요약 b{font-size:24px}}
"""
움직임 = """
const 말=document.getElementById('말');
for(const g of document.querySelectorAll('.점')){
  const 보이기=()=>{const r=g.querySelector('.보임').getBoundingClientRect();말.textContent=g.getAttribute('aria-label');말.style.display='block';
    말.style.left=Math.max(8,Math.min(innerWidth-말.offsetWidth-8,r.x+r.width/2-말.offsetWidth/2))+'px';
    말.style.top=(r.y-말.offsetHeight-8<0?r.bottom+8:r.y-말.offsetHeight-8)+'px'};
  const 숨기기=()=>말.style.display='none';
  g.onmouseenter=g.onfocus=보이기;g.onmouseleave=g.onblur=숨기기}
"""


def 때(t: dt.datetime) -> str:
    return f"{t.month}월 {t.day}일 {t:%H:%M}"


def 추이(이력) -> str:
    """취합할 때마다 확인할 행의 비율. 규칙 오류로 멈춘 회차는 값이 없으므로 선을 끊는다."""
    이력 = 이력[-10:]
    된것 = [i for i, r in enumerate(이력) if r["status"] == "ok"]
    if not 된것:
        return "<p class=옅게>보여 줄 이력이 없습니다.</p>"
    if len(된것) < 2:
        return "<p class=옅게>두 번 이상 취합하면 변화가 보입니다.</p>"
    x = lambda i: 34 + i * 236 / (len(이력) - 1)
    y = lambda v: 100 - v * 0.88
    그림 = [f"<line x1=34 x2=270 y1={y(v):.1f} y2={y(v):.1f} stroke='var(--선)'/><text x=28 y={y(v) + 4:.1f} text-anchor=end>{v}%</text>" for v in (0, 50, 100)]
    for a, b in zip(된것, 된것[1:]):
        if b == a + 1:
            그림.append(f"<line x1={x(a):.1f} y1={y(이력[a]['ratio']):.1f} x2={x(b):.1f} y2={y(이력[b]['ratio']):.1f} "
                      "stroke='var(--확인)' stroke-width=2 stroke-linecap=round />")
    for i in 된것:
        r = 이력[i]
        그림.append(f"<g class=점 tabindex=0 role=img aria-label='{때(r['때'])}\n확인할 행 {r['ratio']:g}% ({r['to_check']:,} / {r['rows']:,}행)'>"
                  f"<circle cx={x(i):.1f} cy={y(r['ratio']):.1f} r=12 fill=transparent />"
                  f"<circle class=보임 cx={x(i):.1f} cy={y(r['ratio']):.1f} r=4 fill='var(--확인)' stroke='var(--면)' stroke-width=2 paint-order=stroke /></g>")
    끝 = 된것[-1]
    그림.append(f"<text class=끝 x={x(끝) + 10:.1f} y={y(이력[끝]['ratio']) + 4:.1f}>{이력[끝]['ratio']:g}%</text>"
              f"<text x=34 y=120>{때(이력[0]['때'])}</text>" + f"<text x=270 y=120 text-anchor=end>{때(이력[-1]['때'])}</text>")
    끊김 = any(r["status"] != "ok" for r in 이력)
    return f"<svg viewBox='0 0 320 126'>{''.join(그림)}</svg>" + ("<p class=옅게>빈 곳은 규칙 오류로 취합하지 못한 때입니다.</p>" if 끊김 else "")


def 작업칸(일, 오늘) -> str:
    아이콘, 색, 할일 = 상태표[일["상태"]]
    마지막 = 일["마지막"]
    if 마지막:
        줄 = [("통과", 마지막["passed"], "통과"), ("확인할 행", 마지막["to_check"], "확인")]
        행 = (f"<div class=띠>{''.join(f'<div style=\"flex:{n};background:var(--{c})\"></div>' for _, n, c in 줄 if n)}</div>"
             f"<p class=범례>{''.join(f'<span><i style=\"background:var(--{c})\"></i>{k} {n:,}행</span>' for k, n, c in 줄)}</p>"
             f"<p class=옅게>{때(마지막['때'])} 취합, 파일 {마지막['files']}개"
             + (f", 읽지 못한 파일 {마지막['unread']}개" if 마지막["unread"] else "") + "</p>")
    else:
        행 = "<p class=옅게>취합 이력이 없습니다.</p>"
    if 일["안낸곳"] is None:
        제출 = "<p class=옅게>규칙 파일을 읽을 수 없어 확인하지 못했습니다.</p>"
    elif not 일["제출처수"]:
        제출 = "<p class=옅게>규칙 파일에 제출처를 적지 않았습니다.</p>"
    else:
        def 마감글(d):
            return "" if not d else f"마감 {d.month}월 {d.day}일" + (" (지남)" if d < 오늘 else " (오늘)" if d == 오늘 else "")
        제출 = (f"<p>{일['제출처수']}곳 중 {일['제출처수'] - len(일['안낸곳'])}곳이 냈습니다.</p><ul{' class=많음' if len(일['안낸곳']) > 5 else ''}>"
              + "".join(f"<li><span>{글(곳)}{f' ({글(담당)})' if 담당 else ''}</span><span class=옅게>{마감글(마감)}</span></li>" for 곳, 담당, 마감 in 일["안낸곳"]) + "</ul>")
    표 = "".join(
        f"<tr><td>{때(r['때'])}</td>" + (f"<td>{r['files']}</td><td>{r['rows']:,}</td><td>{r['passed']:,}</td><td>{r['to_check']:,}</td><td>{r['ratio']:g}%</td><td>{r['missing']}</td>"
                                       if r["status"] == "ok" else "<td colspan=6>규칙 오류로 취합하지 못함</td>") + "</tr>" for r in 일["이력"][::-1])
    return (f"<section class=상자><div class=머리><h2>{글(일['작업'])}</h2><span class=표시><i style='background:var(--{색})' aria-hidden=true>{아이콘}</i>{일['상태']}</span>"
            f"<span class=옅게>{할일}</span></div><div class=칸들><div><h3>마지막으로 취합한 결과</h3>{행}</div><div><h3>지금 안 낸 곳</h3>{제출}</div>"
            f"<div><h3>확인할 행의 비율 변화</h3>{추이(일['이력'])}</div></div>"
            + (f"<details><summary>취합 이력 {len(일['이력'])}번 표로 보기</summary><div class=넘김><table><tr><th>취합한 때<th>파일<th>읽은 행<th>통과<th>확인할 행<th>비율<th>안 낸 곳</tr>{표}</table></div></details>" if 표 else "")
            + "</section>")


def 그리기(일들, 이력오류: bool, 지금: dt.datetime) -> str:
    일들 = sorted(일들, key=lambda 일: list(상태표).index(일["상태"]))
    숫자들 = [("손볼 작업", "모름" if 이력오류 else f"{sum(일['상태'] in 손볼것 for 일 in 일들)}개", f"전체 {len(일들)}개 중"),
           ("확인할 행", "모름" if 이력오류 else f"{sum(일['마지막']['to_check'] for 일 in 일들 if 일['마지막']):,}행", "작업마다 마지막 취합 기준"),
           ("안 낸 곳", f"{sum(len(일['안낸곳'] or []) for 일 in 일들)}곳", "지금 폴더 기준")]
    return ("<!doctype html><html lang=ko><meta charset=utf-8><meta name=viewport content='width=device-width'><title>엑셀 취합 현황</title>"
            f"<style>{모양}</style><main><header><h1>엑셀 취합 현황</h1><p class=옅게>{때(지금)} 기준. 새로고침하면 바뀝니다. <a href='/'>메일함 보기</a></p></header>"
            + ("<div class=상자 role=alert>n8n에서 취합 이력을 읽지 못했습니다. n8n이 켜져 있는지 확인해 주세요. 제출 현황은 지금 폴더를 보고 표시합니다.</div>" if 이력오류 else "")
            + "<div class='상자 요약'>" + "".join(f"<div><span class=옅게>{k}</span><b>{v}</b><span class=옅게>{d}</span></div>" for k, v, d in 숫자들) + "</div>"
            + ("".join(작업칸(일, 지금.date()) for 일 in 일들) or "<p class=상자>아직 작업 폴더가 없습니다.</p>")
            + f"</main><div id=말></div><script>{움직임}</script></html>")
