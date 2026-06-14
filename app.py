import streamlit as st
import json, re, time, io
from pathlib import Path

import anthropic
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ── 상수 ──────────────────────────────────────────────────────
CATS = [
    ("ai",    "AI 자동화 업무 20"),
    ("sales", "매출증대.안정 10"),
    ("eff",   "효율성.비용절감 10"),
    ("grow",  "나의 성장 소통  20"),
    ("self",  "자기개발  40"),
]
QUESTIONS = [
    ("q1", "지난기간\n나의성과는?"),
    ("q2", "타인의 성과에\n내가 기여한 것은?"),
    ("q3", "성장을 위한 학습\n& 발견한 지식"),
    ("q4", "다음 도전을 위한\n지원 요청"),
]
Q_MONTHS = {
    "1Q": ["1월","2월","3월"],
    "2Q": ["4월","5월","6월"],
    "3Q": ["7월","8월","9월"],
    "4Q": ["10월","11월","12월"],
}
SKIP_NAMES = {
    "항목","이번주","목표",
    "💡 피드백을 통한 지식 발견 / 성장노트",
    "💡 피드백을 통한 지식 발견 / 성장노트 ",
    "🧡 특이사항","🧡 배운점",
}
SKIP_VALS = {
    "💡 피드백을 통한 지식 발견 / 성장노트",
    "💡 피드백을 통한 지식 발견 / 성장노트 ",
    "🧡 특이사항","🧡 배운점",
    "🤝 지원 및 요청 / 건의사항 / 연차","🤝 칭찬",
    "🎯 새로운 도전 · 아이디어 & Check","특이사항",
}
EVAL_LABELS  = ["본인\n신청금액","본인\n평가금액","조T\n평가금액","대표\n평가금액"]
EXCLUDE_SHEETS = {
    "원본시트(수정금지)","----------","📊 대시보드",
    "_성장노트 오류로그","성장노트 종합","_옵션","골든미팅카드 샘플"
}
Q_LABELS_KO = [
    "지난기간 나의 성과는?",
    "타인의 성과에 내가 기여한 것은?",
    "성장을 위한 학습 & 발견한 지식",
    "다음 도전을 위한 지원 요청",
]

# ── 파싱 ──────────────────────────────────────────────────────
def get_quarter(header):
    for q, months in Q_MONTHS.items():
        if any(m in str(header) for m in months):
            return q
    return None

def sv(v):
    s = str(v or "").strip()
    return "" if s in SKIP_VALS else s

def sg(row, idx):
    try: return row[idx] if row and idx < len(row) else ""
    except: return ""

def extract_block(rows, start):
    header = str(sg(rows[start], 0))
    items  = {}
    for off in range(2, 11):
        r  = rows[start+off] if start+off < len(rows) else []
        nm = str(sg(r, 0)).strip()
        if nm and nm not in SKIP_NAMES:
            items[nm] = {
                "target": sg(r,2), "result": sg(r,3),
                "note":   str(sg(r,5)).strip(),
                "reason": str(sg(r,6)).strip(),
            }
    def r(o): return rows[start+o] if start+o < len(rows) else []
    block = {
        "header":      header, "items": items,
        "thisGoal":    sv(sg(r(14),0)), "thisResult":   sv(sg(r(14),3)),
        "growth":      sv(sg(r(16),0)), "newChallenge": sv(sg(r(16),6)),
        "special":     sv(sg(r(18),0)), "supportReq":   sv(sg(r(18),6)),
        "learned":     sv(sg(r(20),0)),
    }
    has_items = any(v["result"] or v["note"] for v in items.values())
    has_text  = any(len(x)>5 for x in [block["thisGoal"],block["thisResult"],
                                        block["growth"],block["special"],block["learned"]])
    return block if (has_items or has_text) else None

def parse_sheet(wb, sheet_name):
    ws   = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    quarters = {"1Q":[],"2Q":[],"3Q":[],"4Q":[]}
    start = -1
    for i, row in enumerate(rows):
        cell = str(row[0] if row else "")
        if "주간 현황판" in cell:
            if start >= 0:
                b = extract_block(rows, start)
                q = get_quarter(rows[start][0] if rows[start] else "")
                if q and b: quarters[q].append(b)
            start = i
    if start >= 0:
        b = extract_block(rows, start)
        q = get_quarter(rows[start][0] if rows[start] else "")
        if q and b: quarters[q].append(b)
    return quarters

def block_to_text(b):
    lines = [f"[{b['header']}]"]
    for k, v in b["items"].items():
        parts = []
        if v["result"] not in (None,"","0"): parts.append(f"결과={v['result']}/{v['target']}")
        if v["note"]:   parts.append(v["note"][:200])
        if v["reason"]: parts.append(f"미진행: {v['reason'][:100]}")
        if parts: lines.append(f"  {k}: {' | '.join(parts)}")
    for lb, val in [("이번주목표",b["thisGoal"]),("결과",b["thisResult"]),
                    ("성장노트",b["growth"]),("새도전",b["newChallenge"]),
                    ("특이사항",b["special"]),("지원요청",b["supportReq"]),
                    ("배운점",b["learned"])]:
        if val and len(val)>3: lines.append(f"  {lb}: {val[:300]}")
    return "\n".join(lines)

# ── AI 호출 ───────────────────────────────────────────────────
def call_claude(api_key, member_name, quarter, raw_text, q_idx):
    client = anthropic.Anthropic(api_key=api_key)
    prompt = f"""당신은 CS 직원 {member_name}의 골든미팅카드 작성 어시스턴트입니다.

아래는 26년 {quarter} 기간의 CS 주간현황판 원본 데이터입니다:
{raw_text}

골든미팅카드 질문 "{Q_LABELS_KO[q_idx]}"에 대해 카테고리별로 2~4문장씩 작성하세요.

카테고리:
- ai:    AI 자동화 업무 (20점) — IT기술, 자동화, PC 기술력
- sales: 매출증대·안정 (10점) — 계약, 재계약, 미수금, 영업
- eff:   효율성·비용절감 (10점) — 오버홀, 리페어, 초과절감, 점검
- grow:  나의 성장·소통 (20점) — 해피콜, PC홍보, 고객·팀 소통
- self:  자기개발 (40점) — 학습, 성장노트, 배운점, 교육, 자기객관화

작성 기준: 수치·업체명 포함, 1인칭 문체, 무관한 카테고리는 간략히, 데이터 없으면 ""

JSON만 출력 (다른 텍스트 없이):
{{"ai":"","sales":"","eff":"","grow":"","self":""}}"""

    msg   = client.messages.create(
        model="claude-sonnet-4-6", max_tokens=2000,
        messages=[{"role":"user","content":prompt}]
    )
    text = msg.content[0].text
    m = re.search(r'\{.*\}', text, re.DOTALL)
    clean = m.group(0) if m else re.sub(r"```json|```","", text).strip()
    try:
        return json.loads(clean)
    except:
        result = {}
        for k in ["ai","sales","eff","grow","self"]:
            m2 = re.search(f'"{k}"\\s*:\\s*"(.*?)"(?=\\s*[,}}])', clean, re.DOTALL)
            result[k] = m2.group(1) if m2 else ""
        return result

# ── 엑셀 생성 ─────────────────────────────────────────────────
def create_excel(member_name, part, quarters_content):
    wb  = openpyxl.Workbook()
    ws  = wb.active
    ws.title = member_name

    thin_s  = Side(style="thin",   color="CCCCCC")
    thick_s = Side(style="medium", color="C9A84C")
    thin_b  = Border(left=thin_s,  right=thin_s,  top=thin_s,  bottom=thin_s)
    gold_b  = Border(left=thick_s, right=thick_s, top=thick_s, bottom=thick_s)
    sub_f   = PatternFill("solid", fgColor="FFF8E7")
    hdr_f   = PatternFill("solid", fgColor="1E1E1E")
    white_f = PatternFill("solid", fgColor="FFFFFF")
    wrap_top= Alignment(wrap_text=True, vertical="top")
    center  = Alignment(wrap_text=True, horizontal="center", vertical="center")

    def st(cell, font=None, fill=None, align=None, border=None):
        if font:   cell.font      = font
        if fill:   cell.fill      = fill
        if align:  cell.alignment = align
        if border: cell.border    = border

    # 헤더 (병합 전에 개별 셀 먼저)
    for col, val in [("C","부서: CS"),("D",f"파트: {part}"),
                     ("E","년차:"),   ("F",f"이름: {member_name[1:]}")]:
        cell = ws[f"{col}1"]
        cell.value = val
        st(cell, font=Font(name="맑은 고딕",size=10,color="AAAAAA"),
           fill=hdr_f, align=center)
    ws.merge_cells("A1:H1")
    ws["A1"] = "ㅁ 골든미팅카드"
    st(ws["A1"], font=Font(name="맑은 고딕",bold=True,size=13,color="C9A84C"),
       fill=hdr_f, align=center, border=gold_b)
    ws.row_dimensions[1].height = 30

    for ci, h in enumerate(["분기","질문"]+[c[1] for c in CATS]+["평가금액"], 1):
        cell = ws.cell(row=2, column=ci, value=h)
        st(cell, font=Font(name="맑은 고딕",bold=True,size=10),
           fill=sub_f, align=center, border=thin_b)
    ws.row_dimensions[2].height = 36

    row_idx = 3
    for q_label in ["26년\n1Q","26년\n2Q","26년\n3Q","26년\n4Q"]:
        q_key   = q_label.replace("26년\n","")
        content = quarters_content.get(q_key, {})
        q_start = row_idx
        for qi, (qk, qlabel) in enumerate(QUESTIONS):
            c = content.get(qk, {})
            cell_a = ws.cell(row=row_idx, column=1, value=q_label if qi==0 else "")
            st(cell_a, font=Font(name="맑은 고딕",bold=True,size=10,color="8B6914"),
               fill=sub_f, align=center, border=thin_b)
            cell_b = ws.cell(row=row_idx, column=2, value=qlabel)
            st(cell_b, font=Font(name="맑은 고딕",size=10,bold=True),
               fill=PatternFill("solid",fgColor="FAFAFA"),
               align=center, border=thin_b)
            for ci, (ck,_) in enumerate(CATS):
                cell = ws.cell(row=row_idx, column=3+ci, value=c.get(ck,""))
                st(cell, font=Font(name="맑은 고딕",size=10),
                   fill=white_f, align=wrap_top, border=thin_b)
            eval_c = ws.cell(row=row_idx, column=8, value=EVAL_LABELS[qi])
            st(eval_c, font=Font(name="맑은 고딕",size=9,color="888888"),
               fill=sub_f, align=center, border=thin_b)
            ws.row_dimensions[row_idx].height = 95
            row_idx += 1
        if row_idx - q_start > 1:
            ws.merge_cells(f"A{q_start}:A{row_idx-1}")

    for ci, w in enumerate([12,20,28,22,22,26,30,14], 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── Streamlit UI ───────────────────────────────────────────────
st.set_page_config(
    page_title="골든미팅카드 자동 작성기",
    page_icon="🏆",
    layout="centered"
)

st.markdown("""
<style>
.title { font-size: 24px; font-weight: 700; color: #C9A84C; margin-bottom: 4px; }
.sub   { font-size: 14px; color: #888; margin-bottom: 24px; }
.step  { font-size: 13px; font-weight: 600; color: #555; margin-bottom: 8px; }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="title">🏆 골든미팅카드 자동 작성기</div>', unsafe_allow_html=True)
st.markdown('<div class="sub">CS 주간현황판 → AI가 골든미팅카드를 자동으로 작성합니다</div>', unsafe_allow_html=True)

# Step 1: 파일 업로드
st.markdown("**① CS 주간현황판 엑셀 업로드**")
uploaded = st.file_uploader("구글 시트에서 엑셀로 다운받은 파일을 업로드하세요", type=["xlsx"])

if uploaded:
    wb = openpyxl.load_workbook(io.BytesIO(uploaded.read()), data_only=True)
    members = [s for s in wb.sheetnames
               if s not in EXCLUDE_SHEETS and re.match(r'^[A-D]', s)]

    st.success(f"✅ 파일 로드 완료 — 담당자 {len(members)}명")

    # Step 2: 담당자 선택
    st.markdown("**② 담당자 선택**")
    member_names = [m[1:] + f" (파트 {m[0]})" for m in members]
    selected_label = st.selectbox("담당자를 선택하세요", member_names)
    selected_member = members[member_names.index(selected_label)]

    # Step 3: 분기 선택
    st.markdown("**③ 분기 선택**")
    quarters_data = parse_sheet(wb, selected_member)
    available_q = [q for q in ["1Q","2Q","3Q","4Q"] if quarters_data.get(q)]
    unavailable_q = [q for q in ["1Q","2Q","3Q","4Q"] if not quarters_data.get(q)]

    if unavailable_q:
        st.caption(f"데이터 없는 분기: {', '.join(unavailable_q)} (자동 제외)")

    sel_quarters = st.multiselect(
        "작성할 분기를 선택하세요 (복수 선택 가능)",
        options=available_q,
        default=available_q
    )

    # Step 4: API Key & 실행
    st.markdown("**④ 작성 시작**")
    api_key = st.text_input("Claude API Key", type="password",
                             placeholder="sk-ant-api03-...",
                             help="console.anthropic.com 에서 발급")

    if st.button("🏆 골든미팅카드 AI 자동 작성", type="primary",
                  disabled=not (sel_quarters and api_key)):

        quarters_content = {}
        total = len(sel_quarters) * 4
        done  = 0
        progress = st.progress(0, text="작성 준비 중...")
        status   = st.empty()

        for q in sel_quarters:
            blocks   = quarters_data[q]
            raw_text = "\n\n".join(block_to_text(b) for b in blocks)
            q_content = {}
            labels = ["나의 성과","타인 기여","학습·발견","지원 요청"]

            for qi in range(4):
                status.markdown(f"✦ **26년 {q}** — {labels[qi]} 작성 중...")
                try:
                    q_content[f"q{qi+1}"] = call_claude(api_key, selected_member, q, raw_text, qi)
                except Exception as e:
                    st.error(f"오류: {e}")
                    q_content[f"q{qi+1}"] = {k:"" for k,_ in CATS}
                done += 1
                progress.progress(done/total, text=f"{done}/{total} 완료")
                time.sleep(0.2)

            quarters_content[q] = q_content

        status.markdown("✅ **작성 완료!**")
        progress.progress(1.0, text="완료!")

        # 미리보기
        st.markdown("---")
        st.markdown("**📋 작성 결과 미리보기**")
        for q in sel_quarters:
            with st.expander(f"26년 {q}", expanded=True):
                for qi, (qk, qlabel) in enumerate(QUESTIONS):
                    c = quarters_content[q].get(qk, {})
                    st.markdown(f"**{qlabel.replace(chr(10),' ')}**")
                    cols = st.columns(5)
                    for ci, (ck, clabel) in enumerate(CATS):
                        with cols[ci]:
                            st.caption(clabel.split()[0])
                            st.text_area("", value=c.get(ck,""), height=100,
                                         key=f"{q}_{qk}_{ck}", label_visibility="collapsed")

        # 다운로드
        st.markdown("---")
        excel_buf = create_excel(selected_member, selected_member[0], quarters_content)
        st.download_button(
            label="⬇ 골든미팅카드 엑셀 다운로드",
            data=excel_buf,
            file_name=f"골든미팅카드_{selected_member}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
