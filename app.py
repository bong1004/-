
import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO

st.set_page_config(page_title="세특 일괄 작성 도우미", page_icon="🧪", layout="wide")
st.title("🧪 과학 교과 세부능력·특기사항 일괄 작성 웹앱")
st.caption("2022 개정 과학과 역량 · 2025 기재요령 준수 / '함·임·음' 종결 / 500자 내외 자동 생성")

# ---------- 사이드바: 규칙 ----------
with st.sidebar:
    st.header("⚙️ 생성 규칙")
    target_len = st.slider("목표 글자수(±20자 허용)", 480, 520, 500, 1)
    enforce_ending = st.checkbox("모든 문장을 '함/임/음'으로 마감", True)
    diversify_closing = st.checkbox("학생별 맺음말 다양화", True)
    closing_pool = st.text_area(
        "맺음말 리스트(한 줄에 하나)",
        value="를 표현함.\n에 참여함.\n한 결론을 도출함.\n한 모습이 인상적임.\n의 리더십을 발휘함.\n의 탐구심이 돋보였음.\n의 자기주도성이 향상되었음."
    )
    st.markdown("---")
    st.caption("📥 템플릿이 필요하면 아래에서 다운로드하세요.")
    # --- 템플릿을 동적으로 생성해 다운로드 제공 ---
    tmpl_cols = [
        "학번","이름","학년","반","번호","과목",
        "주제/단원(예: 면역과 백신)",
        "수업태도 근거(관찰 사실)",
        "과제/수행평가 근거(문서명, 활동, 점수 등)",
        "변수 이해/활용(조작·통제·종속 변인 등)",
        "협력/의사소통 근거(발표, 토의, 자료정리 등)",
        "추가 강점·특이사항",
        "성취수준(A~E)",
        "맺음말 선호(선택, 예: ~를 표현함/~에 참여함 등)"
    ]
    sample = pd.DataFrame([{
        "학번":"24101","이름":"김가온","학년":2,"반":1,"번호":1,"과목":"과학",
        "주제/단원(예: 면역과 백신)":"면역과 백신",
        "수업태도 근거(관찰 사실)":"모둠과 재탐구 실시, 질문 정리 후 교사 피드백 수렴",
        "과제/수행평가 근거(문서명, 활동, 점수 등)":"mRNA 백신 글쓰기(10점 중 9점), 근거 표시",
        "변수 이해/활용(조작·통제·종속 변인 등)":"조작·통제 변인 명시, 실험 설계 적용",
        "협력/의사소통 근거(발표, 토의, 자료정리 등)":"모둠 토의 주도, 발표 자료 구조화",
        "추가 강점·특이사항":"피드백 반영 후 수정본 제출",
        "성취수준(A~E)":"B",
        "맺음말 선호(선택, 예: ~를 표현함/~에 참여함 등)":"~한 모습이 인상적임."
    }], columns=tmpl_cols)
    bio_tmpl = BytesIO()
    with pd.ExcelWriter(bio_tmpl, engine="openpyxl") as w:
        sample.to_excel(w, sheet_name="입력(Input)", index=False)
        pd.DataFrame(columns=[
            "학번","이름","과목","성취수준","세특(500자)","역량태그","근거요약(3줄)"
        ]).to_excel(w, sheet_name="출력(Output)", index=False)
    st.download_button("📄 세특_일괄작성_템플릿.xlsx 다운로드", data=bio_tmpl.getvalue(), file_name="세특_일괄작성_템플릿.xlsx")

# ---------- 업로드 ----------
st.subheader("1) 입력 파일 업로드")
uploaded = st.file_uploader("엑셀(.xlsx) 업로드 — '입력(Input)' 시트 형식을 권장합니다.", type=["xlsx"])

required_cols = [
    "학번","이름","학년","반","번호","과목",
    "주제/단원(예: 면역과 백신)",
    "수업태도 근거(관찰 사실)",
    "과제/수행평가 근거(문서명, 활동, 점수 등)",
    "변수 이해/활용(조작·통제·종속 변인 등)",
    "협력/의사소통 근거(발표, 토의, 자료정리 등)",
    "추가 강점·특이사항",
    "성취수준(A~E)",
    "맺음말 선호(선택, 예: ~를 표현함/~에 참여함 등)"
]

def load_df(file):
    try:
        xls = pd.ExcelFile(file)
        sheet = "입력(Input)" if "입력(Input)" in xls.sheet_names else xls.sheet_names[0]
        return xls.parse(sheet)
    except Exception as e:
        st.error(f"파일 읽기 오류: {e}")
        return None

df_in = load_df(uploaded) if uploaded else None
if df_in is None:
    st.info("샘플 행을 기반으로 수동 입력도 가능합니다. 아래 표를 수정하세요.")
    df_in = pd.DataFrame([{
        "학번":"24101","이름":"김가온","학년":2,"반":1,"번호":1,"과목":"과학",
        "주제/단원(예: 면역과 백신)":"면역과 백신",
        "수업태도 근거(관찰 사실)":"모둠과 재탐구 실시, 질문 정리 후 교사 피드백 수렴",
        "과제/수행평가 근거(문서명, 활동, 점수 등)":"mRNA 백신 글쓰기(10점 중 9점), 근거 표시",
        "변수 이해/활용(조작·통제·종속 변인 등)":"조작·통제 변인 명시, 실험 설계 적용",
        "협력/의사소통 근거(발표, 토의, 자료정리 등)":"모둠 토의 주도, 발표 자료 구조화",
        "추가 강점·특이사항":"피드백 반영 후 수정본 제출",
        "성취수준(A~E)":"B",
        "맺음말 선호(선택, 예: ~를 표현함/~에 참여함 등)":"~한 모습이 인상적임."
    }], columns=required_cols)

st.subheader("2) 입력 내용 확인·수정")
edited = st.data_editor(df_in, num_rows="dynamic", use_container_width=True)
st.caption("※ 열 이름을 변경하지 마세요. (NEIS 호환용 컬럼 유지)")

# ---------- 생성기 ----------
st.subheader("3) 자동 세특 생성")

closing_candidates = [c.strip() for c in closing_pool.splitlines() if c.strip()]

def normalize_sentence(s, enforce=True):
    if not isinstance(s, str) or s.strip() == "":
        return ""
    s = s.strip()
    if s[-1] not in [".","?","!","…","함","임","음","씀","됨","줌","탐"]:
        s += "."
    if enforce:
        repls = {"다.":"함.","다":"함.","했다.":"함.","하였다.":"함.","함.":"함.","임.":"임.","음.":"음."}
        for k,v in repls.items():
            if s.endswith(k):
                s = s[:-len(k)] + v
                break
        if not any(s.endswith(e) for e in ["함.","임.","음."]):
            s = s.rstrip(".?!") + "함."
    return s

def build_spec(row, idx):
    parts = []
    topic = str(row.get("주제/단원(예: 면역과 백신)", "")).strip()
    subject = str(row.get("과목","과학")).strip() or "과학"
    attitude = normalize_sentence(str(row.get("수업태도 근거(관찰 사실)", "")).strip(), enforce=enforce_ending)
    perf = normalize_sentence(str(row.get("과제/수행평가 근거(문서명, 활동, 점수 등)", "")).strip(), enforce=enforce_ending)
    varuse = normalize_sentence(str(row.get("변수 이해/활용(조작·통제·종속 변인 등)", "")).strip(), enforce=enforce_ending)
    comm = normalize_sentence(str(row.get("협력/의사소통 근거(발표, 토의, 자료정리 등)", "")).strip(), enforce=enforce_ending)
    extra = normalize_sentence(str(row.get("추가 강점·특이사항", "")).strip(), enforce=enforce_ending)

    head = normalize_sentence(f"{topic}을(를) 주제로 탐구 활동을 수행하며 핵심 개념을 심화하려는 태도를 보임", enforce=enforce_ending)
    parts += [head, attitude, perf, varuse, comm, extra]

    tags = ["과학적 사고력","과학적 탐구 능력","과학적 문제해결력","과학적 의사소통 능력","과학적 참여·평생학습 능력"]
    tag_text = ", ".join(tags)

    closing_pref = str(row.get("맺음말 선호(선택, 예: ~를 표현함/~에 참여함 등)", "")).strip()
    if closing_pref:
        closing = closing_pref
    else:
        closing = np.random.choice(closing_candidates) if closing_candidates else "의 탐구 태도가 인상적임."
    if enforce_ending:
        closing = normalize_sentence(closing, enforce=True)

    body = " ".join([p for p in parts if p])
    tgt = target_len
    if len(body) > tgt + 20:
        body = body[:tgt+20]
        body = body.rsplit(".", 1)[0].strip() + "함."
    if len(body) < tgt - 20:
        filler = normalize_sentence(f"{subject} 개념을 실생활과 연계하여 적용 방안을 탐색하는 과정에서 자기주도성이 향상되었음", enforce=enforce_ending)
        while len(body) < tgt - 5:
            body += " " + filler
            if len(body) >= tgt + 10:
                break

    body = body.strip()
    if not body.endswith(("함.","임.","음.")) and enforce_ending:
        body += " 함."

    full = body + " " + closing
    if len(full) > tgt + 20:
        full = full[:tgt+20]
        full = full.rsplit(".",1)[0].strip() + "함."

    g1 = f"주제: {topic}" if topic else "주제: -"
    g2 = f"태도/수행: {row.get('수업태도 근거(관찰 사실)','')} / {row.get('과제/수행평가 근거(문서명, 활동, 점수 등)','')}"
    g3 = f"변수·소통: {row.get('변수 이해/활용(조작·통제·종속 변인 등)','')} / {row.get('협력/의사소통 근거(발표, 토의, 자료정리 등)','')}"
    return full, tag_text, g1 + " | " + g2 + " | " + g3

if st.button("✅ 세특 생성하기", use_container_width=True):
    missing = [c for c in required_cols if c not in edited.columns]
    if missing:
        st.error(f"다음 컬럼이 없습니다: {missing}")
    else:
        out_rows = []
        closings_used = set()
        for i, row in edited.iterrows():
            spec, tags, summary = build_spec(row, i)
            if diversify_closing and closing_candidates:
                last = spec.split(" ")[-1]
                tries = 0
                while last in closings_used and tries < 5:
                    alt = np.random.choice(closing_candidates)
                    alt = alt if alt.endswith(("함.","임.","음.")) else alt.rstrip(".?!") + "함."
                    spec = " ".join(spec.split(" ")[:-1] + [alt])
                    last = alt
                    tries += 1
                closings_used.add(last)

            out_rows.append({
                "학번": row.get("학번",""),
                "이름": row.get("이름",""),
                "과목": row.get("과목","과학"),
                "성취수준": row.get("성취수준(A~E)",""),
                "세특(500자)": spec,
                "역량태그": tags,
                "근거요약(3줄)": summary
            })
        df_out = pd.DataFrame(out_rows)
        st.success("학생별 세특 생성 완료!")
        st.dataframe(df_out, use_container_width=True, hide_index=True)

        bio = BytesIO()
        with pd.ExcelWriter(bio, engine="openpyxl") as writer:
            edited.to_excel(writer, sheet_name="입력(Input)", index=False)
            df_out.to_excel(writer, sheet_name="출력(Output)", index=False)
        st.download_button("📥 엑셀로 다운로드 (입력+출력)", data=bio.getvalue(), file_name="세특_일괄작성_결과.xlsx")
        st.download_button("📥 출력만 CSV 다운로드", data=df_out.to_csv(index=False).encode("utf-8-sig"), file_name="세특_출력.csv")

st.markdown("---")
st.markdown("#### ✅ 작성 원칙 요약")
st.markdown("- 과학 핵심 역량 5개 태그 포함(사고력/탐구/문제해결/의사소통/참여·평생학습)")
st.markdown("- 수업태도·수행평가·산출물 **사실 근거** 기반 서술")
st.markdown("- 과장·비하·사교육 유발 표현 배제")
st.markdown("- 모든 문장 **'함/임/음' 종결**, 맺음말 다양화 지원")
st.markdown("- 500자 내외 자동 보정(±20자), 주제 재언급/요약으로 길이 보완")
