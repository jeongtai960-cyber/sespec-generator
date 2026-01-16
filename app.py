
# ============================================
# 📚 과학 교과 세특 생성기 - Streamlit 웹앱
# ============================================
# 실행 방법: streamlit run app.py
# ============================================

import streamlit as st
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import random
import io

# 페이지 설정
st.set_page_config(
    page_title="과학 세특 생성기",
    page_icon="🔬",
    layout="wide"
)

# ============================================
# 세특 생성 엔진
# ============================================
class SespecGenerator:
    def __init__(self):
        self.level_activity = {
            "상": ["심층적으로 탐구하여", "깊이 있게 분석하여", "체계적으로 정리하여", 
                   "논리적으로 분석하여", "종합적으로 탐구하여"],
            "중": ["탐구하여", "분석하여", "정리하여", "살펴보며", "파악하여"],
            "하": ["살펴보며", "학습하며", "알아보며", "조사하여", "확인하며"]
        }

        self.level_result = {
            "상": ["명확하게 설명할 수 있다", "논리적으로 서술할 수 있다", 
                   "정확하게 이해하고 적용할 수 있다", "체계적으로 정리할 수 있다"],
            "중": ["설명할 수 있다", "이해하였다", "파악할 수 있다", "정리할 수 있다"],
            "하": ["기본 개념을 이해하였다", "기초적인 내용을 파악하였다", 
                   "핵심 내용을 인식하였다"]
        }

        self.competencies = [
            "과학적 사고력", "탐구 수행 능력", "과학적 문제 해결력",
            "과학적 의사소통 능력", "논리적 추론 능력", "자료 분석 능력"
        ]

        self.science_terms = [
            "에너지", "세포", "광합성", "호흡", "ATP", "엽록체", "미토콘드리아",
            "생태계", "먹이사슬", "물질대사", "효소", "DNA", "유전자", "단백질",
            "전자", "원자", "분자", "화학반응", "촉매", "농도", "온도", "압력",
            "속도", "가속도", "힘", "운동", "파동", "전류", "전압", "저항"
        ]

    def analyze_answer(self, answer):
        if not answer or pd.isna(answer):
            return {"level": "하", "terms": [], "score": 0}

        answer = str(answer)
        found_terms = [term for term in self.science_terms if term in answer]

        length_score = min(len(answer) / 100, 3)
        term_score = len(found_terms) * 0.8

        depth_keywords = ["왜냐하면", "따라서", "그러므로", "때문에", "관계", "영향", "결과", "원인"]
        depth_score = sum(1 for kw in depth_keywords if kw in answer) * 0.5

        total_score = length_score + term_score + depth_score

        if total_score >= 5:
            level = "상"
        elif total_score >= 2.5:
            level = "중"
        else:
            level = "하"

        return {"level": level, "terms": found_terms[:3], "score": round(total_score, 1)}

    def generate(self, answer, achievement_standard, topic):
        analysis = self.analyze_answer(answer)
        level = analysis["level"]
        terms = analysis["terms"]

        activity = random.choice(self.level_activity[level])

        if terms:
            term_str = ", ".join(terms[:2])
            sentence1 = f"{achievement_standard}하는 활동에서 {term_str}의 원리를 {activity} 핵심 개념을 파악하였다."
        else:
            sentence1 = f"{achievement_standard}하는 활동에서 {topic}에 대해 {activity} 주요 내용을 정리하였다."

        competency = random.choice(self.competencies)
        result = random.choice(self.level_result[level])

        sentence2 = f"{competency}을 바탕으로 학습 내용을 실생활 현상과 연결하여 {result}."

        return {
            "level": level, "score": analysis["score"],
            "terms": ", ".join(terms) if terms else "-",
            "sentence1": sentence1, "sentence2": sentence2,
            "full_text": f"{sentence1} {sentence2}"
        }

# ============================================
# 결과 엑셀 파일 생성 함수
# ============================================
def create_result_excel(results, settings):
    wb = Workbook()
    ws = wb.active
    ws.title = "세특결과"

    header_fill = PatternFill(start_color="2E7D32", end_color="2E7D32", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    level_fills = {
        "상": PatternFill(start_color="C8E6C9", end_color="C8E6C9", fill_type="solid"),
        "중": PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid"),
        "하": PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid"),
    }
    border = Border(left=Side(style='thin'), right=Side(style='thin'),
                    top=Side(style='thin'), bottom=Side(style='thin'))

    ws['A1'] = f"📊 세특 생성 결과 - {settings['topic']}"
    ws['A1'].font = Font(bold=True, size=14)
    ws.merge_cells('A1:F1')

    ws['A2'] = f"성취기준: [{settings['achievement_code']}] {settings['achievement_standard']}"
    ws.merge_cells('A2:F2')

    headers = ["학번", "이름", "수준", "세특 초안 (복사용)", "문장1", "문장2"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border

    for row_idx, result in enumerate(results, start=5):
        ws.cell(row=row_idx, column=1, value=result["학번"]).border = border
        ws.cell(row=row_idx, column=2, value=result["이름"]).border = border
        level_cell = ws.cell(row=row_idx, column=3, value=result["분석수준"])
        level_cell.border = border
        level_cell.fill = level_fills.get(result["분석수준"], PatternFill())
        sespec_cell = ws.cell(row=row_idx, column=4, value=result["세특초안"])
        sespec_cell.border = border
        sespec_cell.alignment = Alignment(wrap_text=True)
        ws.cell(row=row_idx, column=5, value=result["문장1"]).border = border
        ws.cell(row=row_idx, column=6, value=result["문장2"]).border = border
        ws.row_dimensions[row_idx].height = 50

    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 8
    ws.column_dimensions['D'].width = 70
    ws.column_dimensions['E'].width = 45
    ws.column_dimensions['F'].width = 40

    return wb

# ============================================
# 메인 UI
# ============================================
st.title("🔬 과학 교과 세특 생성기")
st.markdown("학생들의 수행평가 답변을 분석하여 교과학습발달사항 초안을 자동으로 생성합니다.")

st.divider()

# 사이드바 - 설정
with st.sidebar:
    st.header("⚙️ 설정")

    achievement_code = st.text_input(
        "성취기준 코드",
        value="10통과01-01",
        help="예: 10통과01-01"
    )

    achievement_standard = st.text_area(
        "성취기준 내용",
        value="생명 시스템을 구성하는 물질과 생명 시스템 유지에 필요한 화학 반응을 이해",
        height=100,
        help="성취기준 전문을 입력하세요"
    )

    topic = st.text_input(
        "평가 주제",
        value="광합성과 에너지 전환",
        help="수행평가 문항의 주제"
    )

# 메인 영역
col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("📁 1단계: 데이터 입력")

    input_method = st.radio(
        "입력 방식 선택",
        ["엑셀 파일 업로드", "직접 입력"],
        horizontal=True
    )

    students = []

    if input_method == "엑셀 파일 업로드":
        uploaded_file = st.file_uploader(
            "입력 템플릿 파일을 업로드하세요",
            type=['xlsx'],
            help="세특_입력_템플릿.xlsx 파일을 업로드하세요"
        )

        if uploaded_file:
            try:
                wb = load_workbook(uploaded_file)
                ws = wb["학생답변"]

                for row in range(4, ws.max_row + 1):
                    student_id = ws.cell(row=row, column=1).value
                    name = ws.cell(row=row, column=2).value
                    answer = ws.cell(row=row, column=3).value

                    if student_id and name:
                        students.append({
                            "학번": str(student_id),
                            "이름": name,
                            "답변": answer if answer else ""
                        })

                st.success(f"✅ {len(students)}명의 학생 데이터를 불러왔습니다.")

            except Exception as e:
                st.error(f"파일 읽기 오류: {e}")

    else:  # 직접 입력
        st.markdown("학생 정보를 직접 입력하세요:")

        num_students = st.number_input("학생 수", min_value=1, max_value=50, value=3)

        for i in range(num_students):
            with st.expander(f"학생 {i+1}", expanded=(i==0)):
                col_a, col_b = st.columns([1, 2])
                with col_a:
                    sid = st.text_input("학번", key=f"sid_{i}", value=f"{101+i}")
                    sname = st.text_input("이름", key=f"name_{i}")
                with col_b:
                    sanswer = st.text_area("답변", key=f"answer_{i}", height=100)

                if sid and sname:
                    students.append({"학번": sid, "이름": sname, "답변": sanswer})

with col2:
    st.subheader("📝 2단계: 세특 생성")

    if students:
        if st.button("🚀 세특 생성하기", type="primary", use_container_width=True):

            generator = SespecGenerator()
            results = []

            progress_bar = st.progress(0)

            for idx, student in enumerate(students):
                result = generator.generate(
                    student["답변"],
                    achievement_standard,
                    topic
                )
                results.append({
                    "학번": student["학번"],
                    "이름": student["이름"],
                    "분석수준": result["level"],
                    "분석점수": result["score"],
                    "세특초안": result["full_text"],
                    "문장1": result["sentence1"],
                    "문장2": result["sentence2"]
                })
                progress_bar.progress((idx + 1) / len(students))

            st.session_state['results'] = results
            st.session_state['settings'] = {
                "achievement_code": achievement_code,
                "achievement_standard": achievement_standard,
                "topic": topic
            }

            st.success("✅ 세특 생성 완료!")
    else:
        st.info("👈 왼쪽에서 학생 데이터를 입력하세요.")

# 결과 표시
if 'results' in st.session_state and st.session_state['results']:
    st.divider()
    st.subheader("📊 3단계: 결과 확인 및 다운로드")

    results = st.session_state['results']
    settings = st.session_state['settings']

    # 결과 테이블
    df = pd.DataFrame(results)

    # 수준별 색상 표시
    def highlight_level(val):
        if val == "상":
            return 'background-color: #C8E6C9'
        elif val == "중":
            return 'background-color: #FFF9C4'
        else:
            return 'background-color: #FFCDD2'

    styled_df = df[['학번', '이름', '분석수준', '세특초안']].style.applymap(
        highlight_level, subset=['분석수준']
    )

    st.dataframe(styled_df, use_container_width=True, height=400)

    # 개별 결과 확인
    st.markdown("#### 📋 개별 결과 상세")

    for result in results:
        with st.expander(f"👤 {result['이름']} [{result['분석수준']}]"):
            st.text_area(
                "세특 초안 (복사하여 사용)",
                value=result['세특초안'],
                height=100,
                key=f"result_{result['학번']}"
            )
            col_s1, col_s2 = st.columns(2)
            with col_s1:
                st.caption("문장 1")
                st.write(result['문장1'])
            with col_s2:
                st.caption("문장 2")
                st.write(result['문장2'])

    # 다운로드 버튼
    st.markdown("#### 💾 결과 다운로드")

    wb = create_result_excel(results, settings)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    st.download_button(
        label="📥 엑셀 파일 다운로드",
        data=buffer,
        file_name="세특_생성_결과.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

# 푸터
st.divider()
st.caption("💡 생성된 세특은 초안입니다. 검토 후 수정하여 사용하세요.")
