import streamlit as st
import pandas as pd
from io import BytesIO

# --------------------------------------------------------------------------------
# A. 데이터 양식 정의 및 다운로드 함수
# --------------------------------------------------------------------------------

def create_example_excel_file():
    """사용자가 다운로드할 수 있는 예시 Excel 파일을 생성하여 BytesIO로 반환"""
    
    # 1. 반영 비율 시트 데이터
    df_weights = pd.DataFrame({
        '대학명/모집단위': ['서울대(인문)', '연세대(자연)', '고려대(인문)'],
        '국어': [33.3, 20.0, 35.0],
        '수학': [40.0, 35.0, 35.0],
        '탐구': [26.7, 30.0, 25.0],
        # 비율의 합은 100이 되도록 작성하세요.
    }).set_index('대학명/모집단위')

    # 2. 영어 환산표 시트 데이터
    df_english = pd.DataFrame({
        '대학명/모집단위': ['서울대(인문)', '연세대(자연)', '고려대(인문)'],
        '1': [100, 100, 100],
        '2': [98, 95, 98],
        '3': [94, 87.5, 94],
        '4': [88, 75, 88],
    }).set_index('대학명/모집단위')
    
    # 3. 성적 입력 시트 (다운로드용으로 제공하지 않으나, 데이터 구조 참고용)
    df_student_example = pd.DataFrame({
        '이름': ['김철수', '박영희'], 
        '국어(표)': [130, 140], 
        '수학(표)': [145, 135], 
        '탐구1(백)': [98, 95], 
        '탐구2(백)': [96, 99], 
        '영어(등)': [1, 2], 
        '한국사(등)': [1, 1],
    })


    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df_weights.to_excel(writer, sheet_name='반영비율')
        df_english.to_excel(writer, sheet_name='영어환산표')
        df_student_example.to_excel(writer, sheet_name='학생성적_양식_참고', index=False)
        
    output.seek(0)
    return output

# --------------------------------------------------------------------------------
# B. 파일 로드 및 계산 함수 (이전 답변과 동일한 로직)
# --------------------------------------------------------------------------------

@st.cache_data
def load_data(uploaded_file, type):
    """업로드된 파일을 Pandas DataFrame으로 변환"""
    if uploaded_file is None: return pd.DataFrame()
    try:
        if uploaded_file.name.endswith('.csv'):
            return pd.read_csv(uploaded_file, encoding='utf-8')
        elif uploaded_file.name.endswith(('.xls', '.xlsx')):
            return pd.read_excel(uploaded_file)
    except Exception as e:
        st.error(f"{type} 파일 로드 중 오류가 발생했습니다. 파일 형식을 확인하세요: {e}")
        return pd.DataFrame()
    return pd.DataFrame()

@st.cache_data
def load_university_config(uploaded_file):
    """업로드된 대학 반영 비율 Excel 파일을 읽어 딕셔너리로 변환"""
    if not uploaded_file: return {}, {}
    try:
        xls = pd.ExcelFile(uploaded_file)
        df_weights = xls.parse('반영비율').set_index('대학명/모집단위')
        university_weights = df_weights.apply(lambda x: x.to_dict(), axis=1).to_dict()
        
        df_english = xls.parse('영어환산표').set_index('대학명/모집단위')
        english_score_table = {}
        for uni, row in df_english.iterrows():
            english_score_table[uni] = {int(k): v for k, v in row.to_dict().items()}
        
        return university_weights, english_score_table
    except Exception as e:
        st.error(f"대학 설정 파일 로드 오류: 시트 이름('반영비율', '영어환산표')을 확인하세요. ({e})")
        return {}, {}

def get_converted_std_score(percentile):
    """🚨 탐구 백분위를 변환표준점수로 변환하는 임시 함수 (실제 데이터로 수정 필요)"""
    if percentile >= 98: return 67.0
    if percentile >= 95: return 66.0
    if percentile >= 90: return 65.0
    return percentile * 0.7 

def calculate_score(student_row, university_name, university_weights, english_score_table):
    """단일 학생에 대한 대학별 환산 총점 계산"""
    weights = university_weights.get(university_name)
    english_scores = english_score_table.get(university_name)

    if not weights or not english_scores: return None, "기준 미정의"

    # 탐구 변환 표준점수 (2과목 평균)
    conv_std1 = get_converted_std_score(student_row.get('탐구1(백)', 0))
    conv_std2 = get_converted_std_score(student_row.get('탐구2(백)', 0))
    avg_conv_std = (conv_std1 + conv_std2) / 2

    # 영역별 가중치 적용 점수
    total_score = 0
    total_score += student_row.get('국어(표)', 0) * (weights.get('국어', 0) / 100)
    total_score += student_row.get('수학(표)', 0) * (weights.get('수학', 0) / 100)
    total_score += avg_conv_std * (weights.get('탐구', 0) / 100)
    
    # 영어 등급 점수 합산
    english_grade = student_row.get('영어(등)', 9)
    total_score += english_scores.get(int(english_grade), 0)

    return round(total_score, 3), "정상 계산"

# --------------------------------------------------------------------------------
# C. Streamlit 인터페이스 (main 함수)
# --------------------------------------------------------------------------------

def main():
    st.set_page_config(layout="wide", page_title="수능 등수 예측 시뮬레이터")
    st.title("🎓 수능 환산 점수 기반 등수 예측 시뮬레이터")
    st.markdown("---")

    # ----- 1. 파일 업로드 및 양식 다운로드 섹션 -----
    st.sidebar.header("1. 데이터 파일 준비 및 업로드")
    
    # 대학 설정 파일 양식 다운로드 버튼
    excel_data = create_example_excel_file()
    st.sidebar.download_button(
        label="✅ 대학 설정 파일 양식 다운로드 (.xlsx)",
        data=excel_data,
        file_name='대학_설정_파일_양식.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    st.sidebar.markdown("---")

    # 파일 업로더
    uni_config_file = st.sidebar.file_uploader(
        "**A. 대학 설정 파일 (.xlsx) 업로드**",
        type=['xlsx'], help="양식 다운로드 후, '반영비율'과 '영어환산표' 시트를 채워주세요."
    )
    student_file = st.sidebar.file_uploader(
        "**B. 학생 성적 파일 (.csv/.xlsx) 업로드**",
        type=['csv', 'xlsx'], help="컬럼명: 이름, 국어(표), 수학(표), 탐구1(백), 탐구2(백), 영어(등), 한국사(등)"
    )

    # ----- 데이터 로드 및 검증 -----
    df_students = load_data(student_file, "학생 성적")
    university_weights, english_score_table = load_university_config(uni_config_file)
    
    st.markdown("## 2. 시뮬레이션 결과")

    if df_students.empty or not university_weights:
        st.warning("측정을 시작하려면 학생 성적 파일과 대학 설정 파일을 모두 업로드해야 합니다.")
        st.info("성적 파일과 대학 설정 파일의 컬럼/시트 형식을 확인해 주세요.")
        return

    # ----- 3. 대학 선택 및 계산 섹션 -----
    available_unis = list(university_weights.keys())
    selected_uni = st.selectbox(
        "계산할 대학/모집단위를 선택하고 아래 버튼을 눌러주세요:", 
        available_unis
    )

    if st.button("🔥 환산 점수 계산 및 등수 나열", use_container_width=True):
        st.subheader(f"선택: {selected_uni} 기준 환산 결과")
        
        results = []
        for index, row in df_students.iterrows():
            total_score, status = calculate_score(row, selected_uni, university_weights, english_score_table)
            if total_score is not None:
                result_row = row.copy()
                result_row['환산 총점'] = total_score
                results.append(result_row)

        if results:
            df_results = pd.DataFrame(results)
            # 등수 계산
            df_results = df_results.sort_values(by='환산 총점', ascending=False).reset_index(drop=True)
            df_results['등수'] = df_results.index + 1
            
            # 결과표 출력
            st.dataframe(
                df_results[['등수', '이름', '환산 총점', '국어(표)', '수학(표)', '탐구1(백)', '탐구2(백)', '영어(등)']], 
                use_container_width=True
            )
        else:
            st.error("계산할 결과가 없습니다. 대학 설정 파일의 대학명이 학생 파일의 데이터와 일치하는지 확인하세요.")
            
if __name__ == '__main__':
    main()