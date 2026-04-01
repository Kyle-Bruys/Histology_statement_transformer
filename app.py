import streamlit as st
from pptx import Presentation
import io

st.set_page_config(page_title="조직학 인덱스 마스터", layout="wide")

# 사이드바 가이드 및 설정
with st.sidebar:
    st.header("사용 가이드")
    st.warning("""
    **🚨 필수 전제 조건**
    1. 목차, 이름 슬라이드 등 본문이 아닌 슬라이드는 모두 **파일의 맨 앞**에 배치하세요.
    2. 본문(인덱스 설명)은 반드시 **'명칭[엔터]설명'** 형식을 지켜야 합니다.
    3. 명칭은 **볼드(Bold)**, 설명은 **일반체**여야 서식이 유지됩니다.
    """)
    start_slide = st.number_input("본문 시작 슬라이드 번호 (1부터 시작)", min_value=1, value=1, step=1)

st.title("🔬 조직학 인덱스 설명 패러프레이징 도우미")
st.info(f"현재 설정: **{start_slide}번 슬라이드**부터 본문으로 인식하여 추출합니다.")

if 'data_map' not in st.session_state:
    st.session_state.data_map = {} 

# --- Step 1. 파일 업로드 및 특정 범위 추출 ---
uploaded_file = st.file_uploader("조직학 인덱스 PPTX 파일을 업로드하세요.", type="pptx")

if uploaded_file:
    if st.button("데이터 추출 시작"):
        prs = Presentation(uploaded_file)
        extracted = {}
        idx = 1
        
        # list()로 변환하여 슬라이싱 오류 해결
        target_slides = list(prs.slides)[start_slide - 1:]
        
        for slide in target_slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    full_text = shape.text.strip()
                    if '\n' in full_text:
                        name, desc = full_text.split('\n', 1)
                        if len(desc.strip()) > 5: 
                            extracted[f"ID_{idx:03d}"] = {
                                "name": name.strip(),
                                "desc": desc.strip().replace('\n', ' ') 
                            }
                            idx += 1
        
        st.session_state.data_map = extracted
        st.success(f"{start_slide}번 슬라이드부터 총 {len(extracted)}개의 구조물을 발견했습니다!")

# --- Step 2. AI 프롬프트 생성 ---
if st.session_state.data_map:
    st.subheader("Step 2. AI에게 보낼 프롬프트")
    
    instruction = (
        "너는 조직학 과제 도우미야. 아래 [ID], [명칭], [설명] 데이터를 바탕으로 "
        "의학/조직학 전문 용어는 그대로 유지하고 문장 표현만 다르게 패러프레이징 해줘.\n"
        "출력 형식 엄수: [ID] [명칭] | [패러프레이징된 설명]\n\n"
    )
    
    data_text = ""
    for tid, content in st.session_state.data_map.items():
        data_text += f"[{tid}] {content['name']} | {content['desc']}\n"
    
    st.text_area("복사해서 AI 프로그램에 붙여넣으세요.", 
                 value=instruction + data_text, height=300)

st.divider()

# --- Step 3. 서식 유지하며 특정 범위 덮어쓰기 ---
st.header("Step 3. 결과물 다시 넣기 (서식 보존)")
ai_output = st.text_area("AI 답변 전체를 아래에 붙여넣으세요.", height=300)

if st.button("최종 PPTX 생성") and uploaded_file and ai_output:
    # 1. AI 답변 파싱
    updated_descs = {}
    for line in ai_output.split('\n'):
        if line.startswith('[ID_') and '|' in line:
            try:
                id_part, desc_part = line.split('|', 1)
                tid = id_part.split(']')[0].strip('[')
                updated_descs[tid] = desc_part.strip()
            except:
                continue

    # 2. 원본 파일 재로드 및 지정 범위 적용
    prs_new = Presentation(uploaded_file)
    
    # list()로 변환하여 슬라이싱 오류 해결
    target_slides_new = list(prs_new.slides)[start_slide - 1:]
    match_count = 0
    idx = 1
    
    for slide in target_slides_new:
        for shape in slide.shapes:
            if shape.has_text_frame:
                tf = shape.text_frame
                full_text = shape.text.strip()
                
                if '\n' in full_text:
                    current_id = f"ID_{idx:03d}"
                    if current_id in updated_descs:
                        new_desc = updated_descs[current_id]
                        
                        if len(tf.paragraphs) > 1:
                            # 설명이 들어있는 두 번째 문단 타겟팅
                            p_desc = tf.paragraphs[1]
                            
                            if p_desc.runs:
                                p_desc.runs[0].text = new_desc
                                for r in p_desc.runs[1:]:
                                    r.text = ""
                            else:
                                p_desc.text = new_desc
                                
                            # 3번째 이후 문단(혹시 있다면) 제거
                            for i in range(2, len(tf.paragraphs)):
                                for r in tf.paragraphs[i].runs:
                                    r.text = ""
                                    
                            match_count += 1
                    idx += 1

    # 3. 다운로드
    output = io.BytesIO()
    prs_new.save(output)
    st.success(f"{match_count}개의 설명이 교체되었습니다!")
    st.download_button("완성된 PPTX 다운로드", output.getvalue(), 
                       file_name="Histology_Index_Result.pptx")