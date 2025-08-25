# conversion_backend.py (수정된 버전)
import os
import zipfile
import tempfile
import shutil
import re
import xml.etree.ElementTree as ET
import pyhwpx

def convert_hwp_to_hwpx(hwp_path, temp_dir):
    """ .hwp 파일을 .hwpx 파일로 변환하여 임시 폴더에 저장합니다. """
    try:
        hwp = pyhwpx.Hwp()
        hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        
        filename = os.path.basename(hwp_path)
        hwpx_filename = f"{os.path.splitext(filename)[0]}.hwpx"
        hwpx_path = os.path.join(temp_dir, hwpx_filename)

        hwp.Open(hwp_path)
        hwp.SaveAs(hwpx_path, "HWPX")
        hwp.Quit()
        return hwpx_path
    except Exception as e:
        print(f"HWP -> HWPX 변환 오류: {e}")
        return None

def extract_table_data_advanced(table_element, ns_pattern, log_callback=None):
    """ 향상된 표 데이터 추출 함수 - 다중 접근 방식 사용 """
    
    def safe_log(message):
        if log_callback:
            log_callback(f"[표 파싱] {message}")
    
    # 방법 1: rowCnt, colCnt 속성 기반 (기존 방식)
    rows = int(table_element.get('rowCnt', 0))
    cols = int(table_element.get('colCnt', 0))
    
    safe_log(f"표 크기: {rows}행 x {cols}열")
    
    if rows == 0 or cols == 0:
        safe_log("표 크기가 0이므로 대안 방법 시도")
        # 방법 2: 실제 tr, tc 요소 개수로 크기 추정
        tr_elements = []
        for elem in table_element.iter():
            if ns_pattern.sub('', elem.tag) == 'tr':
                tr_elements.append(elem)
        
        if tr_elements:
            rows = len(tr_elements)
            max_cols = 0
            for tr in tr_elements:
                col_count = 0
                for tc in tr.iter():
                    if ns_pattern.sub('', tc.tag) == 'tc':
                        col_count += 1
                max_cols = max(max_cols, col_count)
            cols = max_cols
            safe_log(f"대안 방법으로 추정된 표 크기: {rows}행 x {cols}열")
    
    if rows == 0 or cols == 0:
        safe_log("표 크기를 확정할 수 없음")
        return []
    
    # 2차원 배열 초기화
    table_data = [["" for _ in range(cols)] for _ in range(rows)]
    
    # 방법 1: rowIdx, colIdx 속성 기반 셀 배치
    positioned_cells = 0
    for tc in table_element.iter():
        if ns_pattern.sub('', tc.tag) == 'tc':
            row_idx = tc.get('rowIdx')
            col_idx = tc.get('colIdx')
            
            if row_idx is not None and col_idx is not None:
                row_idx = int(row_idx)
                col_idx = int(col_idx)
                
                # 셀 내부 텍스트 추출
                cell_text = ""
                for t in tc.iter():
                    if ns_pattern.sub('', t.tag) == 't' and t.text:
                        cell_text += t.text.strip() + " "
                
                # 유효한 범위 내에서만 배치
                if 0 <= row_idx < rows and 0 <= col_idx < cols:
                    table_data[row_idx][col_idx] = cell_text.strip()
                    positioned_cells += 1
                    safe_log(f"셀 배치: [{row_idx}][{col_idx}] = '{cell_text.strip()[:20]}...'")
    
    safe_log(f"위치 기반 방식으로 배치된 셀 수: {positioned_cells}")
    
    # 방법 2: 위치 기반 배치가 실패했으면 순서 기반 배치
    if positioned_cells == 0:
        safe_log("위치 기반 배치 실패, 순서 기반 배치 시도")
        
        # tr 요소들을 순서대로 처리
        row_idx = 0
        for elem in table_element.iter():
            if ns_pattern.sub('', elem.tag) == 'tr' and row_idx < rows:
                col_idx = 0
                # 현재 tr 내의 tc 요소들 처리
                for tc in elem.iter():
                    if ns_pattern.sub('', tc.tag) == 'tc' and col_idx < cols:
                        cell_text = ""
                        for t in tc.iter():
                            if ns_pattern.sub('', t.tag) == 't' and t.text:
                                cell_text += t.text.strip() + " "
                        
                        table_data[row_idx][col_idx] = cell_text.strip()
                        safe_log(f"순서 기반 셀 배치: [{row_idx}][{col_idx}] = '{cell_text.strip()[:20]}...'")
                        col_idx += 1
                row_idx += 1
    
    # 방법 3: 최후 수단 - 모든 tc에서 텍스트 추출하여 순서대로 배치
    if all(all(cell == "" for cell in row) for row in table_data):
        safe_log("순서 기반 배치도 실패, 단순 순차 배치 시도")
        
        all_cells_text = []
        for tc in table_element.iter():
            if ns_pattern.sub('', tc.tag) == 'tc':
                cell_text = ""
                for t in tc.iter():
                    if ns_pattern.sub('', t.tag) == 't' and t.text:
                        cell_text += t.text.strip() + " "
                if cell_text.strip():
                    all_cells_text.append(cell_text.strip())
        
        # 추출된 텍스트를 순서대로 배치
        for i, text in enumerate(all_cells_text):
            if i < rows * cols:
                row_idx = i // cols
                col_idx = i % cols
                table_data[row_idx][col_idx] = text
                safe_log(f"순차 배치: [{row_idx}][{col_idx}] = '{text[:20]}...'")
    
    # 빈 행 제거
    table_data = [row for row in table_data if any(cell.strip() for cell in row)]
    
    safe_log(f"최종 표 데이터: {len(table_data)}행")
    return table_data

def table_to_markdown(table_data):
    """ 2차원 리스트를 Markdown 테이블 형식으로 변환합니다. """
    if not table_data or not table_data[0]:
        return ""
    
    markdown = ""
    # 헤더 행
    markdown += "| " + " | ".join(str(cell) for cell in table_data[0]) + " |\n"
    # 구분선
    markdown += "| " + " | ".join(["---"] * len(table_data[0])) + " |\n"
    # 데이터 행들
    for row in table_data[1:]:
        markdown += "| " + " | ".join(str(cell) for cell in row) + " |\n"
    
    return markdown

def convert_hwpx_to_md(hwpx_path, output_dir, log_callback=None):
    """ .hwpx 파일을 파싱하여 표 구조를 유지한 .md 파일로 변환합니다. """
    temp_dir = "temp_hwpx_extract"
    os.makedirs(temp_dir, exist_ok=True)
    temp_zip_file = None
    
    def safe_log(message):
        if log_callback:
            log_callback(message)
    
    try:
        # 임시 ZIP 파일 생성 및 압축 해제
        temp_zip_file = tempfile.mktemp(suffix='.zip')
        shutil.copy2(hwpx_path, temp_zip_file)
        
        with zipfile.ZipFile(temp_zip_file, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)
        
        result_text = ""
        # 네임스페이스 제거를 위한 정규표현식 패턴
        ns_pattern = re.compile(r'\{.*?\}')
        
        # Contents 폴더에서 section*.xml 파일들 찾기
        section_files = []
        contents_dir = os.path.join(temp_dir, "Contents")
        
        if not os.path.exists(contents_dir):
            raise Exception(f"Contents 폴더를 찾을 수 없습니다: {contents_dir}")
        
        for file in os.listdir(contents_dir):
            if file.startswith("section") and file.endswith(".xml"):
                section_files.append(os.path.join(contents_dir, file))
        
        if not section_files:
            raise Exception("section*.xml 파일을 찾을 수 없습니다.")
        
        safe_log(f"{len(section_files)}개의 section 파일 발견")
        
        # section 파일들을 순서대로 처리
        table_count = 0
        for section_file in sorted(section_files):
            safe_log(f"처리 중: {os.path.basename(section_file)}")
            tree = ET.parse(section_file)
            root = tree.getroot()
            
            # 모든 요소를 순회하면서 텍스트와 표 추출
            for element in root.iter():
                tag = ns_pattern.sub('', element.tag)
                
                # 텍스트 요소 처리
                if tag == 't':
                    if element.text:
                        result_text += element.text + "\n"
                
                # 표 요소 처리
                elif tag == 'tbl':
                    table_count += 1
                    safe_log(f"표 #{table_count} 처리 시작")
                    result_text += "\n"
                    
                    table_data = extract_table_data_advanced(element, ns_pattern, log_callback)
                    if table_data:
                        safe_log(f"표 #{table_count} 데이터 추출 성공: {len(table_data)}행")
                        result_text += table_to_markdown(table_data)
                        result_text += "\n"
                    else:
                        safe_log(f"표 #{table_count} 데이터 추출 실패")
        
        safe_log(f"총 {table_count}개의 표 처리 완료")
        
        # 결과가 비어있으면 오류 메시지 추가
        if not result_text.strip():
            result_text = "**주의**: 이 문서에서 추출된 내용이 없습니다. 복잡한 구조의 문서일 수 있습니다."
        
        # 최종 Markdown 파일 저장
        filename = os.path.basename(hwpx_path)
        md_filename = f"{os.path.splitext(filename)[0]}.md"
        md_path = os.path.join(output_dir, md_filename)
        
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(result_text)
        
        return md_path
        
    except Exception as e:
        raise Exception(f"HWPX -> MD 변환 오류: {e}")
    
    finally:
        # 임시 파일 및 폴더 정리
        if temp_zip_file and os.path.exists(temp_zip_file):
            os.remove(temp_zip_file)
        if os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)

# conversion_backend.py (process_file 함수만 수정)

def process_file(input_path, output_dir, log_callback):
    """ 단일 파일을 처리하는 메인 컨트롤러 함수 """
    filename = os.path.basename(input_path)
    log_callback(f"'{filename}' 파일 변환 시작...")

    # --- 추가된 부분: 임시 파일 관리를 위한 변수 ---
    temp_hwpx_dir = None
    hwpx_path_to_process = None
    # ---------------------------------------------

    try:
        # 1. 입력 파일 타입 확인 및 HWP -> HWPX 변환
        if input_path.lower().endswith('.hwp'):
            log_callback("hwp -> hwpx 변환 중...")
            
            # --- 수정된 부분: 임시 폴더 경로를 변수에 저장 ---
            temp_hwpx_dir = os.path.join(output_dir, "temp_hwpx")
            os.makedirs(temp_hwpx_dir, exist_ok=True)
            hwpx_path_to_process = convert_hwp_to_hwpx(input_path, temp_hwpx_dir)
            # ------------------------------------------------

            if not hwpx_path_to_process:
                raise Exception("HWP를 HWPX로 변환하는 데 실패했습니다.")
        elif input_path.lower().endswith('.hwpx'):
            hwpx_path_to_process = input_path
        else:
            log_callback(f"지원하지 않는 파일 형식입니다: {filename}")
            return

        # 2. HWPX -> MD 변환
        if hwpx_path_to_process:
            log_callback("hwpx -> md 변환 중...")
            md_path = convert_hwpx_to_md(hwpx_path_to_process, output_dir, log_callback)
            log_callback(f"✅ 변환 성공: {os.path.basename(md_path)}")

    except Exception as e:
        log_callback(f"❌ 변환 실패: {filename} (오류: {e})")
    finally:
        # --- 추가된 부분: 모든 작업 완료 후 임시 폴더 정리 ---
        if temp_hwpx_dir and os.path.exists(temp_hwpx_dir):
            try:
                shutil.rmtree(temp_hwpx_dir)
                log_callback(f"임시 폴더 '{os.path.basename(temp_hwpx_dir)}'를 삭제했습니다.")
            except Exception as e:
                log_callback(f"임시 폴더 삭제 실패: {e}")
        # ---------------------------------------------------
