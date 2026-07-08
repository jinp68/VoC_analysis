import pandas as pd
import numpy as np
import glob
import os
import time

# 1. 파일 경로 설정
target_file_path = '분석대상.xlsx'
voc_files_path = './*.xlsx'

print("🚀 데이터 분석 스크립트를 시작합니다...")
start_time = time.time()

# 2. [분석대상] 데이터 로드
try:
    target_df_raw = pd.read_excel(target_file_path, header=None)
    target_series = target_df_raw.iloc[:, -1].dropna()
    target_list = [x.strip() for x in target_series.tolist() if '국사_inet_tie' not in str(x).lower()]
    target_list = list(set(target_list))
    print(f"✅ 분석대상(국사_inet_tie) {len(target_list)}개 로딩 완료.")
except Exception as e:
    print(f"❌ 분석대상 파일 읽기 실패: {e}")
    target_list = []

# 3. [VOC 데이터] 전체 로드 및 병합 (특정 시트 우선순위 자동 탐색)
voc_files = [f for f in glob.glob(voc_files_path) if '분석대상' not in f]
print(f"📂 총 {len(voc_files)}개의 VOC 파일을 찾았습니다. 순차적으로 읽어옵니다.")

df_list = []
target_sheets = ["B2B기술지원팀 요청", "원본"]

for i, file in enumerate(voc_files):
    print(f"  [{i + 1}/{len(voc_files)}] 읽는 중: {file} ... ", end="")
    try:
        xls = pd.ExcelFile(file)
        available_sheets = xls.sheet_names

        sheet_to_read = None
        for sheet in target_sheets:
            if sheet in available_sheets:
                sheet_to_read = sheet
                break

        if sheet_to_read:
            df = pd.read_excel(xls, sheet_name=sheet_to_read)

            # 🌟 [핵심 수정] 병합 전(pre-concat)에 컬럼명 공백 제거 및 이름 통일
            df.columns = df.columns.astype(str).str.strip()
            for col in df.columns:
                # 대소문자 상관없이 매칭하여 하나로 통일
                if col.upper() in ['국사_TIE', '국사_INET_TIE', '국사_INET_TIE_텍스트']:
                    df.rename(columns={col: '국사_inet_tie'}, inplace=True)
                    break  # 매칭되는 컬럼 하나만 변경하고 중단 (중복 방지)

            if 'VOC접수일시' in df.columns:
                df_list.append(df)
                print(f"완료 ('{sheet_to_read}' 시트 적용)")
            else:
                print(f"건너뜀 ('{sheet_to_read}' 시트에 'VOC접수일시' 컬럼이 없음)")
        else:
            print(f"건너뜀 (대상 시트 {target_sheets} 가 모두 존재하지 않음)")

    except Exception as e:
        print(f"실패 (Error: {e})")
        continue

if df_list:
    voc_df = pd.concat(df_list, ignore_index=True)
    print(f"✅ 데이터 병합 완료! (총 {len(voc_df):,}건의 데이터)")
else:
    print("❌ 읽어온 VOC 데이터가 없습니다. 스크립트를 종료합니다.")
    exit()

# 🌟 [핵심 수정] 혹시 모를 중복 컬럼 완전 제거 (에러 원인 원천 차단)
voc_df = voc_df.loc[:, ~voc_df.columns.duplicated()].copy()

if '국사_inet_tie' not in voc_df.columns:
    print("\n❌ 치명적 오류: 원본 엑셀 시트에 매칭할 '국사_TIE' 또는 '국사_inet_tie' 관련 컬럼이 없습니다.")
    print(f"💡 현재 엑셀에 있는 실제 컬럼명들: {list(voc_df.columns)}")
    exit()

# 필수 컬럼 결측치 처리
cols_to_fill = ['VOC고장원인유형', 'VOC고장수리내용유형', 'VOC고장원인소분류', 'VOC고장시설유형', '포트번호', '국사_inet_tie']
for col in cols_to_fill:
    if col in voc_df.columns:
        voc_df[col] = voc_df[col].fillna('').astype(str)

# 날짜 형식 변환
print("⏳ 날짜/시간 데이터를 변환하고 있습니다...")
voc_df['VOC접수일시_str'] = voc_df['VOC접수일시'].astype(str)
voc_df['접수_Date'] = voc_df['VOC접수일시_str'].str[:10]
voc_df['접수일시_DT'] = pd.to_datetime(voc_df['VOC접수일시_str'], errors='coerce', format='mixed')

# 4. [사전 필터링] 기술TT만 남기기
voc_df = voc_df[voc_df['VOC유형'] == '기술TT'].copy()
initial_voc_count = voc_df[voc_df['국사_inet_tie'] != ''].groupby('국사_inet_tie').size().to_dict()

print(f"✅ 전처리 완료! (여기까지 소요 시간: {time.time() - start_time:.1f}초)")
print("-" * 50)


# 5. [STEP 1] 비EMI 확정 제거 로직 함수
def is_non_emi(row):
    cause = row['VOC고장원인유형']
    repair = row['VOC고장수리내용유형']
    sub_cause = row['VOC고장원인소분류']
    facility = row['VOC고장시설유형']

    if any(kw in cause for kw in ['바이러스', 'PC포멧', 'TV불량', '어뎁터불량', '고객부주의', '사용미숙', '분실', '제품불량(제조사)']): return True
    if '단말' in cause and '불량' in cause and any(kw in repair for kw in ['교체(모뎀', 'AP교체', '어뎁터교체']): return True
    if '비고장' in cause and any(kw in repair for kw in ['TOK', '고객취소', '수리거부']): return True
    if '문의성' in cause: return True
    if '재해공사기타피해' in sub_cause and any(kw in repair for kw in ['선로재구성', 'LAN케이블', '입력단자']): return True
    if '장애/공사/피해' in cause and '광케이블' in facility and '회선정비' in repair: return True
    return False


print("🔍 비EMI 패턴을 필터링 중입니다...")
voc_df['비EMI_제외여부'] = voc_df.apply(is_non_emi, axis=1)
valid_voc_df = voc_df[voc_df['비EMI_제외여부'] == False].copy()
print(f"✅ 비EMI 제외 완료 (남은 유효 VoC: {len(valid_voc_df):,}건)")

# 6. [STEP 2 & 3] 국사별 패턴 검출 및 등급 판정
print("⚙️ 국사별 패턴 분석 및 등급 판정을 진행합니다...")
results = []

for idx, target in enumerate(target_list):
    if (idx + 1) % 50 == 0:
        print(f"  ... {idx + 1}/{len(target_list)} 개 국사 분석 완료")

    target_data = valid_voc_df[valid_voc_df['국사_inet_tie'] == target].copy()

    total_initial = initial_voc_count.get(target, 0)
    total_valid = len(target_data)
    excluded_count = total_initial - total_valid

    if '장비모델' in target_data.columns and not target_data.empty:
        model_name = target_data['장비모델'].iloc[0]
        model_name = model_name if str(model_name).strip() != '' else '-'
    else:
        model_name = '-'

    if total_valid == 0:
        results.append({
            '국사_INET_TIE': target, '장비모델': model_name, '판정등급': 3, '권고': '추가 진단 필요',
            '신호점수': 0, '설치전VoC': total_initial, '비EMI제외후': 0,
            '전력유도·절연불량': '-', '서지·낙뢰': '-', '자연회복': '-',
            '복수포트동시': '-', '단시간연속': '-', '기능열화': '-',
            '판정 근거 요약': f"비EMI {excluded_count}건 제외 | 유효 VoC 없음 [신호점수:0]" if excluded_count > 0 else "유효 VoC 없음 [신호점수:0]"
        })
        continue

    score = 0
    reasons = []

    pat_a_cnt = target_data['VOC고장원인유형'].str.contains('전력유도|절연불량|LAN환경불량').sum()
    if pat_a_cnt > 0: score += 4; reasons.append(f"전력유도·절연불량 직접기재 {pat_a_cnt}건")

    pat_b_cnt = target_data['VOC고장원인유형'].str.contains('낙뢰|정전').sum()
    if pat_b_cnt > 0: score += 3; reasons.append(f"서지·낙뢰 직접기재 {pat_b_cnt}건")

    target_data = target_data.sort_values('접수일시_DT')
    pat_c_cnt = 0
    for i in range(len(target_data) - 1):
        row1 = target_data.iloc[i]
        row2 = target_data.iloc[i + 1]
        if pd.notnull(row1['접수일시_DT']) and pd.notnull(row2['접수일시_DT']):
            time_diff = (row2['접수일시_DT'] - row1['접수일시_DT']).total_seconds() / 3600
            if time_diff <= 4 and row1['포트번호'] != row2['포트번호'] and row1['포트번호'] != '' and row2['포트번호'] != '':
                pat_c_cnt += 1
    if pat_c_cnt >= 1: score += 3; reasons.append(f"단시간연속 {pat_c_cnt}회")

    daily_ports = target_data[target_data['포트번호'] != ''].groupby('접수_Date')['포트번호'].nunique()
    pat_d_cnt = (daily_ports >= 2).sum()
    if pat_d_cnt >= 2:
        score += 4; reasons.append(f"복수포트동시 {pat_d_cnt}회")
    elif pat_d_cnt == 1:
        score += 3; reasons.append(f"복수포트동시 1회")

    target_data['is_nat_rec'] = target_data['VOC고장원인유형'].str.contains('자연회복') | (
                target_data['VOC고장원인유형'].str.contains('접속불량') & target_data['VOC고장수리내용유형'].str.contains('재접속'))
    nat_rec_cnt = target_data['is_nat_rec'].sum()
    if nat_rec_cnt >= 3:
        score += 4; reasons.append(f"자연회복반복 {nat_rec_cnt}건")
    elif nat_rec_cnt == 2:
        score += 3; reasons.append(f"자연회복 {nat_rec_cnt}건")
    elif nat_rec_cnt == 1:
        score += 1; reasons.append(f"자연회복 1건")

    target_data['is_deg'] = target_data['VOC고장원인소분류'].str.contains('기능열화') | target_data['VOC고장수리내용유형'].str.contains(
        '불복구제거\\(RESET\\)')
    deg_cnt = target_data['is_deg'].sum()
    if deg_cnt >= 3:
        score += 2; reasons.append(f"기능열화·RESET {deg_cnt}건")
    elif deg_cnt == 2:
        score += 1; reasons.append(f"기능열화·RESET 2건")

    if total_valid >= 5: score += 1; reasons.append("고빈도 가점(+1)")

    grade = 3
    recommend = "추가 진단 필요"

    if score >= 7 or pat_a_cnt > 0 or pat_b_cnt > 0:
        grade = 1;
        recommend = "즉시 적용 권고"
    elif grade != 1 and (3 <= score <= 6 or (nat_rec_cnt >= 1 and total_valid >= 4) or deg_cnt >= 2):
        grade = 2;
        recommend = "선제 적용 권고"

    if excluded_count > 0: reasons.append(f"비EMI {excluded_count}건 제외")
    summary_text = " | ".join(reasons) + f" [신호점수:{score}]" if reasons else f"해당패턴 없음 [신호점수:{score}]"

    results.append({
        '국사_INET_TIE': target, '장비모델': model_name, '판정등급': grade, '권고': recommend,
        '신호점수': score, '설치전VoC': total_initial, '비EMI제외후': total_valid,
        '전력유도·절연불량': pat_a_cnt if pat_a_cnt > 0 else '-',
        '서지·낙뢰': pat_b_cnt if pat_b_cnt > 0 else '-',
        '자연회복': nat_rec_cnt if nat_rec_cnt > 0 else '-',
        '복수포트동시': pat_d_cnt if pat_d_cnt > 0 else '-',
        '단시간연속': pat_c_cnt if pat_c_cnt > 0 else '-',
        '기능열화': deg_cnt if deg_cnt > 0 else '-',
        '판정 근거 요약': summary_text
    })

# 7. [STEP 4] 데이터프레임 변환 및 정렬
result_df = pd.DataFrame(results)
result_df = result_df.sort_values(by=['판정등급', '설치전VoC'], ascending=[True, False])
result_df.insert(0, '순위', range(1, len(result_df) + 1))

grade_counts = result_df['판정등급'].value_counts()
summary_df = pd.DataFrame({
    '항목': [
        '총 분석 국사 수', '1등급 개소수', '2등급 개소수', '3등급 개소수',
        '패턴A(전력/절연) 해당', '패턴B(서지/낙뢰) 해당', '패턴C(단시간연속) 해당',
        '패턴D(복수포트동시) 해당', '패턴E(자연회복/기능열화) 해당'
    ],
    '값': [
        len(result_df),
        grade_counts.get(1, 0),
        grade_counts.get(2, 0),
        grade_counts.get(3, 0),
        len(result_df[result_df['전력유도·절연불량'] != '-']),
        len(result_df[result_df['서지·낙뢰'] != '-']),
        len(result_df[result_df['단시간연속'] != '-']),
        len(result_df[result_df['복수포트동시'] != '-']),
        len(result_df[(result_df['자연회복'] != '-') | (result_df['기능열화'] != '-')])
    ]
})

# 8. 엑셀 파일 저장 (폴더 생성, 중복 방지, 색상+테두리, 열 너비 자동 조정 적용)
output_folder = 'EMI차단필터_적용판정_최종결과'
base_filename = 'EMI차단필터_적용판정_최종결과'
extension = '.xlsx'

if not os.path.exists(output_folder):
    os.makedirs(output_folder)

output_path = os.path.join(output_folder, base_filename + extension)
counter = 1
while os.path.exists(output_path):
    output_path = os.path.join(output_folder, f"{base_filename}_{counter}{extension}")
    counter += 1


def highlight_rows(row):
    if row['권고'] == '즉시 적용 권고':
        color = '#FFC7CE'  # 연한 빨강
    elif row['권고'] == '선제 적용 권고':
        color = '#FFEB9C'  # 연한 노랑
    elif row['권고'] == '추가 진단 필요':
        color = '#C6EFCE'  # 연한 초록
    else:
        color = '#FFFFFF'  # 기본 흰색
    return [f'background-color: {color}; border: 1px solid black;'] * len(row)


def add_border(row):
    return ['border: 1px solid black; background-color: #FFFFFF;'] * len(row)


styled_result_df = result_df.style.apply(highlight_rows, axis=1)
styled_summary_df = summary_df.style.apply(add_border, axis=1)

with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
    styled_result_df.to_excel(writer, sheet_name='판정결과', index=False)
    styled_summary_df.to_excel(writer, sheet_name='요약', index=False)

    worksheet = writer.sheets['판정결과']
    for i, col in enumerate(result_df.columns):
        column_width = max(result_df[col].astype(str).map(len).max(), len(str(col))) + 2
        worksheet.set_column(i, i, min(column_width, 60))

    summary_worksheet = writer.sheets['요약']
    summary_worksheet.set_column(0, 0, 28)
    summary_worksheet.set_column(1, 1, 15)

print(f"🎉 모든 분석 완료! 총 소요 시간: {time.time() - start_time:.1f}초")
print(f"📁 파일이 저장되었습니다: {output_path}")