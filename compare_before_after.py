import pandas as pd
import os

# ════════════════════════════════════════════════════════════════
#  EMI 차단 필터 설치 전후 VoC 개선율 비교 스크립트 v2
#
#  [실행 순서]
#  1) main.py를 2025.01~2026.03 VoC 파일로 실행
#     → 결과 파일을 아래 BEFORE_FILE 이름으로 저장
#
#  2) main.py를 2026.04~2026.05 VoC 파일로 실행
#     → 결과 파일을 아래 AFTER_FILE 이름으로 저장
#
#  3) 이 스크립트를 두 결과 파일과 같은 폴더에서 실행
#     python compare_before_after.py
# ════════════════════════════════════════════════════════════════

BEFORE_FILE   = 'EMI차단필터_적용판정_최종결과_전기.xlsx'  # 설치 전 결과
AFTER_FILE    = 'EMI차단필터_적용판정_최종결과_후기.xlsx'  # 설치 후 결과
OUTPUT_FILE   = 'EMI_설치전후_개선율_비교.xlsx'

BEFORE_MONTHS = 3   # 2025.04 ~ 2026.06
AFTER_MONTHS  =  3   # 2026.04 ~ 2026.06

# 개선율 구분 기준 (월평균 VoC 감소율 기준)
# 70% 이상 감소 = VoC 소멸 수준
IMPROVE_THRESHOLD = 70

# ────────────────────────────────────────────────────────────────
print("=" * 60)
print("  EMI 차단 필터 설치 전후 개선율 비교 분석")
print(f"  설치 전: {BEFORE_MONTHS}개월 기준  |  설치 후: {AFTER_MONTHS}개월 기준")
print("=" * 60)

# ── 파일 존재 확인
for f in [BEFORE_FILE, AFTER_FILE]:
    if not os.path.exists(f):
        print(f"\n❌ 파일을 찾을 수 없습니다: {f}")
        print(f"   스크립트 상단의 파일명 변수를 확인하세요.")
        exit()

# ── 데이터 로드
df_b = pd.read_excel(BEFORE_FILE, sheet_name='판정결과')
df_a = pd.read_excel(AFTER_FILE,  sheet_name='판정결과')

# 컬럼명 공백·개행 제거
df_b.columns = df_b.columns.astype(str).str.replace('\n', '').str.strip()
df_a.columns = df_a.columns.astype(str).str.replace('\n', '').str.strip()

print(f"\n✅ 설치 전 판정 국사: {len(df_b)}개소")
print(f"✅ 설치 후 집계 국사: {len(df_a)}개소")

# 국사 컬럼명 통일 (inet_tie 소문자/대문자 모두 대응)
for df in [df_b, df_a]:
    for col in df.columns:
        if col.upper() in ['국사_INET_TIE', '국사_INET_TIE_텍스트']:
            df.rename(columns={col: '국사_INET_TIE'}, inplace=True)
            break
        if col.lower() == '국사_inet_tie':
            df.rename(columns={col: '국사_INET_TIE'}, inplace=True)
            break

# ── 필요 컬럼 추출
# 설치 전: 등급·패턴 정보 + 유효VoC
before_use = ['국사_INET_TIE', '장비모델', '판정등급', '권고', '신호점수',
              '비EMI제외후',
              '전력유도·절연불량', '서지·낙뢰', '자연회복',
              '복수포트동시', '단시간연속', '기능열화', '판정 근거 요약']

# 설치 후: 유효VoC만 필요
after_use  = ['국사_INET_TIE', '비EMI제외후']

bc = [c for c in before_use if c in df_b.columns]
ac = [c for c in after_use  if c in df_a.columns]

df_before = df_b[bc].copy().rename(columns={'비EMI제외후': '설치전_유효VoC'})
df_after  = df_a[ac].copy().rename(columns={'비EMI제외후': '설치후_유효VoC'})

# ── 병합 (설치 전 국사 기준 left join)
df = df_before.merge(df_after, on='국사_INET_TIE', how='left')

# 설치 후 VoC 없는 국사: 0건 처리 (필터 후 VoC 완전 소멸)
df['설치후_유효VoC'] = pd.to_numeric(df['설치후_유효VoC'], errors='coerce').fillna(0).astype(int)
df['설치전_유효VoC'] = pd.to_numeric(df['설치전_유효VoC'], errors='coerce').fillna(0).astype(int)

# ── 월평균 계산 (기간 보정 핵심)
df['설치전_월평균'] = (df['설치전_유효VoC'] / BEFORE_MONTHS).round(2)
df['설치후_월평균'] = (df['설치후_유효VoC'] / AFTER_MONTHS).round(2)

# ── 개선율 계산
def calc_rate(row):
    b = row['설치전_월평균']
    a = row['설치후_월평균']
    if pd.isna(b) or b == 0:
        return None  # 설치 전 VoC 없음 → 계산 불가
    rate = (b - a) / b * 100
    return round(rate, 1)

df['개선율(%)'] = df.apply(calc_rate, axis=1)

# ── 개선 구분
def judge(row):
    rate = row['개선율(%)']
    if pd.isna(rate):    return '-'
    if rate >= IMPROVE_THRESHOLD: return f'개선({IMPROVE_THRESHOLD}%↑)'
    if rate >= 30:       return '부분 개선(30~69%)'
    if rate >= 0:        return '소폭 개선(0~29%)'
    return '악화(VoC 증가)'

df['개선_구분'] = df.apply(judge, axis=1)

# ── 등급별 요약 출력
print(f"\n{'─'*60}")
print(f"  등급별 개선 결과  (월평균 기준: 설치전÷{BEFORE_MONTHS}개월, 설치후÷{AFTER_MONTHS}개월)")
print(f"{'─'*60}")

summary_rows = []
grade_label = {1:'1등급', 2:'2등급', 3:'3등급'}

for g in [1, 2, 3]:
    sub   = df[df['판정등급'] == g]
    valid = sub[sub['개선율(%)'].notna()]
    n     = len(sub)
    nv    = len(valid)
    if n == 0: continue

    avg_rate = valid['개선율(%)'].mean() if nv > 0 else 0
    개선수   = (valid['개선율(%)'] >= IMPROVE_THRESHOLD).sum()
    개선율   = round(개선수 / nv * 100, 1) if nv > 0 else 0
    악화수   = (valid['개선율(%)'] < 0).sum()

    print(f"\n  {grade_label[g]} ({n}개소, 유효 {nv}개소)")
    print(f"    월평균 개선율 평균  : {avg_rate:.1f}%")
    print(f"    개선({IMPROVE_THRESHOLD}%↑) 개소    : {개선수}개소 ({개선율}%)")
    print(f"    악화(VoC 증가) 개소 : {악화수}개소")

    summary_rows.append({
        '등급'          : grade_label[g],
        '전체 국사 수'  : n,
        '유효 국사 수'  : nv,
        '월평균 개선율(%)': round(avg_rate, 1),
        f'개선({IMPROVE_THRESHOLD}%↑) 개소' : 개선수,
        f'개선율({IMPROVE_THRESHOLD}%↑, %)' : 개선율,
        '악화 개소'     : 악화수,
    })

summary_df = pd.DataFrame(summary_rows)

# ── 정렬
df['판정등급_정렬'] = df['판정등급'].map({1:1, 2:2, 3:3, '1등급':1, '2등급':2, '3등급':3})
df = df.sort_values(by=['판정등급_정렬','개선율(%)'], ascending=[True, False])
df = df.drop(columns=['판정등급_정렬'])
df.insert(0, '순위', range(1, len(df)+1))

# ── 엑셀 출력
print(f"\n📁 결과 저장 중: {OUTPUT_FILE}")

# 행 색상
def row_color(row):
    g = row.get('판정등급', '')
    if g in [1, '1등급']:   c = '#FFC7CE'
    elif g in [2, '2등급']: c = '#FFEB9C'
    elif g in [3, '3등급']: c = '#C6EFCE'
    else:                    c = '#FFFFFF'
    return [f'background-color:{c}; border:1px solid #CCCCCC;'] * len(row)

# 개선율 색상
def rate_color(val):
    if pd.isna(val) or val == '': return ''
    try:
        v = float(val)
        if v >= IMPROVE_THRESHOLD: return 'background-color:#C6EFCE; font-weight:bold;'
        if v >= 30:                return 'background-color:#FFEB9C;'
        if v <  0:                 return 'background-color:#FFC7CE;'
    except: pass
    return ''

styled_main    = df.style.apply(row_color, axis=1) \
                         .applymap(rate_color, subset=['개선율(%)'])
styled_summary = summary_df.style.apply(
    lambda r: ['border:1px solid #CCCCCC; background-color:#F5F5F5;'] * len(r), axis=1)

with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
    styled_main.to_excel(writer, sheet_name='국사별_개선율', index=False)
    styled_summary.to_excel(writer, sheet_name='등급별_요약', index=False)

    # 컬럼 너비
    ws1 = writer.sheets['국사별_개선율']
    widths = [5, 26, 14, 7, 12, 6, 8, 8, 7, 7, 7, 7, 7, 7, 8, 8, 9, 12, 55]
    for i, w in enumerate(widths):
        ws1.set_column(i, i, min(w, 60))

    ws2 = writer.sheets['등급별_요약']
    for i, w in enumerate([10, 12, 12, 16, 16, 16, 12]):
        ws2.set_column(i, i, w)

print(f"\n✅ 완료! → {OUTPUT_FILE}")
print(f"   시트 1: 국사별_개선율  (국사별 월평균 설치전·후 비교)")
print(f"   시트 2: 등급별_요약    (1·2·3등급 개선율 요약)")
print("=" * 60)
