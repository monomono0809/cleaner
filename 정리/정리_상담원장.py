# -*- coding: utf-8 -*-
"""상담원장_2025.xlsx 정리 스크립트.

돌리는 법 (cleaner 폴더에서):   python 정리/정리_상담원장.py
원본(../messy/상담원장_2025.xlsx)은 읽기만 한다. 결과는 정리본/ 에 새로 쓴다.
같은 원본으로 몇 번 돌려도 결과 파일이 같다 (시각 · 난수 없음).

결정 기록 (../my-wiki/decisions/)
  d-005  처리상태: 종결=완료, 대기=보류 (CS기획팀 답)
  d-006  처리시간 음수는 지우지 않는다. 값은 그대로 두고 _표시 칸에 이유
  d-007  만족도 6~10점은 지우지 않는다. _표시 칸에 이유, 평균 만족도에서는 뺀다
  d-008  칸 이름은 원본 그대로
  d-009  고객번호 앞뒤 공백을 없앤다
작성기준 시트에 적힌 것
  - 테스트 접수: 상담원ID AG999
  - 중복 추출 / 처리상태 변경으로 같은 접수번호가 여러 줄: 최종수정일이 늦은 줄이 최신
  - 전화 채널은 2025-07-01 접수분부터 상담시간이 초 단위
  - 재문의는 2025-03-01 접수분부터 기록
  - 만족도 0 · «-» · «미응답» 은 미응답
"""
import hashlib
import sys
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
SRC = (ROOT / '..' / 'messy' / '상담원장_2025.xlsx').resolve()
OUT = ROOT / '정리본'

# d-006 · d-007 에 적힌 표시 줄 수. 2025 원장에서만 맞춰 본다 (다른 파일이면 건너뜀)
EXPECT_MARKS = {'처리시간 음수': 6, '만족도 6~10점': 14}
MARK_NEG = '처리시간 음수: 틀린 값이지만 진짜 값은 모름 (d-006)'
MARK_SAT = '만족도 6~10점: NPS를 잘못 넣은 것으로 보이나 확인하지 못함 (d-007)'

CHANNEL = {'전화': '전화', '유선': '전화', '전화상담': '전화', 'TEL': '전화',
           '챗봇': '챗봇', 'chatbot': '챗봇', 'Chatbot': '챗봇', '챗 봇': '챗봇',
           '앱': '앱', '모바일앱': '앱', 'app': '앱', 'APP': '앱',
           '이메일': '이메일', 'e-mail': '이메일', 'E-mail': '이메일', '메일': '이메일'}
STATUS = {'완료': '완료', '처리완료': '완료', '종결': '완료',          # d-005
          '진행중': '진행중', '처리중': '진행중',
          '보류': '보류', '대기': '보류'}                           # d-005
REGION = {'경기도': '경기', '서울시': '서울', '서울특별시': '서울'}
YN = {'Y': 'Y', '예': 'Y', 'TRUE': 'Y', 'N': 'N', '아니오': 'N', 'FALSE': 'N'}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def text(s):
    """칸 값을 비교용 글자로 (빈칸은 빈 글자)."""
    return s.map(lambda v: '' if pd.isna(v) else str(v))


def main():
    before = sha(SRC)
    raw = pd.read_excel(SRC, sheet_name='원장', dtype=object)
    raw.insert(0, '원본_엑셀행', raw.index + 2)           # 머리글이 1행
    cols = [c for c in raw.columns if c != '원본_엑셀행']
    n_raw = len(raw)

    df = raw.copy()
    removed = []                                          # (DataFrame, 이유)

    # 1. 테스트 접수
    t = df['상담원ID'].astype(str).str.strip() == 'AG999'
    removed.append((raw.loc[df[t].index], '테스트 접수 (상담원ID AG999)'))
    df = df[~t].copy()

    # 2. 날짜 표기를 먼저 맞춘 뒤에 중복을 센다 (거꾸로 하면 중복이 적게 잡힌다)
    df['접수일'] = pd.to_datetime(
        df['접수일'].astype(str).str.strip().str.replace(r'[/.]', '-', regex=True),
        format='%Y-%m-%d').dt.strftime('%Y-%m-%d')

    # 3. 접수일 표기만 다른 완전 중복 (12월 초 중복 추출)
    key = text(df[cols[0]]).str.strip()
    for c in cols[1:]:
        key = key + '\x1f' + text(df[c]).str.strip()
    dup = key.duplicated(keep='first')
    removed.append((raw.loc[df[dup].index], '같은 접수번호 중복 추출 (모든 칸이 같은 줄 하나만 남김)'))
    df = df[~dup].copy()

    # 4. 같은 접수번호의 이전 처리상태 줄 (최종수정일이 늦은 줄이 최신)
    df = df.sort_values(['접수번호', '최종수정일', '원본_엑셀행'], kind='mergesort')
    old = df.duplicated('접수번호', keep='last')
    removed.append((raw.loc[df[old].index], '같은 접수번호의 이전 처리상태 줄 (최종수정일이 더 늦은 줄을 남김)'))
    df = df[~old].copy()
    assert df['접수번호'].is_unique

    # 5. 칸 정리
    df['접수채널'] = df['접수채널'].astype(str).str.strip().map(CHANNEL)
    df['고객번호'] = df['고객번호'].astype(str).str.strip()                       # d-009
    df['상담원팀'] = df['상담원팀'].astype(str).str.replace(' ', '', regex=False)
    df['지역'] = df['지역'].replace(REGION)
    df['월정액'] = (df['월정액'].astype(str).str.replace(r'[,원]', '', regex=True)
                    .replace('nan', np.nan).astype(float).astype('Int64'))
    df['처리상태'] = df['처리상태'].astype(str).str.strip().map(STATUS)            # d-005
    df['재문의'] = df['재문의'].astype(str).str.strip().str.upper().map(YN)
    df['NPS'] = pd.to_numeric(df['NPS'], errors='coerce').astype('Int64')
    assert df['접수채널'].notna().all() and df['처리상태'].notna().all()

    # 상담시간: 전화 · 7/1 이후는 초 -> 분 (날짜와 채널로 가른다)
    df['상담시간'] = df['상담시간'].astype(float)
    sec = (df['접수채널'] == '전화') & (df['접수일'] >= '2025-07-01')
    df.loc[sec, '상담시간'] = (df.loc[sec, '상담시간'] / 60).round(4)

    # 처리시간: 음수는 지우지 않고 표시 (d-006)
    df['처리시간'] = pd.to_numeric(df['처리시간'])
    mark_neg = df['처리시간'] < 0

    # 만족도: 0 · - · 미응답 은 빈칸, 6~10점은 값을 두고 표시 (d-007)
    s = pd.to_numeric(df['만족도'].astype(str).str.replace('점', '', regex=False).str.strip(),
                      errors='coerce')
    s = s.where(s != 0)
    mark_sat = s > 5
    df['만족도'] = s.astype('Int64')

    mark = pd.Series('', index=df.index)
    mark = mark.mask(mark_neg, MARK_NEG)
    mark = mark.mask(mark_sat, MARK_SAT)
    mark = mark.mask(mark_neg & mark_sat, MARK_NEG + ' / ' + MARK_SAT)
    df['_표시'] = mark

    counts = {'처리시간 음수': int(mark_neg.sum()), '만족도 6~10점': int(mark_sat.sum())}
    if SRC.name == '상담원장_2025.xlsx':
        assert counts == EXPECT_MARKS, f'표시 줄 수가 결정 기록과 다릅니다: {counts} != {EXPECT_MARKS}'

    # 6. 줄 수 맞추기
    n_removed = sum(len(r) for r, _ in removed)
    assert n_raw - n_removed == len(df), '줄 수가 맞지 않습니다'

    df = df.sort_values(['접수일', '접수시각', '접수번호'], kind='mergesort')
    clean = df[cols + ['_표시']]

    # 7. 쓰기
    OUT.mkdir(exist_ok=True)
    clean.to_csv(OUT / '상담원장_정리.csv', index=False, encoding='utf-8-sig', lineterminator='\n')
    parts = []
    for r, why in removed:
        r = r.copy()
        r['지운이유'] = why
        parts.append(r)
    gone = pd.concat(parts).sort_values('원본_엑셀행')
    gone.to_csv(OUT / '지운줄.csv', index=False, encoding='utf-8-sig', lineterminator='\n')

    # 8. 다섯 숫자 + 고객 수
    n = len(clean)
    rq = clean[clean['접수일'] >= '2025-03-01']['재문의'].dropna()
    sat = clean.loc[~mark_sat.reindex(clean.index), '만족도'].dropna()
    done = clean['처리상태'] == '완료'
    nums = {
        '상담 건수': n,
        '평균 상담시간(분)': float(clean['상담시간'].mean()),
        '재문의율(%)': float((rq == 'Y').mean() * 100),
        '재문의 분자': int((rq == 'Y').sum()), '재문의 분모': len(rq),
        '평균 만족도': float(sat.astype(float).mean()), '만족도 응답': len(sat),
        '완료율(%)': float(done.mean() * 100),
        '완료 건수': int(done.sum()),
        '고객 수': int(clean['고객번호'].nunique()),
    }

    # 칸마다 바뀐 줄 수 (남은 줄 기준, 원본 글자와 다른 줄)
    kept_raw = raw.loc[clean.index]
    changed = {}
    for c in cols:
        a, b = text(kept_raw[c]), text(clean[c])
        if c in ('상담시간', '처리시간', 'NPS'):
            a = a.map(lambda v: float(v) if v not in ('', '-', '미응답') else v)
            b = b.map(lambda v: float(v) if v != '' else v)
        elif c == '만족도':
            a = a.map(lambda v: v.replace('점', '') if v else v)
            a = a.where(~a.isin(['0', '-', '미응답']), '')
        k = int((a != b).sum())
        if k:
            changed[c] = k

    md = []
    md.append('# 변경 요약 — 상담원장_2025.xlsx')
    md.append('')
    md.append('원본은 읽기만 했습니다. 같은 원본으로 다시 돌리면 이 파일을 포함해 결과가 같습니다.')
    md.append('')
    md.append('## 줄 수 맞추기')
    md.append('')
    md.append('| 단계 | 줄 수 |')
    md.append('|---|---|')
    md.append(f'| 원본 (원장 시트) | {n_raw:,} |')
    for r, why in removed:
        md.append(f'| − {why} | −{len(r):,} |')
    md.append(f'| 지운 줄 합계 | {n_removed:,} |')
    md.append(f'| 정리본 | {n:,} |')
    md.append('')
    md.append(f'{n_raw:,} − {n_removed:,} = {n:,}. 지운 줄은 `지운줄.csv`에 이유와 함께 있습니다.')
    md.append('')
    md.append('## 단위가 바뀐 줄 — 사용하는 사람이 꼭 알 것')
    md.append('')
    md.append(f'- `상담시간` 칸은 이름이 원본과 같지만, **접수채널이 전화이고 접수일이 2025-07-01 이후인 {int(sec.sum()):,}줄은 원본이 초 단위이고 정리본은 분 단위**입니다 (원본 값 ÷ 60).')
    md.append('- 나머지 줄은 원본도 분 단위이고 값을 바꾸지 않았습니다.')
    md.append('')
    md.append('## 칸마다 바꾼 줄 수 (정리본에 남은 줄 기준)')
    md.append('')
    md.append('| 칸 | 바뀐 줄 |')
    md.append('|---|---|')
    for c, k in changed.items():
        md.append(f'| {c} | {k:,} |')
    md.append(f'| _표시 (칸 추가) | {int((clean["_표시"] != "").sum())} (처리시간 음수 {counts["처리시간 음수"]} + 만족도 6~10점 {counts["만족도 6~10점"]}) |')
    md.append('')
    md.append('- 만족도: 0 · «-» · «미응답»은 빈칸, «5점»은 5. 6~10점은 값을 그대로 두고 `_표시`에 이유를 적었습니다.')
    md.append('- 처리시간: 음수는 값을 그대로 두고 `_표시`에 이유를 적었습니다.')
    md.append('- 재문의: 2025-03-01 이전은 기록 전이라 빈칸으로 둡니다.')
    md.append('')
    md.append('## 다섯 숫자와 고객 수')
    md.append('')
    md.append('| 지표 | 값 | 계산 |')
    md.append('|---|---|---|')
    md.append(f'| 상담 건수 | {nums["상담 건수"]:,}건 | 정리본 줄 수 |')
    md.append(f'| 평균 상담시간 | {nums["평균 상담시간(분)"]:.2f}분 | 상담시간 칸 평균(분) |')
    md.append(f'| 재문의율 | {nums["재문의율(%)"]:.2f}% | {nums["재문의 분자"]:,} / {nums["재문의 분모"]:,} (3/1 이후 접수분만) |')
    md.append(f'| 평균 만족도 | {nums["평균 만족도"]:.2f}점 | 응답 {nums["만족도 응답"]:,}건 (6~10점 표시 줄 제외) |')
    md.append(f'| 완료율 | {nums["완료율(%)"]:.1f}% | {nums["완료 건수"]:,} / {n:,} |')
    md.append(f'| 고객 수 | {nums["고객 수"]:,}명 | 고객번호 종류 (앞뒤 공백 제거 후) |')
    md.append('')
    (OUT / '변경요약.md').write_text('\n'.join(md), encoding='utf-8', newline='\n')

    assert sha(SRC) == before, '원본이 바뀌었습니다'
    for k, v in nums.items():
        print(f'{k}: {v:.4f}' if isinstance(v, float) else f'{k}: {v}')
    print('원본 그대로, 줄 수 맞음:', n_raw, '-', n_removed, '=', n)
    for r, why in removed:
        print(f'  {why}: {len(r)}')
    print('칸별 바뀐 줄:', changed)


if __name__ == '__main__':
    sys.exit(main())
