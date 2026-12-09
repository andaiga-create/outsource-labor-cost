# -*- coding: utf-8 -*-
"""ERP 입고현황 다운로드 파일 점검 (원본_AS / 원본_김해공장)

  python scripts\\erp_files.py              → 지난달 파일 점검
  python scripts\\erp_files.py 2026.11      → 해당 월 점검
  python scripts\\erp_files.py 2026.11 --copy-as
        → 원본_AS 에 해당 월 파일이 없고 CLAIM·AS 프로젝트(pjt_7)에
          같은 월 as_claim_raw_data_YYYYMM.xls 가 있으면 복사해 온다.
          (같은 입고현황 '구분 2 A/S' 자료이며 열 이름으로 읽으므로 그대로 쓸 수 있음)

ERP 다운로드 절차와 파일명 규칙은 README.md '1-1. ERP 자동 다운로드' 참고.
업체 목록을 바꾸려면 아래 VENDORS 만 고치면 된다.
"""
import os, re, sys, glob, shutil, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
AS_DIR = os.path.join(ROOT, '원본_AS')
GH_DIR = os.path.join(ROOT, '원본_김해공장')
# CLAIM·AS 비용 프로젝트의 같은 자료 (있을 때만 사용)
CLAIM_AS_RAW = os.path.join(os.path.dirname(ROOT), 'pjt_7 (claim_as 비용)', 'data', 'raw_data')

# (파일명 앞부분, ERP 업체코드, ERP '업체정보 찾기'에 입력할 업체명)
VENDORS = [
    ('진진산업',       '27971', '진진산업'),
    ('우신테크',       '61044', '우신테크'),
    ('에이치아이오',   '61202', '에이치아이오'),
    ('범양마린',       '60778', '범양마린'),
    ('더베스트솔루션', '60945', '더베스트솔루션'),
]
REQUIRED = ['입고일자', '거래처명', '품목번호', '공급가', '프로젝트코드']


def last_month():
    first = datetime.date.today().replace(day=1)
    p = first - datetime.timedelta(days=1)
    return p.year, p.month


def covers(fn, y, m, suffix):
    """'2026.11_AS.xls', '범양마린_2025.10-12_김해공장.xls' 처럼 범위 파일도 인정"""
    mt = re.search(r'(\d{4})\.(\d{2})(?:-(\d{2}))?_' + suffix, fn)
    if not mt:
        return False
    a, b = int(mt[2]), int(mt[3] or mt[2])
    return int(mt[1]) == y and a <= m <= b


def inspect(path, code=None):
    try:
        import xlrd
    except ImportError:
        return '(xlrd 없음 - 내용 점검 생략)'
    try:
        book = xlrd.open_workbook(path, logfile=open(os.devnull, 'w'))
    except Exception as e:
        return f'[오류] 열 수 없음: {e}'
    sh = book.sheet_by_index(0)
    head = [str(h).strip() for h in sh.row_values(0)] if sh.nrows else []
    miss = [c for c in REQUIRED if c not in head]
    if miss:
        return f'[오류] 필수 열 없음 {miss}'
    ic, iv = (head.index('거래처') if '거래처' in head else None), head.index('공급가')
    rows = [sh.row_values(r) for r in range(1, sh.nrows)]
    data = [r for r in rows if not str(r[0]).startswith('[')]  # 일계·합계 행 제외
    msg = f'{len(data)}행'
    if code and ic is not None:
        other = {str(r[ic]).split('.')[0] for r in data} - {code}
        if other:
            msg += f'  [오류] 다른 업체코드 {sorted(other)} 포함 → 업체 선택 확인'
    tot = [r for r in rows if str(r[0]).replace(' ', '') in ('[총계]', '[합계]')]
    if tot:
        msg += f' · 공급가 합계 {tot[-1][iv]}'
    return msg


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if args:
        y, m = map(int, args[0].replace('-', '.').split('.'))
    else:
        y, m = last_month()
    ym = f'{y}.{m:02d}'
    print(f'ERP 입고현황 파일 점검 - 대상 월 {ym}')
    missing = 0

    as_files = [f for f in glob.glob(os.path.join(AS_DIR, '*.xls*')) if covers(os.path.basename(f), y, m, 'AS')]
    target = os.path.join(AS_DIR, f'{ym}_AS.xls')
    src = os.path.join(CLAIM_AS_RAW, f'as_claim_raw_data_{y}{m:02d}.xls')
    if not as_files and '--copy-as' in sys.argv and os.path.exists(src):
        shutil.copy2(src, target)
        print(f'  복사: {os.path.relpath(src, os.path.dirname(ROOT))} → 원본_AS/{os.path.basename(target)}')
        as_files = [target]
    if as_files:
        for f in as_files:
            print(f'  [있음] 원본_AS/{os.path.basename(f)}  {inspect(f)}')
    else:
        missing += 1
        print(f'  [없음] 원본_AS/{ym}_AS.xls')

    for short, code, _ in VENDORS:
        fs = [f for f in glob.glob(os.path.join(GH_DIR, f'{short}_*.xls*')) if covers(os.path.basename(f), y, m, '김해공장')]
        if fs:
            for f in fs:
                print(f'  [있음] 원본_김해공장/{os.path.basename(f)}  {inspect(f, code)}')
        else:
            missing += 1
            print(f'  [없음] 원본_김해공장/{short}_{ym}_김해공장.xls   (그 달 입고가 없으면 파일이 없는 게 정상)')

    print(f'→ 없는 파일 {missing}개' if missing else '→ 모두 있음')


if __name__ == '__main__':
    main()
