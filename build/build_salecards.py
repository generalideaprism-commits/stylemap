# -*- coding: utf-8 -*-
"""26FW 스타일맵.xlsx -> 판매자료 카드 / 시즌 집계표 HTML 생성

  결과물:  share/26fw-sales-cards.html
           share/26fw-season-summary.html
           share/img/{품번}.jpg            (Supabase 에 없는 도식화 이미지)
"""
import base64, json, datetime, os, re, sys
import openpyxl

# 콘솔이 cp949 라 '—' 같은 글자에서 print 가 죽는다(2026-09-22 실제 발생 — 택가 정본 로그가 터졌다).
try: sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception: pass

HERE = os.path.dirname(os.path.abspath(__file__))                 # .../build
ROOT = os.path.dirname(HERE) if os.path.basename(HERE) == 'build' else HERE
DATA_DIR = os.path.join(ROOT, 'data') if os.path.isdir(os.path.join(ROOT, 'data')) else ROOT
SHARE_DIR = os.path.join(ROOT, 'share')
IMG_DIR = os.path.join(SHARE_DIR, 'img')
os.makedirs(IMG_DIR, exist_ok=True)

# 원천 두 가지
#   · 구글 시트 [기본, 2026-11-09 주부터 — 사용자 지시 2026-11-06]: ERP 직접 조회분이 매주 들어오는 '대쉬보드PIP업데이트파일'.
#     원자료 탭을 읽고 종합 시트는 빌드가 직접 계산한다(gsource.py · jonghap.py). 파일 날짜는 '기준 일요일 다음 날(월)'로 잡아
#     엑셀 시절 파일명 관례(261102 = 판매 ~11/01)와 같게 둔다.
#   · 엑셀: 인자로 경로를 주거나 --xlsx(data/ 에서 날짜가 가장 큰 스타일맵 파일) 또는 환경변수 STYLEMAP_SOURCE=xlsx
_argv = [a for a in sys.argv[1:] if not a.startswith('--')]
SHEET_MODE = not _argv and '--xlsx' not in sys.argv and os.environ.get('STYLEMAP_SOURCE') != 'xlsx'
# 시즌: 'FW'(기본, 카드 + 집계표 + 연간) / 'SS'(26SS 판매자료 카드만 — 2026-11-09 사용자 "26SS 판매자료도 구글 시트로 통일", 구글 시트 모드 전용)
SEASON = 'SS' if ('--ss' in sys.argv or os.environ.get('STYLEMAP_SEASON', '').upper() == 'SS') else 'FW'
if SEASON == 'SS' and not SHEET_MODE: raise SystemExit('26SS 카드는 구글 시트 모드에서만 만듭니다 (엑셀 인자 없이 --ss)')
GS = None
if SHEET_MODE:
    sys.path.insert(0, HERE)
    import gsource
    GS = gsource.load(season=SEASON)
    SRC = os.path.join(DATA_DIR, '%s_26%s 스타일맵(구글시트)' % ((GS['ref'] + datetime.timedelta(days=1)).strftime('%y%m%d'), SEASON))
elif _argv:
    SRC = _argv[0]
else:
    cands = sorted(f for f in os.listdir(DATA_DIR)
                   if re.match(r'^\d{6}_26FW 스타일맵.*\.xlsx$', f) and not f.startswith('~$'))
    if not cands:
        raise SystemExit('%s 에 "YYMMDD_26FW 스타일맵.xlsx" 파일이 없습니다.' % DATA_DIR)
    SRC = os.path.join(DATA_DIR, cands[-1])
print('원본:', os.path.basename(SRC))
OUT_CARD = os.path.join(SHARE_DIR, '26fw-sales-cards.html' if SEASON == 'FW' else '26ss-sales-cards.html')
OUT_SUM = os.path.join(SHARE_DIR, '26fw-season-summary.html')
OUT_SUM2 = os.path.join(SHARE_DIR, '26fw-season-summary-v2.html')      # 그래프 중심 제안안 (기존 집계표는 그대로)
OUT_CMP = os.path.join(SHARE_DIR, '26fw-season-compare.html')

# ---- 택가 정본: MDP 최종TAG (production-hub/fw-intake/tagmap.json) ----
# 스타일맵 Z열(택가)은 전산 덤프라 MDP 최종TAG 와 어긋나는 판이 있다. 카드에 찍는 택가는
# MDP 를 정본으로 덮는다(MD 지시 2026-09-22). 실판가(Y)·원가(AA)·수량·금액(BH/BI)은 원천 그대로 둔다.
# 경로는 여기 한 곳에만 둔다 — 환경변수 TAGMAP_JSON 으로 덮을 수 있다.
# 허브 클론이 없는 PC 에서도 빌드가 깨지면 안 되므로, 못 읽으면 경고 한 줄 남기고 시트 택가로 돈다.
TAGMAP_JSON = os.environ.get('TAGMAP_JSON') or os.path.join(
    os.path.dirname(ROOT), 'production-hub', 'fw-intake', 'tagmap.json')


def load_tagmap(path):
    """{품번: 택가} 를 돌려준다. 못 읽으면 빈 dict — 그 경우 시트 택가가 그대로 쓰인다."""
    try:
        doc = json.load(open(path, encoding='utf-8'))
        tm = {k: float(v) for k, v in (doc.get('tag') or {}).items() if v}
    except Exception as e:
        print('[경고] 택가 정본을 못 읽어 시트 택가로 진행합니다 — %s (%s)' % (path, e))
        return {}
    print('택가 정본: %d건 · 기준 %s · %s' % (len(tm), doc.get('at') or '?', doc.get('source') or ''))
    return tm


# 2026-10-02: 카드 TAG가·실판가는 스타일맵(전산) 기준으로 되돌린다 — MDP 최종TAG 는 전산 가격 변경이
# 반영되지 않아 택가가 실판가보다 낮게 찍히는 카드가 생겼다(29장 불일치, 15장 택가<실판가).
# MDP 정본으로 다시 덮으려면 True 로 바꾸면 된다.
TAG_FROM_MDP = False
TAGMAP = load_tagmap(TAGMAP_JSON) if TAG_FROM_MDP else {}

# 시트명은 파일마다 '생판재주간-' / '생판재-' 로 다를 수 있어 앞부분만 매칭
def sheet(*keys):
    for name in wb.sheetnames:
        if all(k in name for k in keys):
            return name
    raise KeyError(str(keys))


def C(letter):
    """엑셀 열문자 -> 0-based 인덱스"""
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


# ST 시트 열
ST = dict(season=C('D'), gender=C('E'), item=C('F'), item2=C('H'), theme=C('K'), style=C('M'), name=C('N'),
          vendor=C('P'), real=C('Y'), tag=C('Z'), cost=C('AA'),
          tag_amt=C('BH'), sale_amt=C('BI'), img_code=C('BR'),
          plan_qty=C('AG'), plan0=C('AJ'))      # 기획 수량 / 최초기획 수량 (집계 기준은 최초기획, 2026-11-02)
# CO 시트 열
CO = dict(style=C('K'), color=C('M'), cname=C('N'), plan=C('R'),
          in_date=C('U'), qty_in=C('V'), out_date=C('Y'),
          w1=C('CE'), w2=C('CD'), total=C('CG'), rate=C('CH'), grp=C('CU'),
          plan0=C('S'), plan_re=C('T'), in0=C('W'), in_re=C('X'))   # 최초기획 / 리오더기획 / 기획입고 / 리오더입고


def cols_by_label(ws, base):
    """ST/CO 시트 열 위치. 판에 따라 왼쪽에 열이 끼어 통째로 밀리므로(260914 PT2 러닝: 스타일 K -> N)
    2행의 '스타일' 라벨 위치로 오프셋을 잡는다."""
    hdr = [txt(v) for v in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    if '스타일' not in hdr:
        raise SystemExit('%s 2행에서 스타일 열을 찾지 못했습니다' % ws.title)
    off = hdr.index('스타일') - base['style']
    return {k: v + off for k, v in base.items()}


co_cols = lambda ws: cols_by_label(ws, CO)
st_cols = lambda ws: cols_by_label(ws, ST)


def num(v):
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '').replace('%', '').strip())
    except ValueError:
        return None


def txt(v):
    return '' if v is None else str(v).strip()


def date(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return '%d/%d' % (v.month, v.day)
    s = txt(v)[:10]
    if len(s) == 10 and s[4] == '-':
        return '%d/%d' % (int(s[5:7]), int(s[8:10]))
    return ''


def dkey(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime('%Y-%m-%d')
    return txt(v)[:10]


wb = GS['wb'] if GS else openpyxl.load_workbook(SRC, read_only=True, data_only=True)


def theme_val(code, r, cols):
    """스타일의 테마 원천. 구글 시트: 생판재 탭 D열(IMC) — 사용자 지정 2026-11-06. 엑셀: 생판재 K열(컨셉)."""
    # IMC 는 러닝 신품번(GF7·GF8)에만 적혀 있어, 구품번(통합 카드의 대표 품번)은 짝 신품번의 테마를 물려받는다.
    if GS is not None: return GS['themes'].get(code) or GS['themes'].get(run_group.get(code) or '', '')
    return txt(r[cols['theme']])

# 2026-11-09 판부터 '구조조정' 구조: 생판재-26FW/러닝(ST)·주간판매-26FW/러닝(CO) 4장 대신 전 스타일 통합 시트
# '생판재(ST)'·'주간판매(CO)' 2장에 A열 '신상'(2026 가을·겨울 = 1)·B열 '러닝여부'·C열 '신규품번/스타일 수' 플래그가 붙고,
# 집계 시트는 '종합(2)' 다. 통합 시트가 있으면 그것을 플래그로 걸러 분리 시트처럼 읽고(SheetView), 없으면 예전 분리 시트를 읽는다.
MERGED = '생판재(ST)' in wb.sheetnames and '주간판매(CO)' in wb.sheetnames
if MERGED:
    ST_MAIN, ST_RUN = '생판재(ST)#메인', '생판재(ST)#러닝'
    CO_MAIN, CO_RUN = '주간판매(CO)#메인', '주간판매(CO)#러닝'
else:
    ST_MAIN, ST_RUN = sheet('생판재', '26FW'), sheet('생판재', '러닝')
    CO_MAIN, CO_RUN = sheet('주간판매', '26FW'), sheet('주간판매', '러닝')
SUM_SHEET = '종합(2)' if MERGED and '종합(2)' in wb.sheetnames else '종합'
print('시트 구조: %s · 집계 시트 %s' % ('통합(생판재(ST)/주간판매(CO) + 플래그)' if MERGED else '분리(26FW/러닝)', SUM_SHEET))


class SheetView:
    """통합 시트를 분리 시트처럼 보여 준다 — 1~3행(머리글·합계)은 그대로, 4행부터 pred(row) 가 참인 행만 낸다."""
    def __init__(self, ws, title, pred):
        self.ws, self.title, self.pred = ws, title, pred

    def iter_rows(self, min_row=1, max_row=None, values_only=True, **kw):
        for i, r in enumerate(self.ws.iter_rows(min_row=min_row, max_row=max_row, values_only=True, **kw), start=min_row):
            if i < 4 or self.pred(r):
                yield r


VIEWS = {}


def ws_of(name):
    """시트 이름(또는 '#메인'/'#러닝' 가상 이름) -> 워크시트/SheetView"""
    return VIEWS.get(name) or wb[name]

# '26FW 러닝스타일 리스트' 시트: 기존품번 <-> 신규러닝품번 상호 매핑 (이미지 폴더 후보용)
pair = {}
run_group = {}        # 기존품번 -> 신규러닝품번 (통합 카드 짝). 신규품번은 자기 자신
if '26FW 러닝스타일 리스트' in wb.sheetnames:
    for r in wb['26FW 러닝스타일 리스트'].iter_rows(min_row=2, values_only=True):
        old, new = txt(r[0]), txt(r[1])
        if old and new:
            pair.setdefault(old, []).append(new)
            pair.setdefault(new, []).append(old)
            run_group[old], run_group[new] = new, new
# 러닝 시트는 판에 따라 전 브랜드 덤프(260914 PT2: 1,594 스타일)로 오기도 하므로 리스트 품번으로 한정한다
run_codes = set(run_group)
# 리스트 시트에 없는 러닝 품번을 임시로 넣던 RUN_EXTRA_CODES 는 GF8LKP534 가 리스트(WBE4L05534 짝)에 들어가 치웠다 (2026-11-02)

if MERGED:
    # 메인 = A열 '신상' 플래그 1 (2026 가을·겨울 — 예전 생판재-26FW/주간판매-26FW 와 같은 집합)
    # 러닝 = 러닝스타일 리스트 품번(구품번 + 신품번). 통합 시트의 B열 '러닝여부' 는 구품번에만 붙어 있어 쓰지 않는다
    def _view(sheet_name, kind):
        ws = wb[sheet_name]
        hdr = [txt(v) for v in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
        a3 = txt(next(ws.iter_rows(min_row=3, max_row=3, values_only=True))[0])
        if '스타일' not in hdr or a3 != '신상':
            raise SystemExit('%s 의 머리글이 구조조정 판과 다릅니다 (2행에 스타일, 3행 A열에 신상 이어야 함): 3행 A=%r' % (sheet_name, a3))
        si = hdr.index('스타일')
        if kind == '메인' and SEASON == 'SS':                  # 26SS 신상 = ERP 년도 2026 · 시즌 봄/여름 (플래그 열은 26FW 용이라 안 쓴다)
            yi, sei = hdr.index('년도'), hdr.index('시즌')
            pred = lambda r: len(r) > sei and txt(r[yi]) == '2026' and txt(r[sei]) in ('봄', '여름')
        elif kind == '메인':
            pred = lambda r: (num(r[0]) or 0) == 1
        else:
            pred = lambda r: len(r) > si and txt(r[si]) in run_codes
        return SheetView(ws, '%s#%s' % (sheet_name, kind), pred)
    for _nm in (ST_MAIN, ST_RUN, CO_MAIN, CO_RUN):
        _sheet, _kind = _nm.split('#')
        VIEWS[_nm] = _view(_sheet, _kind)
    _n_main = sum(1 for _ in VIEWS[ST_MAIN].iter_rows(min_row=4)) ; _n_run = sum(1 for _ in VIEWS[ST_RUN].iter_rows(min_row=4))
    _c_main = sum(1 for _ in VIEWS[CO_MAIN].iter_rows(min_row=4)); _c_run = sum(1 for _ in VIEWS[CO_RUN].iter_rows(min_row=4))
    print('통합 시트 분리: 메인 %d스타일/%d컬러행 · 러닝 %d스타일/%d컬러행' % (_n_main, _c_main, _n_run, _c_run))
    if not _n_main or not _c_main:
        raise SystemExit('통합 시트에서 신상(A열=1) 행을 찾지 못했습니다 — 플래그 열을 확인하세요')


def mdp_tag(code, sheet_tag):
    """표시 택가 = MDP 최종TAG 정본. 덮는 대상은 '자기 품번이 정본에 있는 행'만이다.
    러닝 구품번(WBE/WBD/GF1/SBE 계열)은 정본에 없으니 시트 택가가 그대로 남고,
    통합 카드는 아래(sub 복사 루프)에서 러닝 신품번 값으로 갈아끼운다. 여기서 구품번을
    신품번으로 앞당겨 조회하면 짝이 안 묶인 구품번 단독 카드까지 덮여
    택가는 신품번·원가는 구품번인 상태로 배수가 섞인다.
    정본에 없으면 시트 값을 그대로 둔다 — 추정값은 넣지 않는다."""
    t = TAGMAP.get(code)
    return t if t else sheet_tag


styles = {}
order = []
GIFT_CAT, GIFT = '사은품', {}     # 사은품 스타일: 품번 -> 품명
NAME_THEMES = {'온도업': '온도업'}   # 품명 접두어 -> 테마 (생판재 K열에 없는 테마 보강)
# 품번으로 직접 빼는 스타일 (사용자 지시). 입고·판매가 있는 스타일은 기획만 빠지므로 빌드 로그 경고를 확인할 것
EXCLUDE_CODES = {'GF3UJP011',      # 2026-10-23 와플 후드집업
                 # 2026-10-26 사용자 지정 — 스타일명 '*'·사은품 규칙과 상관없이 항상 뺀다
                 'GF3LPT518', 'GF3LBG508', 'GF3LBG509', 'GF3LBG510',          # 샘플 단계('*') 데님 팬츠·가방 3종
                 'GF3UFG101', 'GF4LFG512', 'GF4LFG513', 'GF4UFG101',          # 사은품 (키링·핸드크림 2종·핫팩)
                 }                                                            # GF4UCP016 볼캡은 2026-11-02 포함으로 전환(입고 전)
if SEASON == 'SS':
    EXCLUDE_CODES = {'QBF1U98001'}       # GNRL 2026 다이어리 — 사은품성 품번, 26SS 집계·카드에서 제외(MD 2026-10-22). 26FW 제외 목록은 26SS 에 해당 없음
# 입고가 잡히기 전까지만 빼는 품번 (입고 수량 > 0 이 되면 자동으로 카드·집계에 들어온다)
EXCLUDE_UNTIL_INBOUND = set()           # GF4UCP016 볼캡은 2026-11-02 MD '입고 전이라도 포함' — 비움
# 실판매금액을 '판매수량 × 지정 단가'로 바로잡는 스타일 (ERP 판매금액이 TAG금액보다 크게 들어온 건, 사용자 지시)
AMT_FIX = {'GF3LSA503': 65000}    # 2026-10-26 덤블 스티치 머플러: 7장 실판 565,540 > TAG 455,000 -> 65,000 기준
AMT_FIX_DIFF = {}  # 품번 -> 시트 판매금액 - 고친 판매금액 (집계표에서 같은 만큼 뺀다)
STAR = {}        # '*' 스타일: 품번 -> 시즌/품명/기획량 (집계표 시트 기준 값에서도 뺀다)

# 입고 대기 품번: 주간판매(CO) 시트 입고 합이 0 보다 크면 제외 목록에서 푼다
_inb = {}
if EXCLUDE_UNTIL_INBOUND:
    _wsc = ws_of(CO_MAIN)
    _cc = co_cols(_wsc)
    for _r in _wsc.iter_rows(min_row=4, values_only=True):
        _c = txt(_r[_cc['style']]) if len(_r) > _cc['style'] else ''
        if _c in EXCLUDE_UNTIL_INBOUND:
            _inb[_c] = _inb.get(_c, 0) + (num(_r[_cc['qty_in']]) or 0)
    for _c in EXCLUDE_UNTIL_INBOUND:
        if _inb.get(_c, 0) > 0:
            EXCLUDE_CODES.discard(_c)
            print('입고 대기 해제: %s 입고 %d장 — 카드·집계에 포함' % (_c, _inb[_c]))
        elif _c in EXCLUDE_CODES:
            print('입고 대기: %s 입고 없음 — 제외 유지' % _c)

for st_sheet, is_main in ((ST_MAIN, True), (ST_RUN, False)):
    ws = ws_of(st_sheet)
    ST_ = st_cols(ws)
    for r in ws.iter_rows(min_row=4, values_only=True):
        code = txt(r[ST_['style']] if len(r) > ST_['style'] else '')
        if not code or code == '스타일':
            continue
        if not is_main and run_codes and code not in run_codes:
            continue
        # 사은품(아이템 '사은품')은 카드·집계에서 뺀다(사용자 지시 2026-10-02) — 집계표 쪽은 아래 '사은품 제외' 에서 처리
        if txt(r[ST_['item2']]) == GIFT_CAT:
            GIFT[code] = txt(r[ST_['name']])
            continue
        # 스타일명 맨 앞 '*' = 아직 반영하지 않는 스타일(사용자 지시 2026-10-02) — 카드·기획 스타일수에서 뺀다
        # EXCLUDE_CODES 는 품번으로 직접 지정한 제외 스타일 (같은 경로로 기획 ST수·SKU·기획량까지 뺀다)
        if txt(r[ST_['name']]).startswith('*') or code in EXCLUDE_CODES:
            STAR[code] = {'season': txt(r[ST_['season']]).replace('(러닝)', '').strip(), 'name': txt(r[ST_['name']]),
                          'plan': num(r[ST_['plan0']]) if len(r) > ST_['plan0'] else None, 'main': is_main}
            continue
        season = txt(r[ST_['season']]).replace('(러닝)', '').strip()
        tag, cost, real = num(r[ST_['tag']]), num(r[ST_['cost']]), num(r[ST_['real']])
        # 택가만 MDP 최종TAG 정본으로 덮는다(원천 시트 택가는 tagErp 로 보존).
        # 이 줄이 택가의 유일한 통로다 — 통합 카드 복사·집계도 전부 여기를 지난다.
        tag_erp, tag = tag, mdp_tag(code, tag)
        tag_amt, sale_amt = num(r[ST_['tag_amt']]), num(r[ST_['sale_amt']])
        if code in AMT_FIX and is_main:
            _qty_tot = num(r[ST_['tag_amt'] - 1]) or 0             # 판매(기간) 수량 (UP-TAG가금액 바로 왼쪽)
            _fixed = _qty_tot * AMT_FIX[code]
            AMT_FIX_DIFF[code] = {'tot': (sale_amt or 0) - _fixed, 'season': txt(r[ST_['season']]), 'cat': None}
            sale_amt = _fixed
        # 이미지 폴더 후보: 품번 -> 러닝 시트 BR열 품번 -> 러닝 매핑표의 짝 품번 순으로 시도
        img_code = txt(r[ST_['img_code']]) if len(r) > ST_['img_code'] else ''
        cands = []
        for c in [code, img_code] + pair.get(code, []) + pair.get(img_code, []):
            if c and c not in cands:
                cands.append(c)
        styles.setdefault(code, {
            'style': code,
            'imgCodes': cands,
            'name': txt(r[ST_['name']]),
            'season': season,
            'year': txt(r[ST_['season'] - 1]),   # ERP 년도(시즌 바로 왼쪽 열) — 러닝 카드 배지에 '25 여름' 처럼 붙인다
            'gender': txt(r[ST_['gender']]),
            'item': txt(r[ST_['item']]),
            'cat2': txt(r[ST_['item2']]),   # 아이템(H열) — 집계표 카테고리명과 대응
            # 테마 = 생판재 시트 K열(컨셉). '노르딕,패턴' 도 통째로 하나의 테마다
            # '컨셉1' 은 ERP 덤프의 자리표시 값 — 테마가 아니다
            'themes': ([theme_val(code, r, ST_)] if theme_val(code, r, ST_) not in ('', '컨셉1') else [])
                      # 시트 컨셉 열에 없어도 품명 앞머리로 붙는 테마 (사용자 지시 2026-10-22: '온도업')
                      + [th for pre, th in NAME_THEMES.items() if txt(r[ST_['name']]).startswith(pre) and th != theme_val(code, r, ST_)],
            'vendor': txt(r[ST_['vendor']]),
            'tag': tag,
            'tagErp': tag_erp,              # 시트 Z열 원본 택가 — 덮기 전 값 보존(실판가 대타는 이 값을 쓴다)
            # MDP 최종TAG 미확정 — 카드에 '미확인' 으로 밝힌다(값은 전산 그대로 두고 지어내지 않는다).
            # 정본을 못 읽은 PC(TAGMAP 비어 있음)에서는 전부 False — 엉뚱한 배지가 뜨지 않게 한다.
            'tagNA': bool(TAGMAP) and not TAGMAP.get(code),
            'real': real,
            'cost': cost,
            # 원가(AA열)는 VAT 미포함 — 표시용 costV 만 x1.1 (원천 cost 는 그대로 둔다)
            'costV': round(cost * 1.1) if cost else None,
            # 마크업 = 택가 / 원가(VAT 포함) · 실판 마크업 = 실판가 / 원가(VAT 포함)
            'mult': round(tag / cost / 1.1, 2) if tag and cost else None,
            'multReal': round(real / cost / 1.1, 2) if real and cost else None,
            'tagAmt': tag_amt,
            'saleAmt': sale_amt,
            # 판매금액 칸이 비는 행이 있다(261026 월레스 키링 GF4UET409·410: 수량·TAG금액만 있고 판매금액 공란)
            'discount': (1 - sale_amt / tag_amt) if tag_amt and sale_amt is not None else None,
            'line': '메인' if is_main else '러닝',
            'colors': [], 'inDate': '', 'outDate': '',
        })
        if code not in order:
            order.append(code)

# 택가 정본 적용 결과 — 바뀐 카드 / 시트가 비어 있어 값이 생긴 카드 / 정본에 없는 품번
if TAGMAP:
    _chg = [s for s in styles.values() if (s['tag'] or 0) != (s['tagErp'] or 0)]
    _fill = [s for s in _chg if not s['tagErp']]
    # 미커버 = 자기 품번도, 짝 러닝 신품번(통합 카드가 표시하는 값)도 정본에 없는 품번
    _miss = sorted(c for c in styles
                   if not TAGMAP.get(c) and not TAGMAP.get(run_group.get(c) or ''))
    print('택가 정본 적용: %d스타일 중 교체 %d건(공란→값 %d건) · 미커버 %d건%s'
          % (len(styles), len(_chg), len(_fill), len(_miss),
             (' — ' + ', '.join(_miss[:8]) + (' 외' if len(_miss) > 8 else '')) if _miss else ''))

# 메인/러닝: 26FW 시트(ST/CO)에 존재하면 메인
main_codes = set()
for st_sheet in (ST_MAIN,):
    _st = st_cols(ws_of(st_sheet))
    for r in ws_of(st_sheet).iter_rows(min_row=4, values_only=True):
        c = txt(r[_st['style']] if len(r) > _st['style'] else '')
        if c and c != '스타일':
            main_codes.add(c)
_co = co_cols(ws_of(CO_MAIN))
for r in ws_of(CO_MAIN).iter_rows(min_row=4, values_only=True):
    c = txt(r[_co['style']] if len(r) > _co['style'] else '')
    if c and c != '스타일':
        main_codes.add(c)

# 파일 연도 (8/1 이후 판매 합산 기준)
_m = re.match(r'^(\d{2})(\d{2})(\d{2})_', os.path.basename(SRC))
FILE_YEAR = 2000 + int(_m.group(1)) if _m else 2026

_star_colors = set()
for co_sheet in (CO_MAIN, CO_RUN):
    ws = ws_of(co_sheet)
    co = co_cols(ws)                 # 판마다 열이 밀릴 수 있어 시트별로 잡는다
    # 주간 열은 매주 한 칸씩 밀리는 롤링 구조라 라벨(W1=최근 완료 주)로 찾는다
    hdr = next(ws.iter_rows(min_row=2, max_row=2, values_only=True))
    wk = {}
    w1_start = None
    for i, v in enumerate(hdr):
        m = re.match(r'^W(\d+)\((\d{2})/(\d{2})', txt(v))
        if m:
            wk[int(m.group(1))] = i
            if int(m.group(1)) == 1:
                w1_start = datetime.date(FILE_YEAR, int(m.group(2)), int(m.group(3)))
                # 라벨에는 연도가 없다 — 1월 파일에 12월 주가 오면 파일 연도를 붙인 날짜가 미래가 되므로 한 해 뺀다
                if _m and w1_start > datetime.date(FILE_YEAR, int(_m.group(2)), int(_m.group(3))) + datetime.timedelta(days=7):
                    w1_start = w1_start.replace(year=FILE_YEAR - 1)
    w1i, w2i = wk.get(1, co['w1']), wk.get(2, co['w2'])
    # 시즌 시작 이후 판매 = 주 끝날짜가 시즌 시작일 이상인 주들의 합 (러닝 현재고 판매율용) — FW 8/1, SS 1/1
    aug_cols = []
    if w1_start:
        # FW 는 이듬해 1~2월까지 이어지므로 그때는 전년도 8/1 이다
        aug1 = (datetime.date(w1_start.year - 1 if w1_start.month < 3 else w1_start.year, 8, 1) if SEASON == 'FW'
                else datetime.date(w1_start.year, 1, 1))
        max_n = (w1_start - (aug1 - datetime.timedelta(days=6))).days // 7 + 1
        aug_cols = [idx for n, idx in wk.items() if 1 <= n <= max_n]
        # 주차별 판매 추이용: 시즌 시작 주 ~ W1 (오래된 주부터), 머리글 날짜는 한 번만 기록
        TREND_COLS = [wk[n] for n in range(max_n, 0, -1) if n in wk]
        if 'TREND_WEEKS' not in globals():
            TREND_WEEKS = [(w1_start - datetime.timedelta(days=7 * (n - 1))).isoformat() for n in range(max_n, 0, -1) if n in wk]
    print('%s: 전주 %s / 2주전 %s / 8월이후 주 %d개' % (co_sheet, txt(hdr[w1i]), txt(hdr[w2i]), len(aug_cols)))
    for r in ws.iter_rows(min_row=4, values_only=True):
        code = txt(r[co['style']] if len(r) > co['style'] else '')
        if not code or code == '스타일':
            continue
        if code in STAR:
            _star_colors.add((code, txt(r[co['color']])))
            if code in EXCLUDE_CODES and ((num(r[co['qty_in']]) or 0) or (num(r[co['total']]) or 0)):
                print('[경고] 제외 스타일 %s 에 입고/판매가 있음 — 기획만 빠지고 입고·판매는 종합 시트 합계에 남는다' % code)
        s = styles.get(code)
        if s is None or (co_sheet == CO_RUN and run_codes and code not in run_codes):
            continue
        s['colors'].append({
            'color': txt(r[co['color']]),
            'cname': txt(r[co['cname']]),
            'plan': num(r[co['plan']]),
            'plan0': num(r[co['plan0']]), 'planRe': num(r[co['plan_re']]), 'inRe': num(r[co['in_re']]), 'in0': num(r[co['in0']]),
            'qtyIn': num(r[co['qty_in']]),
            'w1': num(r[w1i]) if len(r) > w1i else None,
            'w2': num(r[w2i]) if len(r) > w2i else None,
            'total': num(r[co['total']]),
            'rate': num(r[co['rate']]),
            'aug': sum((num(r[i]) or 0) for i in aug_cols if len(r) > i),
            'wk': [int(num(r[i]) or 0) for i in TREND_COLS] if aug_cols else [],
        })
        s['augSales'] = (s.get('augSales') or 0) + sum(
            (num(r[i]) or 0) for i in aug_cols if len(r) > i)
        # 입고일/출고일: 칼라별 날짜 중 가장 빠른 날짜
        for key, col in (('_in', 'in_date'), ('_out', 'out_date')):
            k = dkey(r[co[col]])
            if k and (s.get(key) is None or k < s[key]):
                s[key] = k
                s['inDate' if key == '_in' else 'outDate'] = date(r[co[col]])
        # 품번 통합용 그룹 품번: 러닝 리스트(기존->신규) 우선. 리스트가 없을 때만 시트 CU열
        # (PT2 판은 CU열이 밀려 엉뚱한 품번을 가리킨다)
        if co_sheet == CO_RUN:
            g = run_group.get(code) or ('' if run_group else (txt(r[co['grp']]) if len(r) > co['grp'] else ''))
            if g:
                s['grp'] = g


# 데이터 기준일 = 주간판매(CO) 시트 W1 주의 마지막 날 — 집계표 전년 모드 머리의 '~ YYYY.MM.DD' 에 쓴다.
# 파일명 날짜로 추정하면 주차를 자르는 요일이 바뀐 판(예: 260907 PT2 는 W1 이 09/04~10)에서 틀린다.
DATA_END = ''
if w1_start:
    _end = w1_start + datetime.timedelta(days=6)
    _fdate = datetime.date(FILE_YEAR, int(_m.group(2)), int(_m.group(3))) if _m else None
    # 라벨에는 연도가 없어 파일 연도를 붙인다 — 1월 파일에 12월 주가 오면 한 해를 뺀다
    if _fdate and _end > _fdate + datetime.timedelta(days=7):
        _end = _end.replace(year=_end.year - 1)
    DATA_END = _end.isoformat()
print('데이터 기준일(W1 마지막 날):', DATA_END or '(W1 라벨 없음 — 파일 날짜 전날로 표기)')


def calc_ttl(colors):
    qin = sum(c['qtyIn'] or 0 for c in colors)
    tot = sum(c['total'] or 0 for c in colors)
    return {'plan': sum(c['plan'] or 0 for c in colors), 'qtyIn': qin,
            'w1': sum(c['w1'] or 0 for c in colors),
            'w2': sum(c['w2'] or 0 for c in colors),
            'total': tot, 'rate': (tot / qin * 100) if qin else None}


# ---- 입고 고정 (build/inbound_freeze.json) ----
# 판매는 주차 기준인데 CO 시트의 입고는 '내려받은 시점' 누적이라, 같은 주 파일을 며칠 뒤 다시 받으면
# 입고만 앞서 나간다(260928 재저장본: 10/2 시점 입고). 고정 파일의 'for' 가 이 파일 날짜와 같을 때만
# 신상품(메인)의 입고 수량·입출고일, 집계표의 입고 ST/SKU/입고량을 그 값으로 유지한다.
# 다음 주 파일에서는 날짜가 달라 자동으로 무시된다.
_base = os.path.basename(SRC)
_updated = ('20%s-%s-%s' % (_base[0:2], _base[2:4], _base[4:6])) if _base[:6].isdigit() else ''
FREEZE = {}
_fz = os.path.join(HERE, 'inbound_freeze.json')
if os.path.exists(_fz):
    _doc = json.load(open(_fz, encoding='utf-8'))
    if _doc.get('for') == _updated:
        FREEZE = _doc
        _n = _new = 0
        for code, s in styles.items():
            fz = FREEZE['cards'].get(code) if code in main_codes else None
            if code in main_codes and fz is None:
                _new += 1                      # 배포본에 없던 신규 스타일 — 새 파일 값 그대로
            if not fz:
                continue
            for c in s['colors']:
                if c['color'] in fz['colors']:
                    c['qtyIn'] = fz['colors'][c['color']]
                    c['rate'] = (c['total'] or 0) / c['qtyIn'] * 100 if c['qtyIn'] else None
            s['inDate'], s['outDate'] = fz['inDate'], fz['outDate']
            _n += 1
        print('입고 고정: %s 기준 — 메인 %d스타일 입고·입출고일 유지 (고정값 없는 신규 %d스타일은 새 값)' % (_doc['for'], _n, _new))

for code, s in styles.items():
    s['line'] = '메인' if code in main_codes else '러닝'
    s['arrived'] = '입고' if sum(c['qtyIn'] or 0 for c in s['colors']) > 0 else '미입고'
    s['ttl'] = calc_ttl(s['colors'])

# 차수(초도/리오더) 분해용 — 아래 리오더 루프가 컬러의 최초기획·리오더기획·리오더입고를 지우기 전에 복사해 둔다
CO_SPLIT = {(code, c['color']): (c.get('plan0'), c.get('planRe'), c.get('inRe'))
            for code, s in styles.items() for c in s['colors']}

# ---- 리오더 (26FW 신상) ----
# 리오더 기획 수량은 주간판매-26FW(CO) T열(컬러별 리오더기획)의 합. 26FW 신상만 본다 — 러닝은 항상 X.
# CO 시트의 작지(R) = 최초기획(S) + 리오더기획(T) 이다. 러닝 카드와 같은 방식으로
# 본 카드는 최초 기획만 보여 주고, 클릭하면 리오더 기획을 합산한 팝업을 띄운다.
REORDER = {}          # 시즌('가을'/'겨울'/'러닝') -> 26FW 리오더 집계 (아래 루프에서 채움, 집계표 SUM['reorder'] 로 넘긴다)
TTL0 = {}             # 품번 -> 최초 기획 기준 합계(최초기획 / 기획입고) — 집계표 재고 집계용
for code, s in styles.items():
    re_qty = sum(c.get('planRe') or 0 for c in s['colors'])      # 러닝도 같이 본다 (2026-11-02: 기획=최초기획으로 통일)
    s['reorder'] = 'O' if re_qty > 0 else 'X'
    for c in s['colors']:
        c['_p0'], c['_pr'], c['_ir'], c['_i0'] = c.pop('plan0', None), c.pop('planRe', None), c.pop('inRe', None), c.pop('in0', None)
    full = s['ttl']
    s['ttlFull'] = {'plan': full['plan'], 'qtyIn': full['qtyIn']}      # 작지·전체입고 (차수 대조·러닝 현재고 팝업용)
    if re_qty > 0:
        s['re'] = {'stat': {'plan0': sum(c['_p0'] or 0 for c in s['colors']), 'planRe': re_qty,
                            'plan': full['plan'], 'qtyIn': full['qtyIn'],
                            'inRe': sum(c['_ir'] or 0 for c in s['colors']),
                            'w1': full['w1'], 'w2': full['w2'], 'total': full['total'], 'rate': full['rate']},
                   'colors': [{'color': c['color'], 'cname': c['cname'], 'plan0': c['_p0'] or 0,
                               'planRe': c['_pr'] or 0, 'plan': c['plan'], 'qtyIn': c['qtyIn'],
                               'w1': c['w1'], 'w2': c['w2'], 'total': c['total'], 'rate': c['rate']}
                              for c in s['colors']]}
    # 카드 본값 = 전체(작지 = 최초기획 + 리오더기획 / 전체 입고) — 2026-11-17 사용자: 카드 그리드의 판매 현황은
    # 신규+이월재고+리오더 전체 기준. 판매(누계)는 차수로 나뉘지 않아 원래 전체값이었으니 분모만 맞춰 준 것.
    # 26SS 카드도 같은 정의(2026-11-09). 최초 기획 기준(최초기획 / 기획입고, 종합 시트 I·L·BJ·BM열 정의)은
    # 집계표 쪽(재고 집계)에서만 쓰므로 TTL0 에 따로 둔다 — 집계표는 2026-11-17 결정대로 최초 기준 그대로.
    _c0 = []
    for c in s['colors']:
        c['planFull'], c['qtyInFull'] = c['plan'], c['qtyIn']
        if SEASON == 'FW':                            # 26SS 는 시트의 판매율 열 그대로(종전과 동일)
            c['rate'] = (c['total'] / c['qtyIn'] * 100) if c['qtyIn'] and c.get('total') is not None else c.get('rate')
        d = dict(c)
        if d['_p0'] is not None:
            d['plan'] = d['_p0']
        if d['_i0'] is not None:                      # CO 기획입고 열 그대로 (입고 − 리오더입고 와 수십 장 다를 수 있어 열을 직접 쓴다)
            d['qtyIn'] = d['_i0']
        elif d['_ir']:
            d['qtyIn'] = (d['qtyIn'] or 0) - d['_ir']
        _c0.append(d)
    s['ttl'] = calc_ttl(s['colors'])
    TTL0[code] = calc_ttl(_c0)                        # 최초 기획 기준 합계 (집계표 재고 집계용, 카드 JSON 에는 싣지 않는다)
    # ---- 26FW 리오더 집계 (집계표 ① 시즌 요약 '리오더' 행, 2026-11-04) ----
    # 26FW 신품번만 센다: GF3/GF4 = 신상(가을·겨울), 러닝 시트 품번(GF7/GF8) = 러닝. 구품번(WB…·GF1…)의
    # 리오더기획은 지난 시즌 것이라 뺀다. 판매는 차수로 나뉘지 않으므로 기획·입고·원가·TAG 만 싣는다.
    if re_qty > 0 and code.startswith('GF') and code[2] in '3478':
        _rk = '러닝' if s['line'] == '러닝' else s['season']
        _ir = max(0, sum(c['_ir'] or 0 for c in s['colors']))            # 리오더입고 음수(ERP 생산 구분 오차, GF7LPT501 −1장)는 0 으로 바닥(2026-11-10 사용자)
        _t = REORDER.setdefault(_rk, {'styles': 0, 'sku': 0, 'plan': 0, 'inM': 0, 'inSku': 0, 'qtyIn': 0,
                                      'planCost': 0, 'cost': 0, 'tag': 0, 'codes': []})
        _t['styles'] += 1
        _t['sku'] += sum(1 for c in s['colors'] if (c['_pr'] or 0) > 0)
        _t['plan'] += re_qty
        _t['inM'] += 1 if _ir > 0 else 0
        _t['inSku'] += sum(1 for c in s['colors'] if (c['_ir'] or 0) > 0)
        _t['qtyIn'] += _ir
        _t['planCost'] += re_qty * (s['cost'] or 0)      # 기획원가 = 리오더기획 × 원가(VAT 미포함)
        _t['cost'] += _ir * (s['cost'] or 0)             # 생산원가 = 리오더입고 × 원가 (종합 시트 O열과 같은 입고 기준)
        _t['tag'] += _ir * (s['tag'] or 0)               # TAG 금액 = 리오더입고 × 택가
        _t['codes'].append(code)
    for c in s['colors']:
        for k in ('_p0', '_pr', '_ir', '_i0'):
            c.pop(k, None)

# ---- CU열 기준 품번 통합 (기존품번 + 러닝 신규품번) ----
groups = {}
for code, s in styles.items():
    if s.get('grp'):
        groups.setdefault(s['grp'], []).append(code)

subs = set()
for g, members in groups.items():
    # 과거품번이 여럿이면(러닝아이템 탭에 같은 신품번 행이 둘 — GF8LPT502 ← WBD3L11502·WBD3L11503, 사용자 2026-11-30)
    # 카드는 리스트에 먼저 나온 구품번으로 두고, 나머지 구품번의 컬러·판매·주간·금액도 같은 카드에 합친다
    olds = [m for m in pair.get(g, []) if m in members and m != g] + [m for m in members if m != g and m not in pair.get(g, [])]
    prim = olds[0] if olds else None
    if not prim or g not in members:
        continue
    p, sub = styles[prim], styles[g]
    extra_olds = [styles[m] for m in olds[1:]]
    p['oldCodes'] = olds
    # 칼라별 값 합산
    merged = {}
    for c in p['colors'] + sub['colors'] + [c for e in extra_olds for c in e['colors']]:
        m = merged.setdefault(c['color'], {'color': c['color'], 'cname': c['cname'],
                                           'plan': 0, 'qtyIn': 0, 'w1': 0, 'w2': 0, 'total': 0, 'aug': 0})
        for f in ('plan', 'qtyIn', 'w1', 'w2', 'total', 'aug'):
            m[f] += c.get(f) or 0
        if c.get('wk'):
            m['wk'] = [a + b for a, b in zip(m.get('wk') or [0] * len(c['wk']), c['wk'])]
    for m in merged.values():
        m['rate'] = (m['total'] / m['qtyIn'] * 100) if m['qtyIn'] else None
    p['colors'] = list(merged.values())
    p['ttl'] = calc_ttl(p['colors'])
    p['altStyle'] = g
    # 시즌·연도는 신품번 것으로 (사용자 2026-12-14: 26FW 카드에 구품번 시즌(봄·여름)이 끌려와 캡슐이 생기면 안 된다).
    # 구품번 시즌은 seasonOrig 에 남겨 카드 배지('24 가을)에만 쓴다. SS 모드는 구품번이 자기 자신과 짝이라 신품번 시즌이 없다
    # → 시즌 캡슐에서 빼고(season '') 배지만 원래 시즌으로.
    p['seasonOrig'], p['yearOrig'] = p.get('season'), p.get('year')
    p['season'], p['year'] = sub.get('season'), sub.get('year')
    for f in ('tagAmt', 'saleAmt'):
        _vals = [x[f] for x in [p, sub] + extra_olds if x.get(f)]
        p[f] = sum(_vals) if _vals else None
    if extra_olds:                       # 구품번 8/1~ 판매(augSales)도 과거품번 전부 합산
        p['augSales'] = (p.get('augSales') or 0) + sum((e.get('augSales') or 0) for e in extra_olds)
    p['discount'] = (1 - p['saleAmt'] / p['tagAmt']) if p['tagAmt'] and p['saleAmt'] is not None else None
    p['arrived'] = '입고' if p['ttl']['qtyIn'] > 0 else '미입고'
    for key, fld in (('_in', 'inDate'), ('_out', 'outDate')):
        for x in [sub] + extra_olds:
            if x.get(key) and (p.get(key) is None or x[key] < p[key]):
                p[key], p[fld] = x[key], x[fld]
    for c in sub['imgCodes'] + [x for e in extra_olds for x in [e['style']] + e['imgCodes']]:
        if c not in p['imgCodes']:
            p['imgCodes'].append(c)
    p['sub'] = sub                       # 클릭 시 보여줄 CU 품번 단독 카드
    subs.add(g)
    for e in extra_olds:
        subs.add(e['style'])             # 추가 과거품번은 따로 카드를 만들지 않는다

for s in styles.values():
    # 신품번 짝이 없는 러닝 카드(SS 모드의 26SS 러닝 전부 · FW 의 짝 없는 구품번)는 시즌 캡슐에서 뺀다 — 구품번 시즌(봄·여름/가을·겨울)이
    # 해당 시즌 카드에 캡슐로 생기면 안 되므로(사용자 2026-12-14). 원래 시즌은 seasonOrig 로 배지에만 남긴다
    if s.get('line') == '러닝' and not s.get('altStyle') and 'seasonOrig' not in s:
        s['seasonOrig'], s['yearOrig'] = s.get('season'), s.get('year')
        s['season'] = ''
    # 첫 입고 연도 — 러닝 카드에서 작년 날짜('25 5/26)임을 밝히는 데 쓴다
    s['inYear'] = int(s['_in'][:4]) if s.get('_in') and s['_in'][:4].isdigit() else None
    s['outYear'] = int(s['_out'][:4]) if s.get('_out') and s['_out'][:4].isdigit() else None
    for k in ('_in', '_out', 'grp'):
        s.pop(k, None)

data = [styles[c] for c in order if c not in subs]
if SEASON == 'SS':
    # 26SS 카드 = 26SS 신상 + 러닝아이템 탭 26SS 열의 러닝(31개)만. 그 밖의 구품번(과년차 러닝, 24SS~25FW)은 카드에서 뺀다
    # (사용자 2026-11-23 "26SS 카드·집계에는 26SS 시즌과 26SS 러닝 제품만, 과년차는 카드에서만 빠지면 된다").
    # 집계(26SS 시즌 판매 현황·연간)는 annual_gs 가 따로 만들므로 영향 없고, 과년차는 연간 집계표의 별도 칸에만 남는다.
    _ss26 = GS.get('ss_run26') or set()
    _old = [s for s in data if s['line'] == '러닝' and _ss26 and s['style'] not in _ss26]
    data = [s for s in data if not (s['line'] == '러닝' and _ss26 and s['style'] not in _ss26)]
    print('26SS 카드: 과년차 러닝 %d개 제외 (%s%s)' % (len(_old), ', '.join(s['style'] for s in _old[:8]), ' …' if len(_old) > 8 else ''))

# ---- 러닝 현재고: 시점재고 시트(기존품번 M열 -> BO열 '전체') + 신규품번 입고량 ----
point_stock, point_stock_color = {}, {}
# 26.07.31 시점을 콕 집는다 — 25FW 시점재고 시트가 함께 들어 있어 '시점재고' 만으로 고르면
# 시트 순서에 따라 전년 재고를 집어 러닝 현재고가 통째로 어긋난다
stock_sheet = next((n for n in wb.sheetnames if '시점재고' in n and '26.07' in n), None)
if not stock_sheet:
    raise SystemExit('시점재고(~26.07.31) 시트를 찾지 못했습니다: %s' % wb.sheetnames)
if stock_sheet:
    print('시점재고 시트:', stock_sheet)
    # 열 위치는 2행 라벨로 찾는다. 이 시트는 칼라·칼라명 열이 빠지면서 '전체' 가 BO -> BM 으로
    # 밀린 적이 있고, 고정 열로 읽으면 옆의 '원가금액' 을 재고 수량으로 집어 버린다.
    _hdr = [txt(v) for v in next(wb[stock_sheet].iter_rows(min_row=2, max_row=2, values_only=True))]
    _col = lambda name: next((i for i, v in enumerate(_hdr) if v == name), None)
    i_style, i_total, i_color = _col('스타일'), _col('전체'), _col('칼라')
    if i_style is None or i_total is None:
        raise SystemExit('시점재고 시트 2행에서 스타일/전체 열을 찾지 못했습니다: %s' % _hdr)
    for r in wb[stock_sheet].iter_rows(min_row=4, values_only=True):
        code = txt(r[i_style] if len(r) > i_style else '')
        if not code or code == '스타일':
            continue
        v = num(r[i_total]) if len(r) > i_total else None
        if v is not None:
            point_stock[code] = point_stock.get(code, 0) + v
            # 칼라 열이 없는 판(스타일당 1행)이면 컬러별 기초재고는 만들 수 없다
            col = txt(r[i_color]) if i_color is not None and len(r) > i_color else ''
            if col:
                k = (code, col)
                point_stock_color[k] = point_stock_color.get(k, 0) + v
    print('시점재고: %d 스타일 / %d 컬러 (스타일=%s열, 전체=%s열, 칼라=%s)' % (
        len(point_stock), len(point_stock_color),
        openpyxl.utils.get_column_letter(i_style + 1), openpyxl.utils.get_column_letter(i_total + 1),
        openpyxl.utils.get_column_letter(i_color + 1) + '열' if i_color is not None else '없음'))

LOTS_RUN = {}   # 러닝 카드 style -> 이월재고 컬러 목록 (차수 분해용)
if SEASON == 'SS':
    # 26SS 러닝(구품번 31, 신품번 없음): 카드 값 = 1/1~ 기준. 컬러별 기획·입고(투입) = 12/31 재고 + 2026 생산, 누계 = 2026 판매,
    # 전주·2주전은 주간판매(CO) 그대로. 원천 = 구글 시트 '컬러생판재(현재,ST)' − '시점재고(~25.12.31,컬러생판재)' (ERP 칼라 조회 두 시점).
    _cc, _dc = GS.get('color_now'), GS.get('color_dec')
    if not (_cc and _dc): raise SystemExit('26SS 러닝 카드용 컬러생판재 탭(현재·12/31)이 없습니다 — erp_client.py --screen psi_c / stk_dec_c --gsheet')
    _nrun = 0
    _ss26 = GS.get('ss_run26') or set()
    _n_old = 0
    for s in data:
        if s['line'] != '러닝': continue
        # 러닝아이템 탭 26SS 열(31개) 밖의 구품번(24SS~25FW)은 '과년차 러닝' — 26SS 집계에 안 들어가고 연간 집계표의 별도 칸에만 잡힌다
        # (사용자 결정 2026-11-10, 카드에도 같은 구분을 붙임 2026-11-12)
        # 필터(메인/러닝)는 그대로 두고 배지·설명에만 쓴다(사용자 2026-11-12 "과년차 필터는 필요 없다")
        s['oldRun'] = bool(_ss26) and s['style'] not in _ss26
        if s['oldRun']: _n_old += 1
        base_t = new_t = 0
        tag_amt_y = sale_amt_y = 0.0        # 2026 판매 금액 = 현재 누계 − 12/31 누계 (수량과 같은 기간으로 맞춘다)
        for c in s['colors']:
            k = (s['style'], c['color'])
            now, dec = _cc.get(k) or {}, _dc.get(k) or {}
            base = dec.get('stock', 0); new_in = now.get('prod', 0) - dec.get('prod', 0); sold = now.get('sales', 0) - dec.get('sales', 0)
            c['planFull'], c['qtyInFull'] = c['plan'], c['qtyIn']
            c['plan'] = c['qtyIn'] = base + new_in; c['total'] = sold
            c['rate'] = (sold / c['qtyIn'] * 100) if c['qtyIn'] else None
            c['base'], c['newIn'] = base, new_in
            base_t += base; new_t += new_in
            tag_amt_y += now.get('tagAmt', 0) - dec.get('tagAmt', 0)
            sale_amt_y += now.get('saleAmt', 0) - dec.get('saleAmt', 0)
        s['ttl'] = calc_ttl(s['colors']); s['ttlFull'] = {'plan': s['ttl']['plan'], 'qtyIn': s['ttl']['qtyIn']}
        s['stock'] = sum((_cc.get((s['style'], c['color'])) or {}).get('stock', 0) for c in s['colors'])
        s['runBasis'] = {'base': base_t, 'newIn': new_t, 'since': '%d-01-01' % FILE_YEAR}
        # TAG판매금액·실판매금액·할인율도 2026 몫으로 — 전 기간 누적(ST 시트 값)을 그대로 두면 누계판매(2026)와 기간이 어긋난다
        # (WBE2L03530: 누계 9,529장인데 금액은 17,202장분 8.3억이 찍혔다, 2026-11-12)
        s['tagAmtFull'], s['saleAmtFull'], s['discountFull'] = s.get('tagAmt'), s.get('saleAmt'), s.get('discount')
        s['tagAmt'], s['saleAmt'] = tag_amt_y, sale_amt_y
        s['discount'] = (1 - sale_amt_y / tag_amt_y) if tag_amt_y else None
        # 전 기간 누계(출시~현재) — 카드 상세에 참고로 한 줄 보인다(사용자 2026-11-12). 기획 = ERP 작지(날짜 없음), 입고 = 생산 누계, 판매 = 판매(기간) 누계
        _now_all = [(_cc.get((s['style'], c['color'])) or {}) for c in s['colors']]
        s['allTime'] = {'plan': sum(n.get('plan', 0) for n in _now_all), 'qtyIn': sum(n.get('prod', 0) for n in _now_all),
                        'sold': sum(n.get('sales', 0) for n in _now_all), 'tagAmt': s['tagAmtFull'], 'saleAmt': s['saleAmtFull'], 'discount': s['discountFull']}
        # 첫 입고일이 작년이면 연도를 붙여 밝힌다('25 5/26) — 1월부터 판매가 찍히는 카드에 5/26 입고만 보이면 오해한다
        for fld, yk in (('inDate', 'inYear'), ('outDate', 'outYear')):
            if s.get(yk) and s[yk] < FILE_YEAR and s.get(fld) and not s[fld].startswith("'"):
                s[fld] = "'%02d %s" % (s[yk] % 100, s[fld])
        s['arrived'] = '입고' if s['ttl']['qtyIn'] > 0 else '미입고'
        s.pop('re', None); s['reorder'] = 'X'
        _nrun += 1
    print('26SS 러닝 카드 %d장(26SS 러닝 %d · 과년차 러닝 %d): 1/1~ 기준(12/31 재고 + 2026 생산 · 2026 판매)' % (_nrun, _nrun - _n_old, _n_old))
for s in data:
    if SEASON == 'SS' or s['line'] != '러닝':
        continue
    sub = s['sub'] if s.get('sub') else s          # 신규품번 (짝 없는 GF7 단독 카드는 자기 자신)
    tt = sub['ttl']
    ttF = sub.get('ttlFull') or tt                  # 현재고(보유) 개념이라 리오더입고까지 포함한 전체값을 쓴다
    new_in = ttF['qtyIn'] or 0
    codes = [s['style']] + s['imgCodes']
    # 이월재고 구품번 = 통합된 과거품번 전부(oldCodes) 중 시점재고에 있는 것 — 없으면 종전처럼 코드 후보 중 첫 번째 (2026-11-30)
    base_codes = [c for c in (s.get('oldCodes') or []) if c in point_stock] or [c for c in codes if c in point_stock][:1]
    base_code = base_codes[0] if base_codes else None
    base = sum(point_stock.get(c, 0) for c in base_codes)
    base_col = {}                                   # 컬러별 7/31 시점재고(과거품번 합산)
    for (_bc, _col), _v in point_stock_color.items():
        if _bc in base_codes:
            base_col[_col] = base_col.get(_col, 0) + _v
    stock = base + new_in
    # 현재고 기준 판매: 구품번의 8/1 이후 판매 + 신규품번 누계판매
    run_sales = ((s.get('augSales') or 0) if s.get('sub') else 0) + (tt['total'] or 0)
    s['stock'] = stock
    stat = {'base': base, 'addPlan': ttF['plan'] or 0, 'newIn': new_in,
            'stock': stock, 'sales': run_sales,
            'rate': (run_sales / stock * 100) if stock else None,
            # 팝업 상단 판매율 = 신규(신품번) 판매 ÷ 신규 입고 (사용자 2026-11-12) — 이월재고 판매는 '이월재고' 차수에서 따로 본다
            'newSales': tt['total'] or 0, 'rateNew': ((tt['total'] or 0) / new_in * 100) if new_in else None,
            'newW1': tt['w1'] or 0, 'newW2': tt['w2'] or 0}      # 신규품번 전주·2주전 (리뷰 비교용 — 카드 본값이 구+신 합산이 된 뒤 2026-11-17)
    # 팝업 컬러 표 (신규 기획 컬러만): 기획 = 컬러별 기초재고 + 컬러별 신규 기획량,
    # 입고 = 컬러별 기초재고 + 컬러별 신규 입고량(=현재고), 전주/2주전·누계(8/1 이후)는 구+신 합산,
    # 판매율 = 누계 ÷ 현재고(기초+입고)
    # 시점재고 시트에 칼라 열이 없으면 컬러별 기초재고는 0 → 기획 열이 신규 기획량만 남는다
    merged_colors = s['colors']                    # CU 통합본 (w1/w2/aug 포함)
    prows = []
    for sc in sub['colors']:
        mc = next((c for c in merged_colors if c['color'] == sc['color']), None) or sc
        base_c = base_col.get(sc['color'], 0)
        in_c = sc.get('qtyInFull', sc['qtyIn']) or 0
        stock_c = base_c + in_c
        tot = mc.get('aug') or 0
        prows.append({'color': sc['color'], 'cname': sc['cname'],
                      'plan': base_c + (sc.get('planFull', sc['plan']) or 0), 'qtyIn': stock_c,
                      'w1': mc.get('w1'), 'w2': mc.get('w2'),
                      'total': tot, 'rate': (tot / stock_c * 100) if stock_c else None,
                      # 팝업 컬러 표 분해용(리오더 없는 러닝도 리오더 팝업과 같은 구조 — 사용자 2026-11-25):
                      # 이월재고(컬러별 7/31 시점재고·구품번 8/1~ 판매) / 신규(신품번 기획·입고·누계·전주·2주전)
                      'base': base_c, 'baseSold': max(0, tot - (sc.get('aug') or 0)) if s.get('sub') else 0,
                      'nPlan': sc.get('planFull', sc['plan']) or 0, 'nIn': in_c, 'nTot': sc.get('aug') or 0,
                      'nW1': sc.get('w1'), 'nW2': sc.get('w2')})
    # 26FW 미진행 컬러(구품번에서만 진행, 시점재고만 있음): 기획 = 입고 = 시점재고, 판매는 구품번 8/1 이후
    new_cols = {sc['color'] for sc in sub['colors']}
    for col, base_c in sorted(base_col.items()):
        if col in new_cols or not base_c:
            continue
        mc = next((c for c in merged_colors if c['color'] == col), None) or {}
        tot = mc.get('aug') or 0
        prows.append({'color': col, 'cname': mc.get('cname', ''), 'old': True,
                      'plan': base_c, 'qtyIn': base_c,
                      'w1': mc.get('w1'), 'w2': mc.get('w2'),
                      'total': tot, 'rate': (tot / base_c * 100) if base_c else None,
                      'base': base_c, 'baseSold': tot, 'nPlan': 0, 'nIn': 0, 'nTot': 0, 'nW1': 0, 'nW2': 0})
    stat['plan'] = base + (ttF['plan'] or 0)         # 컬러 표 TTL 기획 = 기초재고 + 추가 기획량(리오더 포함)
    stat['colorBase'] = bool(base_col)
    stat['baseCodes'] = base_codes                   # 이월재고로 합친 구품번(팝업 안내용)
    s['popup'] = {'stat': stat, 'colors': prows}
    # 차수 분해용 이월재고(구품번 7/31 시점재고) — 컬러별 시점재고와 구품번 8/1~ 판매(구 = 합산 aug − 신규 aug)
    _bl = []
    for sc in sub['colors']:
        mc = next((x for x in merged_colors if x['color'] == sc['color']), None) or sc
        _bl.append({'color': sc['color'], 'cname': sc['cname'],
                    'recv': int(base_col.get(sc['color'], 0)),
                    'sold': int(max(0, (mc.get('aug') or 0) - (sc.get('aug') or 0)) if s.get('sub') else 0)})
    for col, base_c in sorted(base_col.items()):
        if col in new_cols or not base_c:
            continue
        mc = next((x for x in merged_colors if x['color'] == col), None) or {}
        _bl.append({'color': col, 'cname': mc.get('cname', ''), 'recv': int(base_c), 'sold': int(mc.get('aug') or 0), 'old': True})
    LOTS_RUN[s['style']] = [b for b in _bl if b['recv'] or b['sold']]
    # 본 카드 = 전체 기준(이월재고 + 신규품번 최초·리오더) — 2026-11-17 사용자. 팝업 '현재고 기준'과 같은 숫자를 카드에 올린다.
    # 기획 = 7/31 시점재고 + 신규 작지(리오더 포함), 입고 = 시점재고 + 신규 전체 입고(=보유), 누계 = 구품번 8/1~ + 신규품번 판매.
    # 컬러 표는 팝업 컬러 표(기초재고 + 신규, 26FW 미진행 컬러는 old 표시)이고 주차 추이는 구+신 합산 주간 이력(CU 통합본)을 쓴다.
    for pr in prows:
        mc = next((x for x in merged_colors if x['color'] == pr['color']), None)
        if mc and mc.get('wk'):
            pr['wk'] = mc['wk']
    s['ttl'] = {'plan': stat['plan'], 'qtyIn': stock,
                'w1': sum(p['w1'] or 0 for p in prows), 'w2': sum(p['w2'] or 0 for p in prows),
                'total': run_sales, 'rate': stat['rate']}
    s['colors'] = prows
    s['_newColors'] = sub['colors']                  # 차수 분해(lots)는 신규품번 컬러 기준 — JSON 에 싣기 전에 뺀다
    s['fullRun'] = True                              # 카드 상세 안내문용(템플릿)
    if s.get('sub'):
        # 원가·배수·TAG·실판가·생산처는 신규품번(이번 시즌) 기준 — 구품번 원가가 남지 않게
        for f in ('tagAmt', 'saleAmt', 'discount', 'inDate', 'outDate',
                  'cost', 'costV', 'mult', 'multReal', 'tag', 'tagErp', 'tagNA', 'real', 'vendor'):
            s[f] = sub.get(f)
        s['priceStyle'] = sub['style']   # 단가·원가·마크업이 어느 품번 기준인지 카드에 표기
        # 리오더 표시·차수 팝업(re)·작지 전체값(ttlFull)도 신규품번 기준 — 구품번의 지난 시즌 리오더(최초/리오더 기획)가
        # 신규품번 카드 아래 팝업으로 뜨던 문제(2026-11-09 사용자, WBE4L10522 카드에 WBE4L10522 의 25FW 리오더 5,790 이 보임)
        s['reorder'] = sub.get('reorder', 'X')
        s['ttlFull'] = sub.get('ttlFull') or {'plan': sub['ttl']['plan'], 'qtyIn': sub['ttl']['qtyIn']}
        if sub.get('re'):
            s['re'] = sub['re']
        else:
            s.pop('re', None)
    s['arrived'] = '입고' if new_in > 0 else '미입고'
print('통합 카드:', len(subs), '쌍')
print('styles:', len(data), '/ colors:', sum(len(s['colors']) for s in data))

# ---- 차수(초도 · 리오더 N차)별 입고·판매 (build/lots.py, MD 2026-10-19) ----
# 총량은 스타일맵(CO) 값 그대로, 차수 쪼개기는 입고스케줄 '리오더' 탭, 판매는 컬러별 선입선출 추정. 못 읽으면 기존 팝업 그대로.
import lots as LOTMOD
if SEASON == 'SS': LOTMOD = None      # 입고스케줄 차수·MARK 채널은 26FW 자료라 26SS 카드에는 넣지 않는다
_hub_data = os.environ.get('INTAKE_DIR') or os.path.join(os.path.dirname(ROOT), 'production-hub', 'tools', 'review-build', 'data')
import datetime as _dt0
_lot_today = _updated or _dt0.date.today().isoformat()      # 파일명에서 날짜를 못 읽으면 오늘 — 빈 값이면 파샬이 전부 '미래'가 된다
try:
    INTAKE_ROWS, INTAKE_SRC = LOTMOD.load_intake(HERE, _hub_data, _lot_today)
except Exception as _e:
    print('[경고] 입고스케줄 처리 실패 — 차수 정보 없이 진행: %s' % _e)
    INTAKE_ROWS, INTAKE_SRC = [], ''
print('입고스케줄: %d행 · %s' % (len(INTAKE_ROWS), INTAKE_SRC or '못 읽음 — 차수 정보 없이 진행'))
_lot_bad = []
if INTAKE_ROWS:
    for s in data:
        key = s.get('altStyle') or s['style']
        is_run = s['line'] == '러닝'
        has_re = bool(s.get('re')) or any(r.get('tab') == 're' and r.get('style') == key for r in INTAKE_ROWS)
        if not (is_run or has_re):
            continue
        cols = []
        for c in (s.get('_newColors') or s['colors']):
            p0, pr, ir = CO_SPLIT.get((key, c['color']), (None, None, None))
            if p0 is None:
                p0 = (c.get('plan') or 0) - (pr or 0)
            cols.append({'color': c['color'], 'cname': c['cname'], 'p0': int(p0 or 0), 'pr': int(pr or 0), 'ir': int(ir or 0),
                         'qtyIn': int(c.get('qtyInFull', c['qtyIn']) or 0), 'total': int(c['total'] or 0)})
        base = LOTS_RUN.get(s['style']) if is_run and s.get('popup') else None
        try:
            res = LOTMOD.make_lots(key, cols, INTAKE_ROWS, _lot_today, base=base, first_in_date=s.get('inDate') or '')
        except Exception as _e:
            print('[경고] 차수 분해 실패 — %s 는 기존 팝업으로 둠: %s' % (s['style'], _e))
            continue
        lots = res['lots']
        # 합계 대조 — 입고·판매 합이 카드(러닝은 팝업 현재고·판매)와 같아야 한다
        in_sum = sum(L['recv'] for L in lots)
        sold_sum = sum(L['sold'] for L in lots)
        in_card = s['popup']['stat']['stock'] if base is not None else ((s.get('ttlFull') or s['ttl'])['qtyIn'] or 0)
        sold_card = s['popup']['stat']['sales'] if base is not None else (s['ttl']['total'] or 0)
        if abs(in_sum - in_card) > 0.5 or abs(sold_sum - sold_card) > 0.5:
            # 합이 카드와 다르면 화면에 다른 숫자를 보이느니 이 카드는 차수 정보를 빼고 옛 팝업으로 둔다
            _lot_bad.append('%s 입고 %s/%s 판매 %s/%s' % (s['style'], in_sum, in_card, sold_sum, sold_card))
            if os.environ.get('LOT_DEBUG'):
                print('[LOT_DEBUG]', s['style'], 'cols', cols, ' base', base, ' lots', [(L['label'], L['recv'], L['sold'], [(c['c'], c['recv']) for c in L['colors']]) for L in lots])
            continue
        s['lots'] = {'list': lots, 'meta': res['meta'], 'src': INTAKE_SRC}
        if any(L['kind'] == 're' for L in lots):
            s['reorder'] = 'O'
        s['reN'] = [L['n'] for L in lots if L['kind'] == 're']
    _keys = {(s.get('altStyle') or s['style']) for s in data}
    _lost = sorted({r.get('style') for r in INTAKE_ROWS if r.get('tab') == 're' and r.get('style') and r.get('style') not in _keys})
    if _lost:
        print('[참고] 입고스케줄 리오더 행이 있는데 카드에 없는 품번(차수 화면에 안 나옴): %s' % ', '.join(_lost))
    _nl = sum(1 for s in data if s.get('lots'))
    _nr = sum(1 for s in data if s.get('reN'))
    print('차수 분해: %d장 (리오더 있는 카드 %d장)' % (_nl, _nr))
    if _lot_bad:
        print('[경고] 차수 합계가 카드와 달라 옛 팝업으로 둔 카드 %d장: %s' % (len(_lot_bad), ' | '.join(_lot_bad[:6])))

# ---- 온라인/오프라인 판매 (build/chan.py, MD 2026-10-19) ----
# 스타일맵에는 채널별 판매가 없어 구글 시트 MARK 탭(신상 판매 리뷰와 같은 팀 정의)을 직접 읽는다(2026-11-30, 전에는 허브 리뷰 중간 파일). 기준일이 카드 마감일과 같을 때만 숫자가 맞는다.
import chan as CHANMOD
if SEASON == 'SS': CHANMOD = None
_ch_cards = {(s.get('altStyle') or s['style']): [c['color'] for c in s['colors']] for s in data}
# 러닝은 신품번만 — 구품번(이월)을 더하려 했으나 MARK '누적' 이 출시 이후 전체(작년 판매 포함)라 8/1~ 몫만 뗄 수 없어 뺐다 (2026-11-30, WBE4L10522 온라인 누계 11,622 vs 카드 7,403)
try:
    CH_BY, CH_AT, CH_SRC = CHANMOD.load(HERE, _hub_data, DATA_END, _ch_cards)
except Exception as _e:
    print('[경고] 온/오프 판매 처리 실패 — 온/오프 없이 진행: %s' % _e)
    CH_BY, CH_AT, CH_SRC = {}, '', ''
for s in data:
    v = CH_BY.get(s.get('altStyle') or s['style'])
    if v:
        s['ch'] = v
print('온/오프 판매: %d장 · MARK 기준일 %s · %s' % (sum(1 for s in data if s.get('ch')), CH_AT or '-', CH_SRC or '못 읽음'))
# 이전 산출물에는 차수·온/오프가 있었는데 이번 빌드엔 없다 = 다른 PC 에서 허브 폴더·스냅샷이 없어 기능이 조용히 사라지는 경우 — 크게 알린다
try:
    _prev_html = open(OUT_CARD, encoding='utf-8').read() if os.path.exists(OUT_CARD) else ''
    for _what, _key, _n in (('차수(초도·리오더)', '"lots":', sum(1 for s in data if s.get('lots'))), ('온/오프 판매', '"ch":', sum(1 for s in data if s.get('ch')))):
        if _key in _prev_html and _n == 0:
            print('[경고] ★★ 이전 산출물에는 %s 정보가 있었는데 이번 빌드에는 없습니다 — 허브 폴더(INTAKE_DIR)·스냅샷 파일을 확인하세요. 이대로 허브에 올리면 해당 화면이 사라집니다.' % _what)
except Exception:
    pass

# ---- 이미지 ----
# 1순위: Supabase 갤러리 URL (파일 용량을 줄이려고 링크로 사용)
# 2순위: 구글 시트에서 뽑아둔 도식화 이미지(base64) 를 카드에 정적으로 삽입
SUPA = 'https://ijawemotwqhlilagqwfs.supabase.co/storage/v1/object/public/product-gallery/'
CACHE = os.path.join(HERE, 'supabase_cache.json')
cache = json.load(open(CACHE, encoding='utf-8')) if os.path.exists(CACHE) else {}


def supa_has(code):
    """Supabase 갤러리에 이미지가 있는지 (결과는 캐시)"""
    if code in cache:
        return cache[code]
    import urllib.request
    try:
        req = urllib.request.Request(SUPA + code + '/cut_0.jpg', method='HEAD')
        cache[code] = urllib.request.urlopen(req, timeout=15).status == 200
    except Exception:
        cache[code] = False
    return cache[code]


import concurrent.futures as _cf
todo = [c for s in styles.values() for c in s['imgCodes'] if c not in cache]
if todo:
    with _cf.ThreadPoolExecutor(16) as ex:
        list(ex.map(supa_has, dict.fromkeys(todo)))
    json.dump(cache, open(CACHE, 'w', encoding='utf-8'))

gs_path = os.path.join(HERE, 'gs_images.json')
gs = json.load(open(gs_path, encoding='utf-8')) if os.path.exists(gs_path) else {}
linked = saved = 0
written = set()

# 1순위: NAS 촬영원본 제품컷 정면 (build/nas_images.json — 2026-11-03 사용자 지시로 Supabase·도식화보다 우선)
# 원본은 3000x4000 1~5MB 라 카드용으로 세로 720px 로 줄여 share/img/ 에 저장한다. NAS 가 안 열리는 PC 에서는
# 이미 만들어 둔 share/img 파일을 그대로 쓴다. 매핑 선별은 build/nas_images.json 의 note 참고.
_nas_path = os.path.join(HERE, 'nas_images.json')
if os.path.exists(_nas_path):
    _nas = json.load(open(_nas_path, encoding='utf-8'))
    _root = _nas.get('root', '').replace(chr(92), '/')
    _n_new = _n_keep = 0
    for s in styles.values():
        ent = _nas['images'].get(s['style'])
        if not ent:
            continue
        name = s['style'].upper() + '.jpg'
        path = os.path.join(IMG_DIR, name)
        # 'file' = build/ 기준 로컬 파일(사용자 제공 이미지 등) · 'src' = NAS root 기준 경로
        src = os.path.join(HERE, ent['file']) if ent.get('file') else _root + '/' + ent['src']
        if os.path.exists(src):
            try:
                from PIL import Image, ImageOps
                im = ImageOps.exif_transpose(Image.open(src))
                if im.mode in ('RGBA', 'LA', 'P'):          # 투명배경 PNG 는 흰색 위에 합성
                    im = im.convert('RGBA')
                    bg = Image.new('RGB', im.size, (255, 255, 255))
                    bg.paste(im, mask=im.split()[-1])
                    im = bg
                im = im.convert('RGB')
                im.thumbnail((720, 720))
                im.save(path + '.tmp', 'JPEG', quality=85, optimize=True)
                if not os.path.exists(path) or open(path, 'rb').read() != open(path + '.tmp', 'rb').read():
                    os.replace(path + '.tmp', path)
                    _n_new += 1
                else:
                    os.remove(path + '.tmp')
            except Exception as e:
                print('  NAS 이미지 실패:', s['style'], e)
        if os.path.exists(path):
            s['img'] = 'img/' + name
            s['imgSrc'] = ent.get('kind', 'NAS')
            written.add(name)
            _n_keep += 1
    print('NAS 제품컷: %d장 사용 (새로 저장 %d장)' % (_n_keep, _n_new))

# 2순위: Supabase 링크 / 3순위: 도식화(gs_images) — NAS 제품컷이 없는 카드만
for s in styles.values():
    if s.get('img'):
        continue
    hit = [c for c in s['imgCodes'] if cache.get(c)]
    if hit:                                   # Supabase 에 있으면 링크로 사용
        s['imgCodes'] = hit + [c for c in s['imgCodes'] if c not in hit]
        linked += 1
        continue
    for c in [s['style']] + s['imgCodes']:    # 없으면 share/img/ 에 파일로 저장
        uri = gs.get(c.upper())
        if not uri:
            continue
        name = c.upper() + '.jpg'
        path = os.path.join(IMG_DIR, name)
        raw = base64.b64decode(uri.split(',', 1)[1])
        if not os.path.exists(path) or open(path, 'rb').read() != raw:
            open(path, 'wb').write(raw)       # 내용이 같으면 다시 쓰지 않음(깃 diff 방지)
        s['img'] = 'img/' + name
        written.add(name)
        saved += 1
        break

# 더 이상 쓰이지 않는 이미지 파일 정리 (SS 모드에서는 FW 카드 이미지가 남아 있어야 하므로 건드리지 않는다)
# 2026-11-09: 26SS 카드(share/26ss-sales-cards.html)가 쓰는 이미지도 남긴다 — FW 빌드를 SS 빌드 뒤에 다시 돌리면 SS 카드 이미지가 지워지던 문제.
_keep_ss = set()
try:
    _ss_html = os.path.join(os.path.dirname(IMG_DIR), '26ss-sales-cards.html')
    if SEASON == 'FW' and os.path.exists(_ss_html):
        _keep_ss = set(re.findall(r'img/([A-Za-z0-9_\-]+\.jpg)', open(_ss_html, encoding='utf-8').read()))
except Exception as _e:
    print('[경고] 26SS 카드 이미지 목록을 읽지 못함:', _e)
for f in (os.listdir(IMG_DIR) if SEASON == 'FW' else []):
    if f.lower().endswith('.jpg') and f not in written and f not in _keep_ss:
        os.remove(os.path.join(IMG_DIR, f))
        print('  삭제(미사용):', f)

print('images: supabase 링크 %d / 파일 %d장 (share/img) / 카드 %d' % (linked, len(written), len(data)))

# ---- 주차별 판매 추이 (2026-11-09 사용자: 26SS·26FW 카드 공통) — 시즌 시작 주 ~ W1, 스타일 합 + 컬러별 ----
TREND = {'weeks': globals().get('TREND_WEEKS') or []}
for s in data:
    s.pop('_newColors', None)                        # 차수 분해용 임시값 — 카드 JSON 에는 싣지 않는다
    cols = [c for c in s['colors'] if c.get('wk')]
    if not cols:
        continue
    n = max(len(c['wk']) for c in cols)
    ttl = [0] * n
    for c in cols:
        for i, v in enumerate(c['wk']): ttl[i] += v
    s['wk'] = {'ttl': ttl, 'colors': {c['color']: c['wk'] for c in cols}}
    for c in s['colors']: c.pop('wk', None)
print('주차별 추이: %d주 (%s ~ %s) · 카드 %d장' % (len(TREND['weeks']), TREND['weeks'][0] if TREND['weeks'] else '-', TREND['weeks'][-1] if TREND['weeks'] else '-', sum(1 for s in data if s.get('wk'))))


def render(tpl_name, out_path, **repl):
    tpl = open(os.path.join(HERE, tpl_name), encoding='utf-8').read()
    for k, v in repl.items():
        tpl = tpl.replace(k, v)
    tpl = tpl.replace('__UPDATED__', updated)
    open(out_path, 'w', encoding='utf-8').write(tpl)
    print('written:', out_path, round(len(tpl.encode()) / 1e6, 2), 'MB')


def card_tokens():
    """카드 템플릿 치환 — 시즌 라벨·시점재고 날짜·시즌 시작 등 (26SS 카드는 같은 템플릿을 시즌 글귀만 바꿔 쓴다)"""
    return {'/*__DATA__*/[]': json.dumps(data, ensure_ascii=False), '__DATAEND__': DATA_END, '__CHAT__': globals().get('CH_AT', '') or '',
            '/*__TREND__*/{}': json.dumps(TREND, ensure_ascii=False), '__SEASON__': '26' + SEASON,
            '__SEASON_START__': '8/1' if SEASON == 'FW' else '1/1', '__STOCK_DATE__': '26.07.31' if SEASON == 'FW' else '25.12.31'}


if SEASON == 'SS':
    base = os.path.basename(SRC)
    updated = '20%s-%s-%s' % (base[0:2], base[2:4], base[4:6]) if base[:6].isdigit() else ''
    render('salecards_template.html', OUT_CARD, **card_tokens())
    # 26SS 시즌 판매 현황(허브, KWAN 의 G.I 종합 셀 화면)에도 같은 원천으로 계산한 26SS 종합값을 이번 주차로 넣는다 (2026-11-09 사용자)
    try:
        import annual_gs, ss_status
        _ss_block, _ = annual_gs.build(GS, verbose=False)
        ss_status.update(_ss_block, GS['ref'], os.path.basename(SRC))
    except Exception as _e:
        print('[경고] 26SS 시즌 판매 현황 갱신 실패 — 카드는 정상:', type(_e).__name__, _e)
    print('26SS 카드 완료 — 집계표·연간은 FW 빌드에서 만든다')
    sys.exit(0)

# ---------------- '종합' 시트 -> 집계표 데이터 ----------------
# 좌측 블록(신상품) 지표 열. 러닝 블록은 여기서 27칸 오른쪽으로 밀려 있다.
MET = dict(styles='G', sku='H', plan='I', inM='J', inSku='K', qtyIn='L', inRate='M',
           planCost='N', cost='O', tag='Q', mu='S', sales='T', sellRate='U',
           salesTag='V', salesAmt='W', salesCost='X', disc='Y', wkQty='Z', wkAmt='AA')
# 전년비교 25년 블록(BD~BI) — 신상품은 '전년도 메인', 러닝 행은 '전년도 러닝'
PREV = dict(qtyIn='BD', sales='BE', sellRate='BF', salesTag='BG', salesAmt='BH', disc='BI')
# 25FW 시즌 판매 현황 블록은 26FW 블록을 26칸 오른쪽으로 그대로 옮겨 놓은 구조다
PY_OFF = 26
SUM = {'block1': [], 'newItem': [], 'newCat': [], 'runItem': [], 'runCat': [], 'seasonCat': [],
       'genderItem': [], 'genderCat': []}


# 26FW 리오더 행(시즌별 + TTL) — 판매 지표는 없다(차수로 못 나눔). 화면의 '리오더 수량 포함' 버튼이 켜지면
# 기획량·입고량·원가·TAG 를 시즌·러닝·합계 행에 더한다(스타일수·SKU 는 같은 스타일이라 더하지 않는다).
def _re_row(name, t):
    d = {'name': name, 'styles': t['styles'], 'sku': t['sku'], 'plan': t['plan'], 'inM': t['inM'], 'inSku': t['inSku'],
         'qtyIn': t['qtyIn'], 'planCost': t['planCost'], 'cost': t['cost'], 'tag': t['tag'], 'codes': sorted(t['codes'])}
    d['inRate'] = t['qtyIn'] / t['plan'] if t['plan'] else None
    d['costV'] = round(t['cost'] * 1.1) if t['cost'] else None
    d['mu'] = round(t['tag'] / t['cost'] / 1.1, 2) if t['tag'] and t['cost'] else None
    d['muPlan'] = None
    d['_k'] = 'reorder|%s' % name
    return d


_reTTL = {'styles': 0, 'sku': 0, 'plan': 0, 'inM': 0, 'inSku': 0, 'qtyIn': 0, 'planCost': 0, 'cost': 0, 'tag': 0, 'codes': []}
for _t in REORDER.values():
    for _k in _reTTL:
        _reTTL[_k] += _t[_k]
SUM['reorder'] = [_re_row(_n, REORDER[_n]) for _n in ('가을', '겨울', '러닝') if _n in REORDER] + [_re_row('TTL', _reTTL)]
print('26FW 리오더: ' + ' · '.join('%s %d스타일/%dSKU 기획 %s 입고 %s' % (d['name'], d['styles'], d['sku'], format(int(d['plan']), ','), format(int(d['qtyIn']), ','))
                                  for d in SUM['reorder']))

if SUM_SHEET in wb.sheetnames:
    rows = list(wb[SUM_SHEET].iter_rows(min_row=1, max_row=400, values_only=True))   # 성별 블록이 234행까지 온다

    def cell(r, col, off=0):
        row = rows[r - 1]
        i = C(col) + off
        return row[i] if len(row) > i else None

    def vals(r, cols, off=0):
        v = {k: num(cell(r, c, off)) for k, c in cols.items()}
        if 'mu' in v:        # 종합 시트 S열(MUP)을 그대로 믿지 않고 직접 계산
            v['costV'] = round(v['cost'] * 1.1) if v.get('cost') else None
            v['mu'] = round(v['tag'] / v['cost'] / 1.1, 2) if v.get('tag') and v.get('cost') else None
            v['muPlan'] = round(v['tag'] / v['planCost'] / 1.1, 2) if v.get('tag') and v.get('planCost') else None
            v['muReal'] = round(v['salesAmt'] / v['salesCost'] / 1.1, 2) if v.get('salesAmt') and v.get('salesCost') else None
        return v

    # 1) 26FW 시즌별/복종별 + 전년비교 (7~23행)
    season, mode = '', 'new'
    for r in range(7, 24):
        c, d, e = txt(cell(r, 'C')), txt(cell(r, 'D')), txt(cell(r, 'E'))
        if d:
            season = d
        if c == '러닝':
            mode = 'run'
        rec = {'season': '' if mode == 'run' else season, 'item': e, 'mode': mode,
               'cur': vals(r, MET), 'prev': vals(r, PREV),
               'py': vals(r, MET, PY_OFF)}
        if c == 'TTL':
            rec.update(item='TTL', season='', kind='신상품 TTL' if mode == 'new' else '전체 TTL')
            mode = 'run' if mode == 'new' else mode
        elif e == 'TTL':
            rec['kind'] = ('%s TTL' % season) if mode == 'new' else '러닝 TTL'
        elif e:
            rec['kind'] = '항목'
        else:
            continue
        SUM['block1'].append(rec)

    # 2~4) 신상품/러닝 복종·카테고리별 (30~66행)
    # 신상품 블록은 26FW(오프셋 0) 옆에 25FW(+26) 가 나란히 있고, 러닝 블록은 +53 이다.
    # 러닝 시점재고(26.07.31) 블록은 CE~CR 에 같은 행 배치로 붙어 있는데, 입고·원가 구간이
    # 없는 축약 레이아웃이라 오프셋으로 못 맞춘다 — 열을 직접 지정한다.
    STK = dict(qtyIn='CJ', sales='CK', salesTag='CM', salesAmt='CN',
               disc='CP', wkQty='CQ', wkAmt='CR')

    def stk_vals(r):
        """러닝 구재고(시점재고) 실적. 값이 하나도 없으면 None."""
        d = {k: num(cell(r, c)) for k, c in STK.items()}
        return d if any(v for v in d.values()) else None

    for key_item, key_cat, off, py_off in (('newItem', 'newCat', 0, PY_OFF),
                                           ('runItem', 'runCat', 53, None)):
        gubun = ''
        for r in range(30, 67):
            d, e, f = (txt(cell(r, 'D', off)), txt(cell(r, 'E', off)),
                       txt(cell(r, 'F', off)))
            v = vals(r, MET, off)
            py = vals(r, MET, py_off) if py_off is not None else None
            if not f and py_off is not None:        # 25FW 블록에만 있는 카테고리(셋업류) — 이름을 그쪽에서 가져온다
                f = txt(cell(r, 'F', py_off))
                # 이름 칸이 양쪽 다 비었는데 25FW 값만 있는 행(종합 35행 OUTER 2,080장) — 이름 없이라도 실어 합이 맞게 한다
                if not f and not e and gubun and not d.endswith('TOTAL') and 'ACC제외' not in d and any((py.get(k) or 0) for k in ('qtyIn', 'sales')):
                    f = '(명칭 없음)'
            if key_item == 'runItem':
                # 기본 표시는 26FW 기획분 그대로. 시점재고는 따로 실어 두고
                # 화면에서 '기획+시점재고' 로 켰을 때만 합친다.
                v['stk'] = stk_vals(r)
            if d.endswith('TOTAL') and 'ACC제외' not in d:
                SUM[key_item].append({'item': d.replace(' TOTAL', '').strip(), 'py': py, **v})
                continue
            if d and not d.endswith('TOTAL'):
                gubun = d
            if f:                                   # 카테고리명이 있는 행만 카테고리 집계
                # 26FW 값이 없어도 25FW 동시점 값이 있으면 싣는다 — 안 그러면 전년 하위 카테고리 합이 복종 행과 어긋난다
                if any((v.get(k) or 0) for k in ('plan', 'qtyIn', 'sales')) or (py and any((py.get(k) or 0) for k in ('qtyIn', 'sales'))):
                    SUM[key_cat].append({'item': gubun, 'cat': f, 'code': e, 'py': py, **v})

    # 5) 시즌(가을/겨울)별 카테고리 상세 — 66행 아래, A열에 시즌이 적혀 있는 블록
    cur_season, gubun = '', ''
    for r in range(66, len(rows) + 1):      # 시트가 150행보다 짧을 수 있다
        a = txt(cell(r, 'A'))
        # A열 시즌 표시가 빠진 행(종합 91행 저지셋업상의)도 25FW 이름이 있으면 같은 시즌 블록으로 본다
        if not a and cur_season and txt(cell(r, 'F', PY_OFF)):
            a = cur_season
        if a not in ('가을', '겨울'):
            continue
        if a != cur_season:
            cur_season, gubun = a, ''
        d = txt(cell(r, 'D'))
        e, f = txt(cell(r, 'E')), txt(cell(r, 'F')) or txt(cell(r, 'F', PY_OFF))
        if d and not d.endswith('TOTAL') and 'ACC제외' not in d:
            gubun = d
        if f:
            v, py = vals(r, MET), vals(r, MET, PY_OFF)
            if any((v.get(k) or 0) for k in ('plan', 'qtyIn', 'sales')) or any((py.get(k) or 0) for k in ('qtyIn', 'sales')):
                SUM['seasonCat'].append({'season': a, 'item': gubun, 'cat': f, 'code': e, 'py': py, **v})

    # 6) 성별(여성/남성) 카테고리 상세 (2026-09-28 추가) — C열에 성별 머리글이 있는 블록 (152행 아래).
    # 시즌 블록과 달리 A열 표시가 없고 25FW 짝(+26)도 없다. 복종 TOTAL 행이 부모, 카테고리명 행이 하위.
    # 스타일수/SKU/기획량은 MDP 로 덮지 않고 종합 시트(ERP 작지) 값을 그대로 쓴다.
    gender, gubun = '', ''
    for r in range(66, len(rows) + 1):
        c = txt(cell(r, 'C'))
        if c in ('여성', '남성', '공용'):
            gender, gubun = c, ''
            continue
        if not gender or txt(cell(r, 'A')) in ('가을', '겨울'):
            continue
        d, e, f = txt(cell(r, 'D')), txt(cell(r, 'E')), txt(cell(r, 'F'))
        if d.endswith('TOTAL') and 'ACC제외' not in d:
            SUM['genderItem'].append({'gender': gender, 'item': d.replace('TOTAL', '').strip() or 'TOTAL',
                                      'py': None, **vals(r, MET)})
            continue
        if d and 'ACC제외' not in d:
            gubun = d
        if f and gubun:
            v = vals(r, MET)
            if any((v.get(k) or 0) for k in ('plan', 'qtyIn', 'sales')):
                SUM['genderCat'].append({'gender': gender, 'item': gubun, 'cat': f, 'code': e, 'py': None, **v})

# ---- 종합 시트 중복 행 보정 (2026-09-14) ----
# 종합 시트 62행처럼 카테고리 코드(E)가 비어 있는데 카테고리명(F)이 위의 코드 행과 같은 행은
# 이름으로 합산하는 수식 행이라 같은 값을 한 번 더 싣는다(260914: 기타액세서리 ET 와 동일 —
# 입고 973·판매 13·전년 999/41). 시트의 ACC TOTAL· TOTAL·시즌 요약(7~23행) TTL·전년 블록까지
# 그 값이 들어가므로, 카테고리 행을 빼고 상위 합계에서도 같은 값을 뺀다.
# 스타일수/SKU/기획량은 뒤에서 MDP 로 다시 채우므로 여기서는 시트에서 온 수량·금액만 다룬다.
DUP_KEYS = [k for k in MET if k not in ('styles', 'sku', 'plan', 'inRate', 'mu', 'sellRate', 'disc')]


def _dup_sub(dst, src):
    """dst 에서 src 의 수량·금액을 빼고 파생 지표(판매율·할인율·배수)를 다시 계산"""
    if not dst or not src:
        return
    for k in DUP_KEYS:
        if dst.get(k) is not None and src.get(k):
            dst[k] = dst[k] - src[k]
    if dst.get('qtyIn'):
        dst['sellRate'] = (dst.get('sales') or 0) / dst['qtyIn']
    if dst.get('salesTag'):
        dst['disc'] = 1 - (dst.get('salesAmt') or 0) / dst['salesTag']
    if dst.get('cost'):
        dst['costV'] = round(dst['cost'] * 1.1)
        dst['mu'] = (dst.get('tag') or 0) / dst['cost'] / 1.1
    if dst.get('planCost'):
        dst['muPlan'] = (dst.get('tag') or 0) / dst['planCost'] / 1.1
    if dst.get('salesCost'):
        dst['muReal'] = (dst.get('salesAmt') or 0) / dst['salesCost'] / 1.1


def _grp(item):
    return 'ACC' if str(item).startswith('ACC') else item


DUPS = []                                   # (블록, 시즌, 복종, 카테고리명, 값, 전년값)
for _name in ('newCat', 'runCat', 'seasonCat'):
    _seen, _keep = {}, []
    for _d in SUM[_name]:
        _key = (_d.get('season', ''), _d['item'], _d['cat'])
        if not _d['code'] and _key in _seen and _seen[_key]:
            DUPS.append((_name, _d.get('season', ''), _d['item'], _d['cat'],
                         {k: _d.get(k) for k in DUP_KEYS}, dict(_d.get('py') or {})))
            continue
        _seen[_key] = _seen.get(_key) or bool(_d['code'])
        _keep.append(_d)
    SUM[_name] = _keep
for _name, _season, _item, _cat, _v, _py in DUPS:
    if _name == 'seasonCat':
        continue                            # 시즌 블록은 아래 시즌 요약 보정으로 같이 맞는다
    _mode = 'new' if _name == 'newCat' else 'run'
    _itemKey = 'newItem' if _mode == 'new' else 'runItem'
    # 시즌은 시즌 카테고리 블록에서 같은 중복이 값이 있는 곳
    _dupSeasons = [d2[1] for d2 in DUPS if d2[0] == 'seasonCat' and d2[3] == _cat and any(d2[4].get(k) for k in ('qtyIn', 'sales'))] or ['가을']
    for _d in SUM[_itemKey]:
        if _grp(_d['item']) == _grp(_item) or _d['item'] == 'TOTAL':
            _dup_sub(_d, _v); _dup_sub(_d.get('py'), _py)
    for _d in SUM['block1']:
        hit = (_d['mode'] == _mode and _d.get('kind') == '항목' and _grp(_d['item']) == _grp(_item) and _d['season'] in _dupSeasons) \
            or (_d.get('kind') in ('%s TTL' % se for se in _dupSeasons)) \
            or _d.get('kind') in (('신상품 TTL' if _mode == 'new' else '러닝 TTL'), '전체 TTL')
        if hit:
            _dup_sub(_d['cur'], _v); _dup_sub(_d.get('py'), _py)
    print('종합 시트 중복 행 보정: %s %s "%s" — 입고 %s·판매 %s 를 상위 합계에서 뺌 (시즌 %s)' % (
        _name, _item, _cat, _v.get('qtyIn'), _v.get('sales'), ','.join(_dupSeasons)))

# 러닝 카테고리 블록에는 25FW 짝이 없다 — 시즌/복종 블록(18~22행)의 25FW 값을 복종별로 붙여 준다
_runPy = {}
for _d in SUM['block1']:
    if _d['mode'] != 'run':
        continue
    if _d.get('kind') == '러닝 TTL':
        _runPy['TOTAL'] = _d['py']
    elif _d.get('kind') == '항목':
        _runPy[_d['item']] = _d['py']
for _d in SUM['runItem']:
    _d['py'] = _runPy.get(_d['item'])


# ---- 직전 스타일맵 대비 증감 ----
# 각 행에 고유 키를 달아 스냅샷과 대조한다. 날짜가 같은 파일을 다시 빌드하면
# 스냅샷을 덮지 않으므로 증감 표기가 그대로 유지된다.
for d in SUM['block1']:
    # kind 는 항목 행이면 모두 '항목' 이라 복종명(item)까지 넣어야 행이 구분된다
    d['_k'] = 'b1|%s|%s|%s|%s' % (d['mode'], d['season'], d['item'], d.get('kind') or '')
for name in ('newItem', 'runItem'):
    for d in SUM[name]:
        d['_k'] = '%s|%s' % (name, d['item'])
for name in ('newCat', 'runCat'):
    for d in SUM[name]:
        d['_k'] = '%s|%s|%s' % (name, d['item'], d['cat'])
for d in SUM['seasonCat']:
    d['_k'] = 'seasonCat|%s|%s|%s' % (d['season'], d['item'], d['cat'])
for d in SUM['genderItem']:
    d['_k'] = 'genderItem|%s|%s' % (d['gender'], d['item'])
for d in SUM['genderCat']:
    d['_k'] = 'genderCat|%s|%s|%s' % (d['gender'], d['item'], d['cat'])

MET_KEYS = list(MET.keys()) + ['stock']


def row_vals(d):
    src = d['cur'] if 'cur' in d else d
    return {k: src.get(k) for k in MET_KEYS if src.get(k) is not None}


def all_rows():
    for name in ('block1', 'newItem', 'newCat', 'runItem', 'runCat', 'seasonCat', 'genderItem', 'genderCat'):
        for d in SUM[name]:
            yield d
    for rows_ in SUM.get('gift', {}).values():      # 사은품('기타') 행도 스냅샷·전주 대비에 넣는다
        for d in rows_:
            yield d
    for d in SUM.get('reorder', []):                # 26FW 리오더 행도 스냅샷·전주 대비에 넣는다
        yield d


SNAP = os.path.join(HERE, 'sum_prev.json')
snap = json.load(open(SNAP, encoding='utf-8')) if os.path.exists(SNAP) else None
# v3: 스타일수/SKU/기획량 정의가 MDP 기준으로 바뀜 · v4: 다시 스타일맵(종합 시트) 기준 — 구버전 값은 비교하지 않는다
def _gift_sub(dst, src):
    """dst(상위 합계 행)에서 사은품 카테고리 행 src 의 값을 뺀다"""
    if not dst or not src:
        return
    for k in ('styles', 'sku', 'plan'):
        if dst.get(k) is not None and src.get(k):
            dst[k] = dst[k] - src[k]
    _dup_sub(dst, src)
    if dst.get('inRate') is not None:
        dst['inRate'] = (dst.get('qtyIn') or 0) / dst['plan'] if dst.get('plan') else None


if snap and not snap.get('giftOut'):
    for _rows in (snap.get('rows', {}), snap.get('carry', {})):
        for _se in ('가을', '겨울'):
            _g = _rows.get('seasonCat|%s|ACCESSORY|%s' % (_se, GIFT_CAT))
            for _k in ('b1|new|%s|ACC|항목' % _se, 'b1|new|%s|TTL|%s TTL' % (_se, _se), 'b1|new||TTL|신상품 TTL', 'b1|run||TTL|전체 TTL'):
                _gift_sub(_rows.get(_k), _g)
        for _k in ('newItem|ACC', 'newItem|TOTAL'):
            _gift_sub(_rows.get(_k), _rows.get('newCat|ACCESSORY|%s' % GIFT_CAT))
        for _k in ('genderItem|남성|ACC', 'genderItem|남성|TOTAL'):
            _gift_sub(_rows.get(_k), _rows.get('genderCat|남성|ACCESSORY|%s' % GIFT_CAT))
    snap['giftOut'] = True

if snap and snap.get('ver') != 4:
    for _rows in (snap.get('rows', {}), snap.get('carry', {})):
        for _v in _rows.values():
            for _k in ('styles', 'sku', 'plan', 'inRate'):
                _v.pop(_k, None)
# ---- 스타일수/SKU/기획량은 MDP(수량 기획서)에서, 재고량은 카드 데이터에서 집계해 SUM 행에 주입 ----
from collections import defaultdict as _dd

# 재고: 신상품 = 입고-누계판매(카드), 러닝 = 시점재고+신규입고(카드 stock)
ITEM2BOK = {'OUTER': 'OUTER', 'KNIT': 'TOP', 'INNER (W/O KNIT)': 'TOP',
            'BOTTOM': 'BOTTOM', 'ACC': 'ACC', '기타': 'ACC'}
stkB, stkC = _dd(float), _dd(float)
for st in data:
    bok = ITEM2BOK.get(st['item'], 'ACC')
    if st['line'] == '메인':
        _t0 = TTL0.get(st['style'], st['ttl'])          # 집계표는 최초 기획 기준(기획입고 − 누계) 그대로 — 카드만 전체 기준으로 바뀜(2026-11-17)
        v = (_t0['qtyIn'] or 0) - (_t0['total'] or 0)
        stkB[(st['season'], bok)] += v
        stkC[(st['season'], st['cat2'])] += v
    else:
        v = st.get('stock', 0)
        stkB[('러닝', bok)] += v
        stkC[('러닝', st['cat2'])] += v

# MDP: data/26FW_MDP.xlsb 의 MDP 시트를 스타일 블록(AI열 STY=1 이 시작) 단위로 읽어
# ED열(컨펌여부)이 '확정' 인 스타일만 집계한다. SKU = 블록 안 컬러명(AM) 행 수,
# 기획량 = 컬러별수량(AN) 합. 구분 매핑: INNER -> TOP, SHOES -> ACC.
MDP_PATH = os.path.join(DATA_DIR, '26FW_MDP.xlsb')
mdpSeason, mdpBok = {}, {}
# 2026-10-02: 기획 ST수·SKU·기획량은 스타일맵(종합 시트) 백데이터 기준으로 한다(사용자 지시).
# MDP 확정 기준으로 되돌리려면 True — 그때는 data/26FW_MDP.xlsb 가 최신이어야 한다.
PLAN_FROM_MDP = False
mdp_loaded = False
if os.path.exists(MDP_PATH):
    from pyxlsb import open_workbook as _oxb
    _iE, _iF, _iH, _iP, _iAI, _iAJ, _iAK, _iAM, _iAN, _iED = (
        C('E'), C('F'), C('H'), C('P'), C('AI'), C('AJ'), C('AK'), C('AM'), C('AN'), C('ED'))
    BOKMAP = {'OUTER': 'OUTER', 'INNER': 'TOP', 'BOTTOM': 'BOTTOM', 'ACC': 'ACC', 'SHOES': 'ACC'}
    blocks, cur = [], None
    with _oxb(MDP_PATH) as _wb, _wb.get_sheet('MDP') as _ws:
        for _row in _ws.rows():
            _d = {c.c: c.v for c in _row}
            if _d.get(_iAI) == 1:                      # 스타일 시작
                if cur:
                    blocks.append(cur)
                _season = txt(_d.get(_iE))
                # 러닝 여부는 P열(러닝 구분)이 정본이다 — 시즌명에 '(러닝)' 표기가 빠진
                # 스타일이 있어(예: GF7UJP006 은 E열이 '겨울') 시즌명만 보면 러닝이 덜 잡힌다
                _run = txt(_d.get(_iP)) == '러닝' or '(러닝)' in _season
                # SKU/기획량은 스타일 행의 공식 열(AJ/AK)을 쓴다 — 컬러 행(AM/AN)은
                # 미입력분이 있어 합계가 모자랄 수 있다 (예: 컬러명 없는 SKU, 수량 미배분)
                cur = {'season': '러닝' if _run else _season,
                       'bok': BOKMAP.get(txt(_d.get(_iF)), 'ACC'),
                       'code': txt(_d.get(_iH)),                     # 아이템코드 (집계표 카테고리 코드와 대응)
                       'ok': False,
                       'mcode': txt(_d.get(C('AB'))),              # 메인품번
                       'sku': _d.get(_iAJ) if isinstance(_d.get(_iAJ), (int, float)) else 0,
                       'plan': _d.get(_iAK) if isinstance(_d.get(_iAK), (int, float)) else 0.0}
            if cur is None:
                continue
            if txt(_d.get(_iED)) == '확정':
                cur['ok'] = True
    if cur:
        blocks.append(cur)
    mdpCat, _code_fbok = {}, {}
    for b in blocks:
        if not b['ok'] or b['season'] not in ('가을', '겨울', '러닝') or b.get('mcode') in STAR:
            continue
        _code_fbok.setdefault(b['code'], b['bok'])
        for tgt in (mdpSeason.setdefault(b['season'], {'styles': 0, 'sku': 0, 'plan': 0}),
                    mdpCat.setdefault((b['season'], b['code']), {'styles': 0, 'sku': 0, 'plan': 0})):
            tgt['styles'] += 1
            tgt['sku'] += b['sku']
            tgt['plan'] += b['plan']
    # 복종 합계는 화면(종합 시트) 그룹 기준으로 아이템코드를 다시 묶는다.
    # MDP F열과 그룹이 다른 코드(예: 니트베스트 KV — MDP는 INNER, 화면은 OUTER)가 있어
    # F열로 합치면 부모 행과 하위 카테고리 합이 어긋난다.
    code2grp = {}
    for _name in ('seasonCat', 'newCat', 'runCat'):
        for _d in SUM[_name]:
            g = _d['item']
            code2grp.setdefault(_d['code'], 'ACC' if g.startswith('ACC') else g)
    for (season, code), v in mdpCat.items():
        g = code2grp.get(code) or _code_fbok.get(code, 'ACC')
        t = mdpBok.setdefault((season, g), {'styles': 0, 'sku': 0, 'plan': 0})
        for k in t:
            t[k] += v[k]
    mdpSeason['TTL'] = {k: sum(v[k] for v in mdpSeason.values()) for k in ('styles', 'sku', 'plan')}
    mdp_loaded = PLAN_FROM_MDP
    print('MDP 확정 기준:', {k: (v['styles'], v['sku'], round(v['plan'])) for k, v in mdpSeason.items()},
          '| 미확정 제외', sum(1 for b in blocks if not b['ok']), '스타일')
else:
    print('경고: %s 없음 — 스타일수/SKU/기획량을 MDP 로 대체하지 못함' % MDP_PATH)


def _sumv(ds):
    out = {'styles': 0, 'sku': 0, 'plan': 0}
    for d in ds:
        for k in out:
            out[k] += d[k]
    return out


def _put(row, agg, stock):
    if mdp_loaded:
        for k in ('styles', 'sku', 'plan'):
            row[k] = agg[k] if agg else None
        row.pop('inRate', None)          # 기획량이 MDP 기준으로 바뀌었으니 입고율은 다시 계산
    row['stock'] = stock


# MDP 로 덮기 전에 종합 시트의 기획 스타일수를 남겨 둔다 (ACC 는 아래에서 이 값으로 되돌린다)
for _name in ('block1', 'newItem', 'newCat', 'seasonCat'):
    for _d in SUM[_name]:
        _t = _d['cur'] if 'cur' in _d else _d
        _t['_sheetStyles'] = _t.get('styles')

# '*' 스타일은 종합 시트 집계에 들어 있으므로, 시트 값을 그대로 쓰는 곳(ACC 기획 스타일수 · 성별 블록)에서 뺀다.
# 품번 구조: GF + 숫자 + 성별(L=여성 / M·U=유니맨) + 카테고리 2자 + 번호. 입고·판매는 0 이라 다른 지표는 그대로다.
def _sub(row, key, v):
    if v and row.get(key) is not None:
        row[key] = row[key] - v

def _star_sub(row, sku, plan):
    for _k, _v in (('styles', 1), ('_sheetStyles', 1), ('sku', sku), ('plan', plan)):
        _sub(row, _k, _v)
    if row.get('inRate') is not None:
        row['inRate'] = (row.get('qtyIn') or 0) / row['plan'] if row.get('plan') else None


for _code, _st in STAR.items():
    if not _st['main']:
        continue
    _cat, _g = _code[4:6], ('여성' if _code[3] == 'L' else '남성')
    _sku = sum(1 for _k in _star_colors if _k[0] == _code)
    _plan, _se = _st['plan'], _st['season']
    # 복종 묶음은 카테고리 코드가 걸린 행에서 읽는다 (ACCESSORY -> ACC)
    _grp = next((_d['item'] for _d in SUM['newCat'] if _d.get('code') == _cat), '')
    _grp = 'ACC' if _grp.startswith('ACC') else _grp
    for _d in SUM['block1']:
        if _d['mode'] == 'new' and ((_d['season'] == _se and _d['item'] == _grp and _d.get('kind') == '항목')
                                    or _d.get('kind') in ('%s TTL' % _se, '신상품 TTL')):
            _star_sub(_d['cur'], _sku, _plan)
    for _d in SUM['newItem']:
        if _d['item'] in (_grp, 'TOTAL'):
            _star_sub(_d, _sku, _plan)
    for _d in SUM['newCat']:
        if _d.get('code') == _cat:
            _star_sub(_d, _sku, _plan)
    for _d in SUM['seasonCat']:
        if _d.get('code') == _cat and _d['season'] == _se:
            _star_sub(_d, _sku, _plan)
    _gub = ''
    for _d in SUM['genderCat']:
        if _d['gender'] == _g and _d.get('code') == _cat:
            _gub = _d['item']
            _star_sub(_d, _sku, _plan)
    for _d in SUM['genderItem']:
        if _d['gender'] == _g and (_d['item'] == 'TOTAL' or (_gub and (_gub.startswith(_d['item']) or _d['item'].startswith(_gub)))):
            _star_sub(_d, _sku, _plan)
if STAR:
    print("'*' 스타일 제외: %d건 — %s" % (len(STAR), ', '.join('%s(%s)' % (c, v['name']) for c, v in STAR.items())))

_Z = {'styles': 0, 'sku': 0, 'plan': 0}
_seasons = ('가을', '겨울')
_newTtl = _sumv(mdpSeason.get(k, _Z) for k in _seasons) if mdp_loaded else None
for d in SUM['block1']:
    if d['mode'] == 'run':
        continue
    tgt = d['cur']
    if d.get('kind') == '신상품 TTL':
        _put(tgt, _newTtl, sum(v for k, v in stkB.items() if k[0] in _seasons))
    elif d['item'] == 'TTL':
        _put(tgt, mdpSeason.get(d['season']), sum(v for k, v in stkB.items() if k[0] == d['season']))
    else:
        _put(tgt, mdpBok.get((d['season'], d['item'])), stkB[(d['season'], d['item'])])
for d in SUM['newItem']:
    if d['item'] == 'TOTAL':
        _put(d, _newTtl, sum(v for k, v in stkB.items() if k[0] in _seasons))
    else:
        _put(d, _sumv(mdpBok.get((se, d['item']), _Z) for se in _seasons),
             sum(v for k, v in stkB.items() if k[0] in _seasons and k[1] == d['item']))
for d in SUM['runItem']:
    if d['item'] == 'TOTAL':
        _put(d, mdpSeason.get('러닝'), sum(v for k, v in stkB.items() if k[0] == '러닝'))
    else:
        _put(d, mdpBok.get(('러닝', d['item'])), stkB[('러닝', d['item'])])
# 하위 카테고리: MDP 확정 스타일을 아이템코드별로 집계해 채운다
if mdp_loaded:
    _Zc = {'styles': 0, 'sku': 0, 'plan': 0}
    for d in SUM['seasonCat']:
        _put(d, mdpCat.get((d['season'], d['code']), _Zc), d.get('stock', 0))
    for d in SUM['newCat']:
        _put(d, _sumv(mdpCat.get((se, d['code']), _Zc) for se in _seasons), d.get('stock', 0))
    for d in SUM['runCat']:
        _put(d, mdpCat.get(('러닝', d['code']), _Zc), d.get('stock', 0))

# 신상품 ACC 의 기획 스타일수만 임시로 종합 시트 값을 쓴다 — MDP 에 ACC 확정이 반영되기 전까지.
# 복종 행을 바꾼 만큼 시즌 TTL·신상품 TTL 도 같이 옮겨 합계가 어긋나지 않게 한다.
# MDP 가 갱신되면 False 로 돌리면 된다.
ACC_STYLES_FROM_SHEET = True
_isacc = lambda it: (it or '').upper().startswith('ACC')
if mdp_loaded and ACC_STYLES_FROM_SHEET:
    _dlt = _dd(float)
    for d in SUM['block1']:
        if d['mode'] == 'new' and d['season'] and _isacc(d['item']):
            t = d['cur']
            _dlt[d['season']] += (t['_sheetStyles'] or 0) - (t.get('styles') or 0)
            t['styles'] = t['_sheetStyles']
    for d in SUM['block1']:
        if d['mode'] != 'new':
            continue
        if d.get('kind') == '신상품 TTL':
            d['cur']['styles'] = (d['cur'].get('styles') or 0) + sum(_dlt.values())
        elif d['item'] == 'TTL' and d['season']:
            d['cur']['styles'] = (d['cur'].get('styles') or 0) + _dlt[d['season']]
    for d in SUM['newItem']:
        if _isacc(d['item']):
            d['styles'] = d['_sheetStyles']
        elif d['item'] == 'TOTAL':
            d['styles'] = (d.get('styles') or 0) + sum(_dlt.values())
    for name in ('newCat', 'seasonCat'):
        for d in SUM[name]:
            if _isacc(d['item']):
                d['styles'] = d['_sheetStyles']
    print('ACC 기획 스타일수: 종합 시트 값 사용 (MDP 대비 증감 %s)' % dict(_dlt))
for _name in ('block1', 'newItem', 'newCat', 'seasonCat'):
    for _d in SUM[_name]:
        (_d['cur'] if 'cur' in _d else _d).pop('_sheetStyles', None)

if FREEZE:
    _n = 0
    for _d in all_rows():
        fz = FREEZE['rows'].get(_d['_k'])
        if not fz:
            continue
        t_ = _d['cur'] if 'cur' in _d else _d
        for k in ('inM', 'inSku', 'qtyIn'):
            t_[k] = fz.get(k)
        t_['sellRate'] = (t_.get('sales') or 0) / t_['qtyIn'] if t_.get('qtyIn') else None
        if 'inRate' in t_:
            t_['inRate'] = t_['qtyIn'] / t_['plan'] if t_.get('plan') and t_.get('qtyIn') is not None else None
        _n += 1
    print('입고 고정: 집계표 %d행 입고 ST·SKU·입고량 유지' % _n)

# ---- 사은품 제외 ----
# 종합 시트 합계에는 사은품이 들어 있으므로, 사은품 카테고리 행의 값을 상위 합계(복종·시즌 TTL·신상품·전체)에서 빼고
# 행 자체도 지운다. 입고 고정 뒤에 해야 고정된 입고에서도 같은 값이 빠진다. 재고(stock)는 카드에서 다시 세므로 건드리지 않는다.
_gn = 0
for _d in SUM['seasonCat']:
    if _d['cat'] != GIFT_CAT:
        continue
    _gn += 1
    for _b in SUM['block1']:
        if (_b['mode'] == 'new' and ((_b['season'] == _d['season'] and _b['item'] == 'ACC' and _b.get('kind') == '항목')
                                     or _b.get('kind') in ('%s TTL' % _d['season'], '신상품 TTL'))) or _b.get('kind') == '전체 TTL':
            _gift_sub(_b['cur'], _d)
            _gift_sub(_b.get('py'), _d.get('py'))
for _d in SUM['newCat']:
    if _d['cat'] == GIFT_CAT:
        for _n in SUM['newItem']:
            if _n['item'] in ('ACC', 'TOTAL'):
                _gift_sub(_n, _d)
                _gift_sub(_n.get('py'), _d.get('py'))
for _d in SUM['genderCat']:
    if _d['cat'] == GIFT_CAT:
        for _n in SUM['genderItem']:
            if _n['gender'] == _d['gender'] and _n['item'] in ('ACC', 'TOTAL'):
                _gift_sub(_n, _d)
# 2026-11-04: 사은품 행은 지우지 않고 '기타' 하위행으로 따로 넘긴다(SUM['gift']) — 집계표 화면의 ACC 아래 '기타' 행,
# '사은품 포함' 버튼을 켜면 화면에서 상위 합계에 다시 더한다(기본은 위에서 뺀 값 = 사은품 제외).
SUM['gift'] = {}
for _name in ('seasonCat', 'newCat', 'genderCat'):
    SUM['gift'][_name] = [dict(_d, cat='기타', srcCat=GIFT_CAT) for _d in SUM[_name] if _d['cat'] == GIFT_CAT]
    SUM[_name] = [_d for _d in SUM[_name] if _d['cat'] != GIFT_CAT]
if GIFT or _gn:
    print('사은품 제외: 카드 %d건(%s) · 집계표 사은품 행을 상위 합계에서 뺌' % (len(GIFT), ', '.join('%s %s' % kv for kv in GIFT.items())))

# ---- 실판매금액 보정 (AMT_FIX) ----
def _amt_sub(row, d_tot, d_wk):
    if not row:
        return
    if row.get('salesAmt') is not None:
        row['salesAmt'] -= d_tot
    if row.get('wkAmt') is not None and d_wk:
        row['wkAmt'] -= d_wk
    row['disc'] = 1 - (row.get('salesAmt') or 0) / row['salesTag'] if row.get('salesTag') else None
    if row.get('salesCost'):
        row['muReal'] = round((row.get('salesAmt') or 0) / row['salesCost'] / 1.1, 2)


if AMT_FIX_DIFF:
    _ws = ws_of(ST_MAIN)
    _st = st_cols(_ws)
    _h1 = [txt(v) for v in next(_ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    _iWk = _h1.index('판매(최근)')
    for _r in _ws.iter_rows(min_row=4, values_only=True):
        _code = txt(_r[_st['style']]) if len(_r) > _st['style'] else ''
        if _code not in AMT_FIX_DIFF:
            continue
        _d = AMT_FIX_DIFF[_code]
        _d['wk'] = (num(_r[_iWk + 2]) or 0) - (num(_r[_iWk]) or 0) * AMT_FIX[_code]   # 판매(최근) 판매금액 - 수량×단가
    for _code, _d in AMT_FIX_DIFF.items():
        _cat = _code[4:6]
        _g = '여성' if _code[3] == 'L' else '남성'
        _grp = next((x['item'] for x in SUM['newCat'] if x.get('code') == _cat), '')
        _grpB = 'ACC' if _grp.startswith('ACC') else _grp
        _se = _d['season']
        for _b in SUM['block1']:
            if (_b['mode'] == 'new' and ((_b['season'] == _se and _b['item'] == _grpB and _b.get('kind') == '항목')
                                         or _b.get('kind') in ('%s TTL' % _se, '신상품 TTL'))) or _b.get('kind') == '전체 TTL':
                _amt_sub(_b['cur'], _d['tot'], _d.get('wk', 0))
        for _n in SUM['newItem']:
            if _n['item'] in (_grp, 'TOTAL'):
                _amt_sub(_n, _d['tot'], _d.get('wk', 0))
        for _x in SUM['newCat']:
            if _x.get('code') == _cat:
                _amt_sub(_x, _d['tot'], _d.get('wk', 0))
        for _x in SUM['seasonCat']:
            if _x.get('code') == _cat and _x['season'] == _se:
                _amt_sub(_x, _d['tot'], _d.get('wk', 0))
        _gub = ''
        for _x in SUM['genderCat']:
            if _x['gender'] == _g and _x.get('code') == _cat:
                _gub = _x['item']
                _amt_sub(_x, _d['tot'], _d.get('wk', 0))
        for _x in SUM['genderItem']:
            if _x['gender'] == _g and (_x['item'] == 'TOTAL' or (_gub and (_gub.startswith(_x['item']) or _x['item'].startswith(_gub)))):
                _amt_sub(_x, _d['tot'], _d.get('wk', 0))
        print('실판매금액 보정: %s %s원 기준 — 누계 %+d원 · 주간 %+d원' % (_code, AMT_FIX[_code], -_d['tot'], -_d.get('wk', 0)))

# ---- 25FW 동시점에서 빼는 품번 ----
# 25FW 사은품이 기타액세서리로 들어와 전년 입고가 5만 장 부풀었다(QBE3U98007 드레스퍼퓸, 사용자 확인 2026-10-06).
# '전년비교BACK(~동시점,생판재)' 시트에서 해당 품번 행을 읽어 25FW(py) 상위 합계에서 뺀다. 26FW 쪽은 건드리지 않는다.
PY_EXCLUDE_CODES = ['QBE3U98007', 'SBE3U92099']     # SBE3U92099 리유저블백(25FW 가을 ACC, 입고 6,000장 · 판매 0) — MD 지시 2026-10-22
_back = next((nm for nm in wb.sheetnames if '전년비교' in nm), None)
if _back and PY_EXCLUDE_CODES:
    _ws = wb[_back]
    _h1 = [txt(v) for v in next(_ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    _h2 = [txt(v) for v in next(_ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    _si = _h2.index('스타일')
    _c = lambda label, k=0: _h1.index(label) + k
    for _r in _ws.iter_rows(min_row=4, values_only=True):
        _code = txt(_r[_si]) if len(_r) > _si else ''
        if _code not in PY_EXCLUDE_CODES:
            continue
        _g = lambda i: (num(_r[i]) or 0) if len(_r) > i else 0
        _qty_in = _g(_c('생산'))
        _v = {'styles': 1, 'plan': _g(_c('기획')), 'planCost': _g(_c('기획', 2)),
              'inM': 1 if _qty_in else 0, 'qtyIn': _qty_in, 'cost': _g(_c('생산', 2)), 'tag': _g(_c('생산', 1)),
              'sales': _g(_c('판매(기간)')), 'salesTag': _g(_c('판매(기간)', 1)), 'salesAmt': _g(_c('판매(기간)', 2)),
              'salesCost': _g(_c('판매(기간)', 3)), 'wkQty': _g(_c('판매(최근)')), 'wkAmt': _g(_c('판매(최근)', 2))}
        _se, _cat, _grp = txt(_r[_h2.index('시즌')]), txt(_r[_h2.index('아이템')]), txt(_r[_h2.index('품목')])
        _grp = 'ACC' if _grp.upper().startswith('ACC') else _grp
        for _b in SUM['block1']:
            if (_b['mode'] == 'new' and ((_b['season'] == _se and _b['item'] == _grp and _b.get('kind') == '항목')
                                         or _b.get('kind') in ('%s TTL' % _se, '신상품 TTL'))) or _b.get('kind') == '전체 TTL':
                _gift_sub(_b.get('py'), _v)
        for _n in SUM['newItem']:
            if _n['item'] in (_grp, 'TOTAL'):
                _gift_sub(_n.get('py'), _v)
        for _d in SUM['newCat']:
            if _d['cat'] == _cat and (_d['item'].startswith(_grp) or _grp.startswith(_d['item'])):
                _gift_sub(_d.get('py'), _v)
        for _d in SUM['seasonCat']:
            if _d['season'] == _se and _d['cat'] == _cat:
                _gift_sub(_d.get('py'), _v)
        print('25FW 제외: %s %s (%s %s %s) — 입고 %s · 누계 %s · 주간 %s' % (_code, txt(_r[_si + 1]), _se, _grp, _cat, int(_qty_in), int(_v['sales']), int(_v['wkQty'])))
        SUM.setdefault('pyExcl', []).append({'code': _code, 'name': txt(_r[_si + 1]).replace('제너럴아이디어 ', ''), 'qtyIn': int(_qty_in), 'costV': round(_v['cost'] * 1.1)})

# ---- 25FW 러닝 입고 = 이월 포함 (사용자 지시 2026-10-12) ----
# 종합 시트 AL19/AL20 의 25FW 러닝 입고 수식은 전년비교BACK 생산(이월 포함)에서 25.07.31 시점재고를 빼도록 바뀌어
# 있다(10/6). 그러면 25FW 러닝 누계판매(이월 품번 판매 포함)가 입고보다 커져 판매율이 100% 를 넘으므로,
# 시트가 뺀 시점재고(시점재고(~25.07.31) 시트 A열 '러닝' 행의 AS열 생산 수량, 품목별)를 다시 더해 이월 포함으로 돌린다.
# 시트 수식을 원래대로 되돌리면 두 번 더해지므로 그때는 False 로.
PY_RUN_INBOUND_WITH_CARRY = False   # 2026-10-12: 종합 시트 정의가 바뀌어 백데이터 값 그대로 쓴다
_stk25 = next((nm for nm in wb.sheetnames if '시점재고' in nm and '25.07' in nm), None)
if PY_RUN_INBOUND_WITH_CARRY and _stk25:
    _ws = wb[_stk25]
    _h2 = [txt(v) for v in next(_ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    _iA, _iG, _iAS = 0, _h2.index('품목'), C('AS')
    _carry = _dd(float)
    for _r in _ws.iter_rows(min_row=4, values_only=True):
        if len(_r) > _iAS and txt(_r[_iA]) == '러닝':
            _g = txt(_r[_iG]).upper()
            _carry['TOP' if _g.startswith(('KNIT', 'INNER')) else BOKMAP.get(_g, 'ACC')] += num(_r[_iAS]) or 0
    _n = 0
    for _b in SUM['block1']:
        if _b['mode'] != 'run' or not _b.get('py'):
            continue
        _py = _b['py']
        _add = (_carry.get(_b['item'], 0) if _b.get('kind') == '항목'
                else sum(_carry.values()) if _b.get('kind') in ('러닝 TTL', '전체 TTL') else 0)
        if not _add:
            continue
        # 기획량에도 같은 이월 물량을 더한다 — 26FW 의 '기획 + 시점재고' 보기와 같은 정의.
        # 입고에만 더하면 입고율이 488% 처럼 나온다 (2026-10-12 지적).
        _py['qtyIn'] = (_py.get('qtyIn') or 0) + _add
        if _py.get('plan') is not None:
            _py['plan'] = (_py.get('plan') or 0) + _add
        _py['sellRate'] = (_py.get('sales') or 0) / _py['qtyIn'] if _py['qtyIn'] else None
        if 'inRate' in _py:
            _py['inRate'] = _py['qtyIn'] / _py['plan'] if _py.get('plan') else None
        _n += 1
    # runItem 의 py 는 block1 의 같은 dict 를 가리키므로 따로 더하지 않는다
    print('25FW 러닝 입고 이월 포함: 시점재고(~25.07.31) %s 를 복종별로 더함 (%d행)' % (dict(_carry), _n))

# ---- 25FW 러닝 기획량 = 25.07.31 시점재고 + 이후 생산 (사용자 지시 2026-10-26, 안 ①) ----
# 종합 시트 AI19/AI20 은 기획 열이 아니라 재고 열(BACK BN '재고 전체' − 시점재고 BN '재고 채널')을 더하고 있어
# 판매가 쌓일수록 기획량이 줄어든다(101,408 -> 95,922 -> 84,433, 판매율 120%). 시트를 고치기 전까지 빌드에서
# 공급 기준으로 다시 계산한다: 기획 = 시점재고(~25.07.31) 시트 '재고 전체'(러닝 행, 복종별) + 25FW 러닝 입고(AL, 7/31 이후 생산).
# 판매율 = 누계 ÷ 기획, 입고율 = 입고 ÷ 기획. 시트 AI 수식을 같은 정의로 고치면 False 로 돌린다.
PY_RUN_PLAN_SUPPLY = False   # 2026-10-26: 종합 시트 AI 수식을 같은 정의로 고침(7/31 시점재고 + 입고량 AL) — 시트 값 그대로
if PY_RUN_PLAN_SUPPLY and _stk25:
    _ws = wb[_stk25]
    _h1 = [txt(v) for v in next(_ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    _h2 = [txt(v) for v in next(_ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    _iG = _h2.index('품목')
    _iStk = next(i for i in range(_h1.index('재고'), len(_h2)) if _h2[i] == '전체')
    _stock = _dd(float)
    for _r in _ws.iter_rows(min_row=4, values_only=True):
        if len(_r) > _iStk and txt(_r[0]) == '러닝':
            _g = txt(_r[_iG]).upper()
            _stock['TOP' if _g.startswith(('KNIT', 'INNER')) else BOKMAP.get(_g, 'ACC')] += num(_r[_iStk]) or 0
    for _b in SUM['block1']:
        if _b['mode'] != 'run' or not _b.get('py') or _b.get('kind') == '전체 TTL':
            continue
        _py = _b['py']
        _st = _stock.get(_b['item'], 0) if _b.get('kind') == '항목' else sum(_stock.values())
        _py['plan'] = _st + (_py.get('qtyIn') or 0)
        _py['sellRate'] = (_py.get('sales') or 0) / _py['plan'] if _py['plan'] else None
        _py['inRate'] = (_py.get('qtyIn') or 0) / _py['plan'] if _py['plan'] else None
    print('25FW 러닝 기획량 = 7/31 시점재고 %s + 이후 생산 (시트 AI 수식 대체)' % dict(_stock))

# 26FW 집계표 금액 기준 통일(2026-11-09 사용자): 수량은 리오더 제외인데 TAG(전 행)·러닝 원가는 리오더 포함이던 것을 리오더 제외로 맞춘다.
# 리오더 금액은 리오더 행에만 둔다 → '26FW 본 행 + 리오더 행 = 연간의 26FW 몫' 이 수량·금액 모두에서 성립. 구글 시트 원천일 때만.
FW_SPLIT = None
if GS and SUM.get('block1'):
    try:
        import annual_gs as _ags
        FW_SPLIT = _ags.fw_split_reorder(GS, SUM)
    except Exception as _e:
        print('[경고] 26FW 금액 기준 통일(리오더 제외)을 하지 못했습니다 — 종합 시트 값 그대로:', type(_e).__name__, _e)
print('집계표:', {k: len(v) for k, v in SUM.items()})


# 업데이트 날짜: 파일명 앞 6자리(YYMMDD)
base = os.path.basename(SRC)
updated = ''
if base[:6].isdigit():
    updated = '20%s-%s-%s' % (base[0:2], base[2:4], base[4:6])
print('updated:', updated)

if snap and snap.get('date') and snap['date'] != updated:
    hit = 0
    for d in all_rows():
        was = snap['rows'].get(d['_k'])
        if was:
            d['was'] = was
            hit += 1
    print('증감 비교: %s -> %s (%d행)' % (snap['date'], updated, hit))
elif snap:
    # 같은 날짜 파일을 다시 빌드한 경우 — 직전 스냅샷을 그대로 두고 증감도 유지
    for d in all_rows():
        was = snap.get('carry', {}).get(d['_k'])
        if was:
            d['was'] = was
    if snap.get('carry'):
        print('증감 비교: %s 유지' % snap.get('carryDate'))
else:
    print('증감 비교: 직전 스냅샷 없음 (이번 빌드부터 기록)')

# 스냅샷은 매 빌드 다시 쓴다 (지표 정의가 바뀌어도 다음 비교가 새 정의로 이뤄지도록).
# 같은 날짜를 다시 빌드하면 carry(직전 날짜 값)는 그대로 두어 증감 기준이 유지된다.
if not snap or snap.get('date') != updated:
    carry, carry_date = (snap or {}).get('rows', {}), (snap or {}).get('date')
else:
    carry, carry_date = snap.get('carry', {}), snap.get('carryDate')
json.dump({'ver': 4, 'giftOut': True, 'date': updated,
           'rows': {d['_k']: row_vals(d) for d in all_rows()},
           'carry': carry, 'carryDate': carry_date},
          open(SNAP, 'w', encoding='utf-8'), ensure_ascii=False)
print('스냅샷 저장:', os.path.basename(SNAP), updated)

render('salecards_template.html', OUT_CARD, **card_tokens())
# 주차별 보관: 이번 주 카드 데이터를 share/26fw-weeks/MMDD.json 으로 남기고 목록을 다시 쓴다 — 카드 페이지의 '주차' 줄이 읽는다 (2026-11-16 사용자)
if SEASON == 'FW' and DATA_END:
    try:
        sys.path.insert(0, HERE)
        import fwweeks
        fwweeks.save_week(DATA_END, data, TREND, globals().get('CH_AT', '') or '', updated, os.path.basename(SRC), 'live', '이번 빌드', basis='full')
        print('26fw-weeks: %s 저장 · 주차 %d개' % (DATA_END, len(fwweeks.rebuild_index())))
    except Exception as _e:
        print('[경고] 26fw-weeks 저장 실패:', _e)
# 26FW/25FW 블록 배치는 집계표의 '전년 대비 비교 DATA' 캡슐로 편입됐다 (별도 파일 없음)
render('summary_template.html', OUT_SUM,
       **{'/*__SUM__*/{}': json.dumps(SUM, ensure_ascii=False), '__DATAEND__': DATA_END})
# 연간(SS+FW) 탭 — 26SS 스타일맵(NAS)과 25SS 동시점. 겹치는 러닝 품번을 알려 주려고 26FW 러닝 목록(구품번)을 넘긴다.
import ss_data
try:
    # A열 = 기존품번 36개 뒤에 신품번 36개가 다시 이어져 있다(B열 = 신규러닝품번) — A열에서 B열(신품번)을 뺀 것이 구품번이다
    _fwr = [r for r in wb['26FW 러닝스타일 리스트'].iter_rows(min_row=2, max_row=300, max_col=2, values_only=True) if r and r[0]]
    _fw_run_old = sorted({txt(r[0]) for r in _fwr} - {txt(r[1]) for r in _fwr if len(r) > 1 and r[1]})
except Exception as _e:
    print('[경고] 26FW 러닝스타일 리스트를 읽지 못했습니다:', _e)
    _fw_run_old = []
SS = ss_data.load(fw_codes=_fw_run_old)
# 연간 러닝 — 26SS 러닝(구품번 31, 1/1~)과 26FW 러닝 '시점재고 합산'(구품번 36의 7/31 이월 + 8/1~ 판매)이 같은 구품번을 두 번 센다.
# 겹치는 품번을 찾아 이월분을 빼고, 두 파일이 서로 맞는지(오차 50장 이내) 확인한 값을 화면에 싣는다. 자세한 정의는 run_annual.py.
import run_annual
RUNY_SNAP = os.path.join(HERE, 'run_annual_snapshot.json')
RUNY = {}
try:
    _ss_path = ss_data.find_latest()
    if _ss_path and os.path.exists(_ss_path) and SS and not SS.get('fromSnapshot'):
        _stk = next((d.get('stk') for d in SUM['runItem'] if d['item'] == 'TOTAL'), None)
        try:                                                                      # 러닝 원본(NAS 런닝품번리스트) 품번 — 허브 inventory 사본
            _nas_json = json.load(open(os.path.join(os.path.dirname(ROOT), 'production-hub', 'inventory', 'running-codes.json'), encoding='utf-8'))
            _nas_run, _nas_seas = _nas_json.get('all') or [], _nas_json.get('bySeason') or {}
        except Exception as _e2:
            print('[경고] 러닝 원본 품번(running-codes.json)을 읽지 못했습니다 — 25년 러닝 목록 기준으로만 추가 품번을 찾습니다:', _e2)
            _nas_run, _nas_seas = [], {}
        RUNY = run_annual.build(wb, _ss_path, SS.get('runList') or [], _fw_run_old, _stk, nas_all=_nas_run, nas_seasons=_nas_seas)
        json.dump(RUNY, open(RUNY_SNAP, 'w', encoding='utf-8'), ensure_ascii=False)
    elif os.path.exists(RUNY_SNAP):
        RUNY = json.load(open(RUNY_SNAP, encoding='utf-8'))
        RUNY['fromSnapshot'] = True
        print('연간 러닝(시즌 기준): 저장된 스냅샷 사용')
    if RUNY:
        _ck = RUNY['checks']
        print('연간 러닝(시즌 기준): SS 러닝 %d · FW 구품번 %d → SS 러닝과 겹침 %d품번(이월 재고 %s장·8/1~판매 %s장) · 26SS 신상품과 겹침 %d품번(이월 재고 %s장·8/1~판매 %s장) · FW 전용 %d품번' % (
            _ck['ssN'], _ck['fwOldN'], _ck['overlapN'], int(_ck['carryOverlap']['qtyIn']), int(_ck['carryOverlap']['sales']),
            _ck['overlapNewN'], int(_ck['carryOverlapNew']['qtyIn']), int(_ck['carryOverlapNew']['sales']), _ck['fwOldN'] - _ck['overlapN'] - _ck['overlapNewN']))
        print('  대조(오차 %d장): 주간판매 최대차 %s/%s장 · 현재고 최대차 %s/%s장 · 경계 불일치 %s/%s · 이월 계산=종합시트 %s · SS 러닝이 신상품에도 있는 품번 %s' % (
            run_annual.TOL, int(_ck['weeklyMaxDiffAll']), int(_ck['weeklyMaxDiffNew']), int(_ck['stockMaxDiffAll']), int(_ck['stockMaxDiffNew']), _ck['boundaryFail'] or '없음',
            _ck['boundaryFailNew'] or '없음', _ck.get('carryMatchesSheet'), _ck['ssRunInNew'] or '없음'))
        _ob, _un, _cv = _ck.get('onlyBasis') or {}, _ck.get('unlisted') or [], _ck.get('nasCover') or {}
        print('  시즌 기준 구품번 추가 %d개(FW 구품번 %d + 러닝 원본 %d): 투입 %s장 · 판매 %s장 · 원가(VAT 미포함) %s원 · 재고 항등식 잔차 최대 %s장 · 채널표 대비 %s/%s개 ±50장 이내(합 %s vs %s, 차 %s) · 채널표 밖 %s · SS 러닝 %d개 차 %s · SS 러닝 원가 재평가 차 %s원' % (
            _ck['onlyN'], _ck['onlyFwN'], _ck['onlyExtraN'], format(int(_ob.get('qtyIn', 0)), ','), format(int(_ob.get('sales', 0)), ','), format(int(_ob.get('cost', 0)), ','),
            int(_ck.get('onlyResidMax') or 0), _ck.get('onlyChN', 0) - len(_ck.get('onlyChOut') or []), _ck.get('onlyChN', 0), format(int(_ck.get('onlyChBasisSum', 0)), ','), format(int(_ck.get('onlyChSum', 0)), ','),
            format(int(_ck.get('onlyChBasisSum', 0) - _ck.get('onlyChSum', 0)), ','), ['%s[%s](%d vs %d)' % (x['code'], x.get('src', ''), x['sales'], x['ch']) for x in (_ck.get('onlyChOut') or [])] or '없음',
            _ck['ssN'], format(int(_ck.get('ssChBackSum', 0) - _ck.get('ssChSum', 0)), ','), format(int(_ck.get('ssStockCostGap') or 0), ',')))
        _eb = _ck.get('onlyExtraBasis') or {}
        print('  러닝 원본 %s개 → SS 러닝 %s + FW 구품번 %s + 추가 %s · 미반영 %s · 자료 없음 %s · 추가분(러닝 원본 %d개): 투입 %s장 · 판매 %s장 · 원가(VAT 미포함) %s원 · 현재고 차(SS−FW) 최대 %s장 · 복종 불일치 %s · FW 신품번과 겹침 %s · 복종 미정 %s' % (
            _cv.get('n'), _cv.get('ss'), _cv.get('fwOld'), _cv.get('extra'), _cv.get('none') or '없음', [u['code'] for u in _un] or '없음', _ck['onlyExtraN'],
            format(int(_eb.get('qtyIn', 0)), ','), format(int(_eb.get('sales', 0)), ','), format(int(_eb.get('cost', 0)), ','), int(_ck.get('extraStockDiffMax') or 0),
            _ck.get('extraGrpMismatch') or '없음', _ck.get('extraInFwNew') or '없음', _ck.get('onlyItemUnknown') or '없음'))
        if (max(_ck['weeklyMaxDiffAll'], _ck['weeklyMaxDiffNew'], _ck['stockMaxDiffAll'], _ck['stockMaxDiffNew']) > run_annual.TOL or _ck['boundaryFail'] or _ck['boundaryFailNew']
                or _ck.get('carryMatchesSheet') is False or _ck['ssRunInNew']):
            print('  ⚠ 두 파일 대조가 오차 %d장을 넘거나 이월 계산이 종합 시트와 다릅니다 — 연간 러닝 숫자를 쓰기 전에 확인하세요' % run_annual.TOL)
except Exception as _e:
    print('[경고] 연간 러닝(시즌 기준) 자료를 만들지 못했습니다:', type(_e).__name__, _e)
# 연간 — 단일 원천(구글 시트 ERP 자동 조회) 2단계(2026-11-09 사용자): 26SS 신상·26FW 신상·러닝 구/신품번을 품번 하나 = 묶음 하나로 세어
# NAS 26SS 스타일맵(SS)·두 파일 대조(RUNY) 대신 쓴다. 탭(26년생판재(1.1~,ST)·시점재고(~25.12.31,ST))이 없으면 예전 방식 그대로.
ANN = {}
if GS:
    try:
        import annual_gs
        annual_gs.AMT_ADJ = {_c: (_d.get('tot', 0), _d.get('wk', 0)) for _c, _d in (globals().get('AMT_FIX_DIFF') or {}).items()}     # 26FW 집계표와 같은 실판매금액 보정
        _ss_gs, ANN = annual_gs.build(GS)
        SS = _ss_gs
        RUNY = {}
        json.dump({'ss': SS, 'ann': ANN}, open(os.path.join(HERE, 'annual_snapshot.json'), 'w', encoding='utf-8'), ensure_ascii=False)
    except SystemExit as _e:
        print('[경고] 연간 단일 원천을 만들지 못해 예전 방식(NAS 26SS + 두 파일 대조)으로 둡니다:', _e)
    except Exception as _e:
        print('[경고] 연간 단일 원천 계산 실패 — 예전 방식으로 둡니다:', type(_e).__name__, _e)
# 온·오프 탭 — 판매 카드의 채널 판매(허브 MARK 채널 자료)를 시즌(가을·겨울·러닝)×복종으로 합친다.
# 러닝은 신품번 판매만(구품번 이월 판매는 채널 자료가 없다). 판매 원가 = 스타일 원가(VAT 포함) × 판매량 — 채널에 따라 달라지지 않는 단가라 정확하다.
# 카드 본값이 전체 기준(메인 리오더 포함 · 러닝 이월재고 포함)으로 바뀐 뒤(2026-11-17)에도 집계표는 최초 기획 기준 그대로 두기로 해
# 여기와 원가 미입력 집계는 TTL0(최초기획 / 기획입고 · 러닝은 신품번) 값을 쓴다.
def _sum_ttl(c):
    return TTL0.get(c.get('priceStyle') or c['style']) or c.get('ttl') or {}


def _bok_of(it):
    it = str(it or '')
    return 'TOP' if it.startswith(('KNIT', 'INNER')) else ('OUTER' if it == 'OUTER' else 'BOTTOM' if it == 'BOTTOM' else 'ACC')


_chn = {}
for _c in data:
    _g = '러닝' if _c.get('line') == '러닝' else _c['season']
    _a = _chn.setdefault((_g, _bok_of(_c.get('item'))), dict(cards=0, chCards=0, miss=0, sales=0.0, wk=0.0, on=0, onW=0, off=0, offW=0, etc=0, etcW=0, cost=0.0, costOn=0.0, costOff=0.0, costEtc=0.0))
    _ttl = _sum_ttl(_c).get('total') or 0
    _u = _c.get('costV') or 0
    _a['cards'] += 1
    _a['sales'] += _ttl
    _a['wk'] += _sum_ttl(_c).get('w1') or 0                      # 스타일맵 주간판매량(최근 1주) — 채널 합과의 차이를 설명하는 데 쓴다
    _a['cost'] += _u * _ttl
    _v = _c.get('ch')
    if not _v and _ttl > 0:
        _a['miss'] += 1                                                    # 판매는 있는데 채널 자료가 없는 카드
    if _v:
        _t = _v['t']
        _a['chCards'] += 1
        for _k, _i in (('on', 0), ('onW', 1), ('off', 2), ('offW', 3), ('etc', 4), ('etcW', 5)):
            _a[_k] += _t[_i]
        _a['costOn'] += _u * _t[0]
        _a['costOff'] += _u * _t[2]
        _a['costEtc'] += _u * _t[4]
# 원가 미입력 — 입고(또는 판매)가 있는데 원천 원가가 비어 있는 스타일. 원가 총액·판매 원가가 그만큼 적게 나오므로 화면에 밝힌다.
_noc = {}
for _c in data:
    if _c.get('costV'):
        continue
    _g = '러닝' if _c.get('line') == '러닝' else _c['season']
    _x = _noc.setdefault(_g, dict(inN=0, inQty=0, saN=0, saQty=0, planN=0, planQty=0))
    _qi, _qs = int(_sum_ttl(_c).get('qtyIn') or 0), int(_sum_ttl(_c).get('total') or 0)
    _qp = int(_sum_ttl(_c).get('plan') or 0)
    if _qp > 0:
        _x['planN'] += 1
        _x['planQty'] += _qp
    if _qi > 0:
        _x['inN'] += 1
        _x['inQty'] += _qi
    if _qs > 0:
        _x['saN'] += 1
        _x['saQty'] += _qs
SUM['noCost'] = _noc
print('원가 미입력(입고 있음 / 기획만):', {k: ((v['inN'], v['inQty']), (v['planN'], v['planQty'])) for k, v in _noc.items()})
CHN = {'at': CH_AT, 'src': CH_SRC, 'end': DATA_END,
       'rows': [dict(g=_k[0], bok=_k[1], **{_x: (round(_y) if isinstance(_y, float) else _y) for _x, _y in _v.items()}) for _k, _v in sorted(_chn.items())]}
print('온·오프 탭: %d행 · 채널 판매 합 %d장 (카드 판매 %d장)' % (len(CHN['rows']), sum(r['on'] + r['off'] + r['etc'] for r in CHN['rows']), sum(r['sales'] for r in CHN['rows'])))
# 연간 집계표(정리안, 2026-11-10): 26SS/26FW × 신상/러닝 네 칸 · 시즌/화면 캡슐 · 온·오프(CHN)·전체 표(SUM/SS/ANN.fw) 포함 — 기존 v2 페이지를 대체할 예정
if ANN:
    try:
        import annual_simple
        annual_simple.build(GS, ANN, SS, SUM=SUM, CHN=CHN)
    except Exception as _e:
        print('[경고] 연간 집계표(정리안)를 만들지 못했습니다:', type(_e).__name__, _e)
render('summary_v2_template.html', OUT_SUM2,
       **{'/*__SUM__*/{}': json.dumps(SUM, ensure_ascii=False), '/*__SS__*/{}': json.dumps(SS, ensure_ascii=False), '/*__CHN__*/{}': json.dumps(CHN, ensure_ascii=False), '/*__RUNY__*/{}': json.dumps(RUNY, ensure_ascii=False), '/*__ANN__*/{}': json.dumps(ANN, ensure_ascii=False), '__DATAEND__': DATA_END})
if os.path.exists(OUT_CMP):
    os.remove(OUT_CMP)
    print('removed:', OUT_CMP)

# ---------------------------------------------------------------------------
# 허브 '26FW 시즌 판매 현황' 페이지에 이번 주 종합(2) 계산값을 한 주차로 넣는다 (구글 시트 모드에서만; 실패해도 빌드는 성공)
if GS:
    try:
        import season_status
        season_status.update(GS['jonghap'], GS['ref'], os.path.basename(SRC))
    except Exception as _e:
        print('[경고] 시즌 판매 현황 갱신 실패 — 다른 산출물은 정상:', _e)
