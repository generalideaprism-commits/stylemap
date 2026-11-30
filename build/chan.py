# -*- coding: utf-8 -*-
"""판매자료 카드 — 온라인/오프라인 판매 (MD 2026-10-19 "온,오프 판매도 볼 수 있어야 되겠다").

원천(2026-11-30 사용자 "2번으로"): 구글 시트 '대쉬보드PIP업데이트파일'의 MARK 탭 '스타일별 채널별 입고/판매/재고현황(금액)' 을
      erp-http 서비스 계정으로 **직접 읽는다**(읽기 전용). 전에는 KWAN PC 의 신상 리뷰 갱신(tools/review-build/refresh.py)이 같은 탭을 CSV 로 받아
      만든 chteam.json·markteam.json 만 읽어서, 다른 PC 에서 빌드하면 스냅샷(지난 기준일)에 멈췄다. 읽는 규칙은 refresh.py ④ 'MARK 파생' 과 같다:
      AE 열 JSON [[채널번호, {일간·일간금액·주간·누적·재고}], …] 에서 팀합계 번호 0 온라인 · 1 오프라인 · 2 글로벌 · 3 기타 만 쓰고,
      2행 머리글이 한 칸 밀린 판(2026-09-14)은 ledger.mark_layout 과 같은 방식으로 이름표를 되돌린다. 탭은 매일 다시 만들어져 gid 가 바뀌므로 이름으로 찾는다.
      기준일 = B열(문자열 날짜 또는 엑셀 일련번호) — MARK 는 11시께 전일(D-1) 분을 올린다.
      못 읽으면 종전대로 허브 data 폴더(chteam.json) → 지난 스냅샷 순.
      신상 판매 리뷰의 온라인/오프라인 버튼과 같은 MARK 팀 정의다 — 온라인 = 온라인팀(몰·자사몰·풀필먼트·벤더·반품 마이너스 포함),
      오프라인 = 오프라인팀(직영·백화점·아울렛·면세·한컬렉션), 기타 = 글로벌팀 + 기타팀. 스타일맵에는 채널별 판매 열이 없다.
러닝: 카드 키(신품번)에 구품번(oldCodes)의 채널 판매도 더한다(aliases) — 카드 누계가 이월 포함(2026-11-17)이라 합이 같은 범위가 되게.
스냅샷: 카드는 일요일 마감 스냅샷이라 MARK 기준일이 카드 마감일(W1 마지막 날)과 같아야 숫자가 맞는다.
        허브 값의 기준일이 다르면(예: 화요일 재빌드) 같은 날짜로 저장해 둔 build/chan_snapshot.json 을 우선 쓴다.
값: 컬러별 [온라인 누계, 온라인 전주, 오프라인 누계, 오프라인 전주, 기타 누계, 기타 전주] — 2주전은 원천이 없어 나누지 않는다.
"""
import datetime
import io
import json
import os
import re

TEAM = {0: '온라인', 1: '오프라인', 2: '글로벌', 3: '기타'}          # MARK 팀합계 채널번호 (114 창고는 안 씀)
CANON = ['일간', '일간금액', '주간', '누적', '재고']
_DATE_TEXT = re.compile(r'^\s*(20\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})(?!\d)')
_SERIAL = re.compile(r'^\s*(\d{5})(?:\.\d+)?\s*$')


def _parse_base_date(v):
    """MARK 기준일 칸 → 'YYYY-MM-DD'. 문자열 날짜와 엑셀 일련번호(46355 = 2026-11-29) 둘 다 (refresh.py/ledger.parse_base_date 와 같은 규칙)."""
    s = str(v if v is not None else '')
    m = _DATE_TEXT.match(s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None
    m = _SERIAL.match(s)
    if m and 40000 <= int(m.group(1)) < 60000:
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(m.group(1)))).isoformat()
    return None


def _mark_layout(h2, h3):
    """2행 팀 이름이 묶음 첫 칸이 아니면(한 칸 밀림, 2026-09-14) 값 이름표를 되돌리는 표 → (shift, relabel). ledger.mark_layout 과 같다."""
    r = next((i % 5 for i, x in enumerate(h2) if x), 0)
    shift = (5 - r) % 5
    if shift == 0:
        return 0, None
    first = list(h3[:5])
    if shift != 1 or sorted(first) != sorted(CANON):
        raise RuntimeError('MARK 머리글 배치를 모른다 (이름 칸 %d, 3행 앞 %s) — 값을 추측하지 않고 멈춘다' % (r, first))
    return shift, {first[p]: first[(p + shift) % 5] for p in range(5)}


def _from_sheet(want, log=print):
    """구글 시트 MARK 탭 → (style → 컬러 → 팀 → {일간·주간·누적·재고}, 기준일, 탭 이름). want = 읽을 품번 집합(나머지는 버린다)."""
    import gsource                                         # 같은 폴더 — erp-http 서비스 계정 클라이언트
    gsheet, S = gsource._client()
    title, tabs = S.meta()
    name = next((k for k in tabs if '스타일별' in k and '재고현황' in k), None)
    if not name:
        raise RuntimeError("'%s' 에 MARK 탭(이름에 '스타일별'·'재고현황')이 없음" % title)
    q = "'" + name.replace("'", "''") + "'"
    path = '/values:batchGet?valueRenderOption=UNFORMATTED_VALUE&' + '&'.join(
        'ranges=' + gsheet._enc('%s!%s:%s' % (q, c, c)) for c in ('B', 'N', 'P', 'AE'))   # 기준일 · 스타일 · 칼라 · 채널 JSON
    vr = S._req('GET', path).get('valueRanges', [])
    if len(vr) != 4:
        raise RuntimeError('MARK 탭 열 읽기 실패(%d/4)' % len(vr))
    B, N, P, AE = [[(r[0] if r else None) for r in v.get('values', [])] for v in vr]
    if len(AE) < 3 or str(N[1] if len(N) > 1 else '').strip() != '스타일' or str(P[1] if len(P) > 1 else '').strip() != '칼라':
        raise RuntimeError('MARK 탭 머리글이 다름(2행 N=%r P=%r) — 열 배치가 바뀌었는지 확인' % (N[1:2], P[1:2]))
    shift, relabel = _mark_layout(json.loads(AE[1] or '[]'), json.loads(AE[2] or '[]'))
    if shift:
        log('[참고] 온/오프: MARK 머리글이 %d칸 밀려 있어 이름표를 되돌려 읽음 %s' % (shift, relabel))
    at, data, n_rows = None, {}, 0
    for i in range(3, max(len(N), len(AE))):
        st = str(N[i] if i < len(N) and N[i] is not None else '').strip()
        if not st:
            continue
        if at is None and i < len(B):
            at = _parse_base_date(B[i])
        if st not in want:
            continue
        col = str(P[i] if i < len(P) and P[i] is not None else '').strip()
        js = AE[i] if i < len(AE) else None
        if not js or len(str(js)) <= 2:
            continue
        n_rows += 1
        for idx, vals in json.loads(js):
            if idx not in TEAM:
                continue
            if relabel:
                vals = {relabel.get(k, k): v for k, v in vals.items()}
            d = data.setdefault(st, {}).setdefault(col, {}).setdefault(TEAM[idx], {})
            for k in ('일간', '주간', '누적', '재고'):
                v = vals.get(k)
                if v is not None:
                    d[k] = d.get(k, 0) + v
    if not data:
        raise RuntimeError('MARK 탭에서 카드 품번의 채널 값을 하나도 못 읽음(행 %d)' % n_rows)
    log('온/오프: 구글 시트 MARK 탭 "%s" 기준일 %s · 카드 품번 %d개 · 사이즈 행 %d' % (name, at or '?', len(data), n_rows))
    return data, at or '', name


def _g(teams, name, field):
    v = (teams.get(name) or {}).get(field) or 0
    try:
        return int(round(float(str(v).replace(',', ''))))
    except (TypeError, ValueError, OverflowError):
        return 0


def _from_hub(hub_dir):
    ct = json.load(io.open(os.path.join(hub_dir, 'chteam.json'), encoding='utf-8'))
    at = (json.load(io.open(os.path.join(hub_dir, 'markteam.json'), encoding='utf-8')) or {}).get('_at') or ''
    return ct, at


def _vec(teams):
    return [_g(teams, '온라인', '누적'), _g(teams, '온라인', '주간'),
            _g(teams, '오프라인', '누적'), _g(teams, '오프라인', '주간'),
            _g(teams, '글로벌', '누적') + _g(teams, '기타', '누적'), _g(teams, '글로벌', '주간') + _g(teams, '기타', '주간')]


def load(build_dir, hub_dir, want_at, cards, log=print, aliases=None):
    """cards = {키(품번, 러닝은 신품번): [컬러코드…]}, aliases = {키: [같이 더할 품번(러닝 구품번)…]}.  반환 (채널 dict, MARK 기준일, 출처 문구)
       채널 dict: 키 → {'t':[6], 'c':{컬러:[6]}} — 카드 컬러만 합산해 카드 합계와 같은 범위로 만든다."""
    aliases = aliases or {}
    snap_p = os.path.join(build_dir, 'chan_snapshot.json')
    snap = None
    if os.path.exists(snap_p):
        try:
            snap = json.load(io.open(snap_p, encoding='utf-8'))
        except Exception:
            snap = None
    hub, src = None, '허브 MARK 채널 자료'
    want = set(cards) | {c for v in aliases.values() for c in v}
    try:                                                    # 1순위: 구글 시트 MARK 탭 직접 (2026-11-30)
        ct, at, _nm = _from_sheet(want, log)
        hub, src = (ct, at), '구글 시트 MARK 탭'
    except Exception as e:
        log('[경고] 온/오프: 구글 시트 MARK 탭을 못 읽음 — %s' % e)
        try:                                                # 2순위: 같은 PC 의 허브 리뷰 자료
            hub = _from_hub(hub_dir)
        except Exception as e2:
            log('[경고] 온/오프 판매 원천(chteam.json)을 못 읽음 — %s' % e2)
    if hub and hub[1] and hub[1] == want_at:
        pass                                                # 기준일이 카드 마감일과 같은 허브 값 — 가장 좋다
    elif snap and snap.get('at') and snap.get('at') == want_at:
        log('온/오프: 허브 값의 MARK 기준일(%s)이 카드 마감일(%s)과 달라 같은 날짜의 지난 스냅샷을 씁니다' % (hub[1] if hub else '-', want_at))
        return snap['data'], snap['at'], '지난 빌드 스냅샷 · MARK %s' % snap['at']
    if not hub:
        if snap:
            log('[경고] 온/오프: 허브 자료가 없어 지난 스냅샷(MARK %s)을 씁니다 — 카드 마감일과 다릅니다' % snap.get('at'))
            return snap['data'], snap['at'], '지난 빌드 스냅샷 · MARK %s' % snap['at']
        return {}, '', ''
    ct, at = hub
    out = {}
    for key, colors in cards.items():
        try:                                                # 카드 하나가 이상해도 나머지는 계속
            bys = [ct.get(k) for k in [key] + [a for a in aliases.get(key, []) if a != key] if ct.get(k)]   # 신품번 + 러닝 구품번
            if not bys:
                continue
            tot = [0] * 6
            cs = {}
            for code in colors:
                v = [0] * 6
                for by in bys:
                    v = [a + b for a, b in zip(v, _vec(by.get(code) or {}))]
                if any(v):
                    cs[code] = v
                    tot = [a + b for a, b in zip(tot, v)]
            if any(tot):
                out[key] = {'t': tot, 'c': cs}
        except Exception as e:
            log('[경고] 온/오프: %s 처리 실패 — %s' % (key, e))
    if at and out and (at == want_at or not (snap and snap.get('at') == want_at)):   # 카드 마감일과 같은 날짜 스냅샷이 없으면 허브 최신값이라도 남긴다 — 허브 폴더가 없는 PC 가 오래된 스냅샷(10/18)으로 채우던 문제(2026-11-24)
        tmp = snap_p + '.tmp'
        with io.open(tmp, 'w', encoding='utf-8') as f:
            json.dump({'at': at, 'data': out}, f, ensure_ascii=False, separators=(',', ':'))
        os.replace(tmp, snap_p)                             # 쓰다 끊겨도 기존 스냅샷이 남는다
    elif not out:
        log('[경고] 온/오프: 허브 자료에 이 카드들의 값이 없어 스냅샷을 덮지 않습니다')
    else:
        log('[경고] 온/오프: MARK 기준일(%s)이 카드 마감일(%s)과 다릅니다 — 화면에 날짜를 밝힙니다' % (at, want_at))
    return out, at, src
