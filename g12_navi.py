"""고1·고2 11월 대성 THE PREMIUM — 누적 성적표 · 대학 매칭 · A4 PDF.

이 모듈은 공개 참고자료만 읽습니다.
- reference/g1_cumulative.json · g2_cumulative.json : 대성 결과분석자료의 공개 통계
  (응시인원, 원점수→표준점수/백분위/등급 변환표, 등급컷 누적인원, 영어·한국사 절대평가 급간)
- reference/univ_benchmarks_2027.json : 2027 지원참고표 + 2개년 배치표의 대학·모집단위 백분위 기준

학생 성적은 앱 화면에서 업로드한 엑셀(또는 세션 입력)로만 메모리에 두며, 서버 파일·저장소에
남기지 않습니다. 모든 전국 석차·지원 가능 대학은 상담용 추정치입니다.

축 정리
- 표준점수·백분위·등급: 각 학년 변환표의 인쇄값. 표에 없는 원점수는 인접 행 선형보간(근사 표시).
- 전국 추정 석차: 등급컷 표의 (표준점수, 누적인원)을 선형보간. 표 아래는 백분위로 환산.
- 상위 누적%: 석차 ÷ 영역 응시인원 × 100.
- 대학 매칭: 학생 국·수·탐 백분위 평균 vs 모집단위 기준 백분위(컷 300점 합 ÷ 3).
  판정 경계는 `내 위치 NAVI`와 동일(안정 +3.0p, 적정 +0.7p, 그 아래 상향).
"""
from __future__ import annotations

import base64
import io
import json
import math
import re
from pathlib import Path

from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
REF_DIR = ROOT / 'reference'
GRADES = ('고1', '고2')
SUBJECTS = ('국어', '수학', '영어', '한국사', '통합사회', '통합과학')
CORE = ('국어', '수학')
EXAM_NAME = '2026학년도 11월 대성 THE PREMIUM 모의고사'
# 판정 경계(백분위 평균 포인트) — 내 위치 NAVI(navi_engine.JUDGE_BANDS)와 동일
BAND_STABLE = 3.0
BAND_FAIR = 0.7
BAND_LABEL = {'안정': '안정', '적정': '적정', '상향': '상향'}

_cum_cache: dict[str, dict] = {}
_bench_cache: dict | None = None


# ---------------------------------------------------------------------------
# 공개 참고자료
# ---------------------------------------------------------------------------
def cumulative(grade: str) -> dict:
    """학년별 공개 누적 통계(변환표·등급컷·절대평가)를 읽는다."""
    if grade not in GRADES:
        raise ValueError(f'지원하지 않는 학년: {grade}')
    if grade not in _cum_cache:
        path = REF_DIR / f'{"g1" if grade == "고1" else "g2"}_cumulative.json'
        _cum_cache[grade] = json.loads(path.read_text(encoding='utf-8'))
    return _cum_cache[grade]


def participants(grade: str, subject: str) -> int:
    p = cumulative(grade)['participants']
    return int(p.get(subject) or p.get('전체') or 0)


def _f(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return None if math.isnan(v) else v


def _table(grade: str, subject: str) -> list[dict]:
    rows = cumulative(grade).get('score_conversion', {}).get(subject) or []
    good = []
    for r in rows:
        raw = _f(r.get('원점수'))
        if raw is None:
            continue
        good.append({'raw': raw, 'std': _f(r.get('표준점수')), 'pct': _f(r.get('백분위')),
                     'grade': _f(r.get('등급')), 'expected': _f(r.get('예상등급'))})
    good.sort(key=lambda x: x['raw'], reverse=True)
    return good


def _rank_from_std(grade: str, subject: str, std: float | None, pct: float | None) -> tuple[float | None, float | None]:
    """(표준점수, 누적인원) 보간으로 전국 추정 석차·상위%를 구한다."""
    n = participants(grade, subject)
    if not n:
        return None, None
    cut = (cumulative(grade).get('grade_cutoff', {}).get(subject) or {}).get('actual') or {}
    pts = []
    for key, val in cut.items():
        if not isinstance(val, dict):
            continue
        s, c = _f(val.get('표준점수')), _f(val.get('누적인원'))
        if s is not None and c is not None:
            pts.append((s, c))
    pts.sort(reverse=True)
    rank = None
    if std is not None and pts:
        if std >= pts[0][0]:
            rank = max(1.0, pts[0][1] / 2)
        elif std <= pts[-1][0]:
            if pct is not None:
                rank = n * (100 - pct) / 100
            else:
                rank = float(n)
        else:
            for (s1, c1), (s2, c2) in zip(pts, pts[1:]):
                if s2 <= std <= s1:
                    if s1 == s2:
                        rank = c1
                    else:
                        rank = c2 + (std - s2) * (c1 - c2) / (s1 - s2)
                    break
    if rank is None:
        if pct is None:
            return None, None
        rank = n * (100 - pct) / 100
    rank = max(1.0, min(float(n), rank))
    return rank, round(rank / n * 100, 1)


def _absolute_band(grade: str, subject: str, raw: float) -> dict | None:
    """영어·한국사 절대평가: 원점수 → 급간(등급)·석차·백분위."""
    table = cumulative(grade).get('absolute_grade', {}).get(subject) or {}
    n = participants(grade, subject)
    for key in ('1등급', '2등급', '3등급', '4등급', '5등급', '6등급', '7등급', '8등급', '9등급'):
        band = table.get(key)
        if not isinstance(band, dict):
            continue
        span = str(band.get('원점수', ''))
        lo = hi = None
        m = re.match(r'\s*(\d+)\s*이상', span)
        if m:
            lo = float(m.group(1))
            hi = 999.0
        m = re.match(r'\s*(\d+)\s*이하', span)
        if m:
            hi = float(m.group(1))
            lo = -1.0
        m = re.match(r'\s*(\d+)\s*[~-]\s*(\d+)', span)
        if m:
            hi, lo = float(m.group(1)), float(m.group(2))
        if lo is None or hi is None:
            continue
        if lo <= raw <= hi:
            count = _f(band.get('급간인원')) or 0
            cum = _f(band.get('누적인원')) or 0
            rate = _f(band.get('급간비율%')) or 0
            cum_rate = _f(band.get('누적비율%')) or 0
            rank = max(1.0, cum - count / 2) if cum else None
            pct = round(100 - (cum_rate - rate / 2), 1) if cum_rate else None
            return {'grade': int(key[0]), 'rank': rank, 'pct': pct,
                    'top_pct': round(rank / n * 100, 1) if rank and n else None,
                    'band': span, 'note': ''}
    return None


def convert(grade: str, subject: str, raw) -> dict | None:
    """원점수 → {표준점수, 백분위, 등급, 전국 석차, 상위%}. 변환표 범위 밖·보간은 note 로 남긴다."""
    raw = _f(raw)
    if raw is None:
        return None
    if subject not in SUBJECTS:
        return None
    base = {'subject': subject, 'raw': raw, 'std': None, 'pct': None, 'grade': None,
            'rank': None, 'top_pct': None, 'participants': participants(grade, subject),
            'note': '', 'expected': None}
    if subject in ('영어', '한국사'):
        band = _absolute_band(grade, subject, raw)
        if not band:
            return base
        base.update({'pct': band['pct'], 'grade': band['grade'], 'rank': band['rank'],
                     'top_pct': band['top_pct'], 'note': '절대평가 ' + band['band']})
        return base
    good = _table(grade, subject)
    if not good:
        return base
    values = [r for r in good if r['pct'] is not None]
    if not values:
        return base
    exact = next((r for r in values if r['raw'] == raw), None)
    if exact:
        row, note = exact, ''
    else:
        top, bottom = values[0], values[-1]
        if raw >= top['raw']:
            row, note = top, '변환표 최고 구간 근사'
        elif raw <= bottom['raw']:
            row, note = bottom, '변환표 최저 구간 근사'
        else:
            upper = min((r for r in values if r['raw'] >= raw), key=lambda r: r['raw'])
            lower = max((r for r in values if r['raw'] <= raw), key=lambda r: r['raw'])
            span = upper['raw'] - lower['raw']
            w = 0.0 if span == 0 else (raw - lower['raw']) / span
            row = {
                'raw': raw,
                'std': None if (lower['std'] is None or upper['std'] is None)
                else round(lower['std'] + (upper['std'] - lower['std']) * w, 1),
                'pct': None if (lower['pct'] is None or upper['pct'] is None)
                else lower['pct'] + (upper['pct'] - lower['pct']) * w,
                'grade': lower['grade'] if w < 0.5 else upper['grade'],
                'expected': lower['expected'] if w < 0.5 else upper['expected'],
            }
            note = '인접 원점수 보간'
    pct = None if row['pct'] is None else round(float(row['pct']), 1)
    grade_no = int(row['grade']) if row.get('grade') is not None else None
    rank, top_pct = _rank_from_std(grade, subject, row.get('std'), pct)
    base.update({'std': None if row.get('std') is None else round(float(row['std']), 1),
                 'pct': pct, 'grade': grade_no, 'rank': None if rank is None else round(rank),
                 'top_pct': top_pct, 'note': note,
                 'expected': None if row.get('expected') is None else int(row['expected'])})
    return base


# ---------------------------------------------------------------------------
# 학생 성적표 계산
# ---------------------------------------------------------------------------
def report_rows(student: dict) -> list[dict]:
    grade = student.get('grade') or '고1'
    rows = []
    for subject in SUBJECTS:
        raw = (student.get('raw') or {}).get(subject)
        if raw is None:
            continue
        c = convert(grade, subject, raw)
        if not c:
            continue
        c['local_rank'] = (student.get('local_rank') or {}).get(subject)
        rows.append(c)
    order = {s: i for i, s in enumerate(SUBJECTS)}
    rows.sort(key=lambda r: order.get(r['subject'], 99))
    return rows


def _normal_top_pct(mean: float, upper30: float, score: float) -> float | None:
    """공개된 (전체평균, 상위30%평균)으로 표준편차를 추정해 상위 누적%를 구한다."""
    if None in (mean, upper30, score) or upper30 <= mean:
        return None
    sd = (upper30 - mean) / 0.5244005127080409  # z(0.30) = 0.5244
    if sd <= 0:
        return None
    z = (score - mean) / sd
    return round(100 * 0.5 * math.erfc(z / math.sqrt(2)), 1)


def combine(student: dict) -> dict:
    """국·수(+탐) 합산 표점·백분위 평균·전국 상위%."""
    rows = {r['subject']: r for r in report_rows(student)}
    grade = student.get('grade') or '고1'
    used = [s for s in ('국어', '수학', '통합사회', '통합과학') if s in rows and rows[s].get('pct') is not None]
    pcts = [rows[s]['pct'] for s in used]
    stds = [rows[s]['std'] for s in ('국어', '수학') if s in rows and rows[s].get('std') is not None]
    has_inq = any(s.startswith('통합') for s in used)
    if has_inq:
        stds += [rows[s]['std'] for s in ('통합사회', '통합과학') if s in rows and rows[s].get('std') is not None]
    std_sum = round(sum(stds), 1) if stds else None
    pct_avg = round(sum(pcts) / len(pcts), 1) if pcts else None
    avg_table = cumulative(grade).get('average', {}).get('표준점수', [])
    label = '국+수+탐' if has_inq else '국+수'
    stat = next((r for r in avg_table if r.get('구분') == label), None)
    # 합산 상위%는 영역별 전국 상위%의 평균(표준점수 합 분포는 공개 평균·표준편차만으로
    #   재현하기 어려워 영역별 누적 위치를 그대로 평균한다).
    tops = [rows[s]['top_pct'] for s in used if rows[s].get('top_pct') is not None]
    top_pct = round(sum(tops) / len(tops), 1) if tops else None
    return {'grade': grade, 'subjects_used': used, 'std_sum': std_sum, 'pct_avg': pct_avg,
            'top_pct': top_pct, 'axis': label, 'has_inq': has_inq,
            'stat': stat or {}}


def match_pct(student: dict, field: str = '전체') -> dict:
    """대학 매칭용 백분위 평균. 국·수·탐 중 있는 과목의 평균.

    탐구(통합사회·통합과학)가 아직 없으면 국·수 평균으로 대체하고 그 사실을 note 로 남긴다.
    """
    rows = {r['subject']: r for r in report_rows(student)}
    if field == '인문':
        order = ['통합사회', '통합과학']
    elif field == '자연':
        order = ['통합과학', '통합사회']
    else:
        order = ['통합사회', '통합과학']
    inq = [s for s in order if s in rows and rows[s].get('pct') is not None]
    if field == '전체' and len(inq) == 2:
        inq_used = inq
    else:
        inq_used = inq[:1]
    used = [s for s in ('국어', '수학') if s in rows and rows[s].get('pct') is not None]
    notes = []
    if inq_used:
        used.extend(inq_used)
    else:
        notes.append('탐구 미응시 → 국·수 평균으로 대체')
    if len([s for s in used if s in ('국어', '수학')]) < 2:
        notes.append('국어·수학 중 일부만 반영')
    note = ' · '.join(notes)
    pcts = [rows[s]['pct'] for s in used]
    if not pcts:
        return {'pct': None, 'pct_raw': None, 'used': used, 'note': '국어·수학 성적 없음'}
    raw = sum(pcts) / len(pcts)
    return {'pct': round(raw, 1), 'pct_raw': raw, 'used': used, 'note': note}


def load_bench() -> dict:
    global _bench_cache
    if _bench_cache is None:
        _bench_cache = json.loads((REF_DIR / 'univ_benchmarks_2027.json').read_text(encoding='utf-8'))
    return _bench_cache


def band_of(gap: float) -> str:
    if gap >= BAND_STABLE:
        return '안정'
    if gap >= BAND_FAIR:
        return '적정'
    return '상향'


def universities() -> list[str]:
    return list(load_bench().get('universities') or [])


def match_universities(student: dict, field: str = '전체', university: str = '전체',
                       limit: int | None = None) -> dict:
    """백분위 기준 지원 가능 대학·모집단위. 가까운 컷 순으로 돌려준다."""
    bench = load_bench()
    uni_list, region_list, field_list = bench['universities'], bench['regions'], bench['fields']
    mp = match_pct(student, field)
    base, base_raw, used, note = mp['pct'], mp['pct_raw'], mp['used'], mp['note']
    out = []
    if base is not None:
        for row in bench['rows']:
            uni_idx, region_idx, field_idx, major, pct_avg, std_sum, score_type, hist_pct, reflect = row
            if field != '전체' and field_list[field_idx] not in (field, '공통'):
                continue
            uni = uni_list[uni_idx]
            if university != '전체' and uni != university:
                continue
            raw_gap = base_raw - pct_avg
            gap = round(raw_gap, 1)
            out.append({'band': band_of(raw_gap), 'university': uni, 'major': major,
                        'field': field_list[field_idx], 'region': region_list[region_idx],
                        'cut_pct': pct_avg, 'my_pct': base, 'gap': gap,
                        'std_sum': std_sum, 'score_type': score_type,
                        'hist_pct': hist_pct, 'reflect': reflect})
    out.sort(key=lambda r: abs(r['gap']))
    if limit:
        out = out[:limit]
    counts = {b: sum(1 for r in out if r['band'] == b) for b in ('안정', '적정', '상향')}
    return {'rows': out, 'base_pct': base, 'subjects_used': used, 'note': note,
            'counts': counts, 'field': field}


def pick_for_pdf(matches: list[dict], per_band: int = 4) -> list[dict]:
    """PDF에는 구간별로 컷에 가까운 곳부터, 같은 대학이 겹치지 않게 per_band 개씩 담는다."""
    picked = []
    for band in ('안정', '적정', '상향'):
        rows = [r for r in matches if r['band'] == band]
        chunk, seen = [], set()
        for r in rows:
            if r['university'] in seen:
                continue
            chunk.append(r)
            seen.add(r['university'])
            if len(chunk) >= per_band:
                break
        if len(chunk) < per_band:
            for r in rows:
                if r in chunk:
                    continue
                chunk.append(r)
                if len(chunk) >= per_band:
                    break
        picked.extend(chunk)
    return picked


# ---------------------------------------------------------------------------
# 성적처리 결과 엑셀 읽기 (thepremium 형식 · 메모리에서만)
# ---------------------------------------------------------------------------
def parse_result_workbook(content: bytes) -> tuple[list[dict], list[str]]:
    """`고1 성적표`·`고1 수학 성적표`·`고2 …` 시트를 읽어 학생별 원점수를 모은다."""
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(content), data_only=True, read_only=True)
    students: dict[tuple, dict] = {}
    notes: list[str] = []
    for ws in wb.worksheets:
        title = ws.title or ''
        m = re.search(r'고\s*([12])', title)
        if not m or '성적표' not in title:
            continue
        grade = '고' + m.group(1)
        subject = '수학' if '수학' in title else '국어'
        rows = list(ws.iter_rows(values_only=True))
        header, idx = None, {}
        for i, row in enumerate(rows[:12]):
            cells = [str(c).strip() if c is not None else '' for c in row]
            if '성명' in cells and '원점수' in cells:
                header = i
                idx = {c: j for j, c in enumerate(cells)}
                break
        if header is None:
            notes.append(f'「{title}」 시트에서 성적표 머리글을 찾지 못했습니다.')
            continue
        for row in rows[header + 1:]:
            def cell(col):
                j = idx.get(col)
                return row[j] if j is not None and j < len(row) else None
            name = cell('성명')
            raw = _f(cell('원점수'))
            if not name or raw is None:
                continue
            no = cell('수험번호')
            if isinstance(no, (int, float)):
                no = str(int(no))
            no = str(no or '').strip()
            key = (grade, no or str(name))
            st = students.setdefault(key, {'grade': grade, 'exam_no': no, 'name': str(name).strip(),
                                           'raw': {}, 'local_rank': {}})
            st['raw'][subject] = raw
            rk = cell('석차')
            if isinstance(rk, (int, float)):
                st['local_rank'][subject] = int(rk)
        notes.append(f'「{title}」 {sum(1 for k in students if k[0] == grade)}명 누적 · {subject} 반영')
    merged = list(students.values())
    merged.sort(key=lambda s: (s['grade'], s.get('exam_no') or '', s.get('name') or ''))
    if not merged:
        notes.append('고1·고2 성적표 시트를 찾지 못했습니다. 「고1 성적표」·「고2 성적표」 시트가 있는 엑셀을 올려 주십시오.')
    return merged, notes


def demo_students() -> list[dict]:
    """화면 확인용 가상 학생(실제 인물 아님)."""
    return [
        {'grade': '고1', 'exam_no': '900001', 'name': '가상학생A',
         'raw': {'국어': 88, '수학': 74, '통합사회': 38}, 'local_rank': {'국어': 1, '수학': 2}},
        {'grade': '고1', 'exam_no': '900002', 'name': '가상학생B',
         'raw': {'국어': 62, '수학': 45}, 'local_rank': {'국어': 8, '수학': 9}},
        {'grade': '고2', 'exam_no': '900003', 'name': '가상학생C',
         'raw': {'국어': 71, '수학': 58, '통합과학': 27}, 'local_rank': {'국어': 3, '수학': 4}},
    ]


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
def _ensure_font() -> str:
    candidates = [
        Path('C:/Windows/Fonts/malgun.ttf'),
        Path('/usr/share/fonts/truetype/nanum/NanumGothic.ttf'),
        Path('/usr/share/fonts/truetype/nanum/NanumBarunGothic.ttf'),
        Path('/tmp/thepremium-font-cache/NanumGothic-Regular.ttf'),
    ]
    for p in candidates:
        if p.is_file() and p.stat().st_size > 100_000:
            try:
                pdfmetrics.registerFont(TTFont('G12Korean', str(p)))
                return 'G12Korean'
            except Exception:
                continue
    cache = candidates[-1]
    cache.parent.mkdir(parents=True, exist_ok=True)
    if not cache.is_file() or cache.stat().st_size < 100_000:
        import urllib.request
        url = 'https://raw.githubusercontent.com/google/fonts/main/ofl/nanumgothic/NanumGothic-Regular.ttf'
        with urllib.request.urlopen(url, timeout=25) as resp:
            data = resp.read(6_000_000)
        if len(data) < 100_000:
            raise RuntimeError('한글 PDF 글꼴을 준비하지 못했습니다.')
        cache.write_bytes(data)
    pdfmetrics.registerFont(TTFont('G12Korean', str(cache)))
    return 'G12Korean'


INK = HexColor('#1F2D3D')
MUTED = HexColor('#5B6B7B')
ACCENT = HexColor('#166C90')
LINE = HexColor('#D5DFE5')
SOFT = HexColor('#EDF3F8')
BANDS = {'안정': HexColor('#166534'), '적정': HexColor('#1D4ED8'), '상향': HexColor('#B45309')}


def _fit(text, width, font, size):
    text = str(text or '')
    if pdfmetrics.stringWidth(text, font, size) <= width:
        return text
    while text and pdfmetrics.stringWidth(text + '…', font, size) > width:
        text = text[:-1]
    return text + '…'


def render_pdf(student: dict, matches: dict | None = None, logo: str | None = None,
               title: str = '대성THE프리미엄 모의고사 성적표', font: str | None = None) -> bytes:
    """학생 1명 A4 성적표(1쪽) — 누적 성적 + 기준 지원 가능 대학·학과."""
    font = font or _ensure_font()
    grade = student.get('grade') or '고1'
    rows = report_rows(student)
    comb = combine(student)
    if matches is None:
        matches = match_universities(student, '전체')
    picked = pick_for_pdf(matches.get('rows', []), per_band=4)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(595.28, 841.89))
    c.setTitle(f"{student.get('name', '')} {grade} 11월 THE PREMIUM 성적표")

    def text(x, y, s, size=9, color=INK, align='left'):
        c.setFont(font, size)
        c.setFillColor(color)
        if align == 'right':
            c.drawRightString(x, y, str(s))
        elif align == 'center':
            c.drawCentredString(x, y, str(s))
        else:
            c.drawString(x, y, str(s))

    def hline(y, x1=36, x2=559, color=LINE):
        c.setStrokeColor(color)
        c.setLineWidth(0.6)
        c.line(x1, y, x2, y)

    # 머리글
    if logo:
        try:
            img = ImageReader(io.BytesIO(base64.b64decode(logo)))
            c.drawImage(img, 38, 786, width=130, height=26, preserveAspectRatio=True,
                        anchor='c', mask='auto')
        except Exception:
            text(38, 795, '횡성인재육성관', 9)
    else:
        text(38, 795, '횡성인재육성관', 9)
    text(559, 800, EXAM_NAME.replace('2026학년도 ', '2026 '), 8, MUTED, 'right')
    text(559, 789, '성적 산출 2026.12.08', 8, MUTED, 'right')
    hline(780)
    text(297.64, 752, title, 17, INK, 'center')
    text(297.64, 736, f'{grade} · 전국 응시자 누적자료 기준 (비공식 추정)', 9, MUTED, 'center')
    text(40, 712, f"성명  {student.get('name', '')}", 11)
    text(250, 712, f"수험번호  {student.get('exam_no') or '-'}", 9)
    text(430, 712, f"학년  {grade}", 9)
    hline(703)

    # 1. 영역별 성적
    text(40, 686, '1) 영역별 성적 — 전국 누적자료 기준', 11, INK)
    cols = [40, 106, 170, 232, 292, 356, 438]
    heads = ['영역', '원점수', '표준점수', '백분위', '등급', '학원 석차', '전국 추정 석차', '상위 누적%']
    for x, h in zip(cols + [559], heads):
        if h == '상위 누적%':
            text(559, 668, h, 8, MUTED, 'right')
        else:
            text(x, 668, h, 8, MUTED)
    hline(661)
    y = 643
    for r in rows:
        text(cols[0], y, r['subject'], 9)
        text(cols[1], y, f"{r['raw']:g}", 9)
        text(cols[2], y, '-' if r['std'] is None else f"{r['std']:g}", 9)
        text(cols[3], y, '-' if r['pct'] is None else f"{r['pct']:g}", 9)
        text(cols[4], y, '-' if r['grade'] is None else f"{r['grade']}등급", 9)
        text(cols[5], y, '-' if not r.get('local_rank') else f"{r['local_rank']}위", 9, MUTED)
        text(cols[6], y, '-' if r['rank'] is None else f"{int(r['rank']):,}위", 9)
        text(559, y, '-' if r['top_pct'] is None else f"상위 {r['top_pct']:.1f}%", 9, INK, 'right')
        y -= 20
        hline(y + 6)
    if not rows:
        text(40, 640, '업로드된 원점수가 없습니다.', 9, MUTED)
    approx = [f"{r['subject']} {r['note']}" for r in rows if r.get('note')]
    if approx:
        y -= 4
        text(40, y, '근사: ' + ' / '.join(approx), 7, MUTED)
        y -= 8

    # 2. 합산
    y -= 12
    c.setFillColor(SOFT)
    c.rect(36, y - 40, 523, 46, fill=1, stroke=0)
    text(48, y - 4, f"국·수 합산 표준점수  {comb['std_sum'] if comb['std_sum'] is not None else '-'}", 10)
    text(48, y - 22, f"반영 과목 백분위 평균  {comb['pct_avg'] if comb['pct_avg'] is not None else '-'}"
                     f" ({'·'.join(comb['subjects_used']) or '없음'})", 10)
    top_txt = (f"전국 추정 상위  {comb['top_pct']}%" if comb['top_pct'] is not None else '전국 추정 상위  -')
    text(430, y - 12, top_txt, 11, ACCENT)
    y -= 62

    # 3. 대학·학과
    text(40, y, '2) 기준 지원 가능 대학·학과 (2027 지원참고표 · 백분위 기준)', 11, INK)
    y -= 17
    text(40, y, f"내 백분위 평균 {matches.get('base_pct') if matches.get('base_pct') is not None else '-'}"
               f" · 계열 {matches.get('field', '전체')}"
               f"{' · ' + matches['note'] if matches.get('note') else ''}"
               f" · 판정: 컷보다 +{BAND_STABLE:g}p 이상 안정, +{BAND_FAIR:g}p 이상 적정, 그 아래 상향", 7.5, MUTED)
    y -= 14
    heads = ['판정', '대학', '모집단위', '계열', '컷', '내 백분위', '차이']
    xs = [40, 84, 190, 392, 440, 482, 520]
    for x, h in zip(xs, heads):
        text(x, y, h, 7.5, MUTED)
    y -= 8
    hline(y)
    y -= 14
    last_band = None
    for m in picked:
        if m['band'] != last_band:
            if last_band is not None:
                y -= 5
            last_band = m['band']
        text(xs[0], y, m['band'], 8.5, BANDS.get(m['band'], INK))
        text(xs[1], y, _fit(m['university'], 100, font, 8.5), 8.5)
        text(xs[2], y, _fit(m['major'], 196, font, 8.5), 8.5)
        text(xs[3], y, m['field'], 7.5, MUTED)
        text(xs[4], y, f"{m['cut_pct']:g}", 8.5)
        text(xs[5], y, f"{m['my_pct']:g}", 8.5)
        text(xs[6], y, f"{m['gap']:+.1f}", 8.5, BANDS.get(m['band'], INK))
        y -= 16
        if y < 120:
            break
    if not picked:
        text(40, y, '매칭할 성적이 없습니다.', 8.5, MUTED)
    else:
        counts = matches.get('counts') or {}
        y -= 4
        text(40, y, f"전체 모집단위 판정 분포 — 안정 {counts.get('안정', 0):,} · "
                    f"적정 {counts.get('적정', 0):,} · 상향 {counts.get('상향', 0):,}", 7.5, MUTED)
        if y - 34 > 110:
            y -= 34
            text(40, y, '3) 상담 메모', 10, INK)
            for i in range(3):
                yy = y - 22 - i * 22
                if yy < 104:
                    break
                hline(yy, 40, 559)

    # 꼬리말
    hline(96, 36, 559)
    text(38, 82, '※ 표준점수·백분위·등급은 대성학력개발연구소 결과분석자료의 공개 변환표 값이며, 표에 없는 원점수는 인접 값 보간입니다.', 6.8, MUTED)
    text(38, 72, '※ 전국 추정 석차는 등급컷 누적인원 보간, 상위 누적%는 영역 응시인원 대비 비율입니다.', 6.8, MUTED)
    text(38, 62, '※ 지원 가능 대학·학과는 2027 지원참고표의 백분위 컷과 비교한 상담용 참고치로, 합격을 보장하지 않습니다.', 6.8, MUTED)
    text(38, 52, '※ 탐구 미응시 시 국·수 평균으로 대체했습니다. 개인 성적은 서버·저장소에 저장하지 않습니다.', 6.8, MUTED)
    text(559, 40, '천명의선택입시연구소 · 횡성인재육성관', 7, MUTED, 'right')
    c.showPage()
    c.save()
    return buf.getvalue()


def pdf_text_check(pdf_bytes: bytes) -> str:
    """생성 PDF의 텍스트(스모크 테스트·검증용)."""
    import fitz
    doc = fitz.open(stream=pdf_bytes, filetype='pdf')
    return '\n'.join(page.get_text() for page in doc)
