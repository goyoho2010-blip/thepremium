"""고1·고2 누적 성적표 모듈 자체 점검.

실행: python3 test_g12_navi.py
- 변환표 값이 공개 자료 인쇄값과 일치하는지
- 보간·절대평가·판정 경계
- ReportLab PDF 생성과 주요 문구 포함 여부
학생 개인정보는 쓰지 않는다(가상 학생만 사용).
"""
import g12_navi as g


def check(label, got, want, tol=0.001):
    ok = (abs(got - want) <= tol) if isinstance(want, (int, float)) and isinstance(got, (int, float)) else got == want
    print(('OK  ' if ok else 'FAIL'), label, '→', got, '(기대', want, ')')
    assert ok, label


def main():
    # 1) 변환표 인쇄값 재현 (2026.11.11 대성 THE PREMIUM 결과분석자료)
    c = g.convert('고1', '국어', 87)
    check('고1 국어 87 표준점수', c['std'], 129)
    check('고1 국어 87 백분위', c['pct'], 93)
    check('고1 국어 87 등급', c['grade'], 2)

    c = g.convert('고1', '수학', 76)
    check('고1 수학 76 표준점수', c['std'], 131)
    check('고1 수학 76 백분위', c['pct'], 92)

    c = g.convert('고2', '국어', 100)
    check('고2 국어 100 표준점수', c['std'], 137)
    check('고2 국어 100 등급', c['grade'], 1)

    c = g.convert('고2', '수학', 64)
    check('고2 수학 64 표준점수', c['std'], 129)
    check('고2 수학 64 백분위', c['pct'], 91)

    # 2) 표에 없는 원점수는 인접 행 보간
    c = g.convert('고1', '수학', 98)
    check('고1 수학 98 보간 표준점수', c['std'], 151.0, 0.05)
    check('고1 수학 98 보간 백분위', c['pct'], 100.0, 0.05)
    assert c['note'], '보간 표시가 있어야 합니다.'

    # 3) 영어·한국사 절대평가
    c = g.convert('고1', '영어', 95)
    check('고1 영어 95 등급', c['grade'], 1)
    check('고1 영어 95 백분위', c['pct'], 88.0, 0.05)

    # 4) 전국 석차는 원점수가 높을수록 앞선다
    hi = g.convert('고1', '국어', 90)['rank']
    lo = g.convert('고1', '국어', 60)['rank']
    assert hi < lo, (hi, lo)
    print('OK   석차 단조성', hi, '<', lo)

    # 5) 판정 경계 (안정 +3.0 / 적정 +0.7)
    check('경계 +3.0', g.band_of(3.0), '안정')
    check('경계 +2.9', g.band_of(2.9), '적정')
    check('경계 +0.7', g.band_of(0.7), '적정')
    check('경계 0.0', g.band_of(0.0), '상향')

    # 6) 합산·매칭
    st = g.demo_students()[0]
    comb = g.combine(st)
    check('가상 학생 국·수 표점 합', comb['std_sum'], 328.0, 0.01)
    check('가상 학생 백분위 평균', comb['pct_avg'], 94.3, 0.01)
    m = g.match_universities(st, '전체')
    assert m['rows'], '매칭 결과가 있어야 합니다.'
    assert sum(m['counts'].values()) == len(m['rows'])
    print('OK   매칭', m['counts'], m['rows'][0]['university'], m['rows'][0]['major'])

    # 7) PDF
    pdf = g.render_pdf(st, m)
    assert pdf[:4] == b'%PDF' and len(pdf) > 20000, (pdf[:4], len(pdf))
    text = g.pdf_text_check(pdf)
    for word in ['영역별 성적', '지원 가능 대학', '가상학생A', '상담 메모']:
        assert word in text, word
    print('OK   PDF', len(pdf), 'bytes')
    print('\n모든 점검 통과')


if __name__ == '__main__':
    main()
