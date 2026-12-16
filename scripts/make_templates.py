"""아이기스랩 1팀 표준 캠페인 템플릿 (광고주용 / 내부용) 생성"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
N = 300  # 데이터 행 수 (수식·드롭다운 적용 범위)

HDR = PatternFill('solid', fgColor='1F2937')
OPT = PatternFill('solid', fgColor='9CA3AF')
CALC = PatternFill('solid', fgColor='2563EB')
SEC = PatternFill('solid', fgColor='F3F4F6')
WHITE = Font(color='FFFFFF', bold=True)
BOLD = Font(bold=True)
GREY = Font(color='6B7280', size=9)
WRAP = Alignment(wrap_text=True, vertical='center')
thin = Side(style='thin', color='E5E7EB')

STAGES = ['0. 계약', '1. 섭외·가이드라인', '2. 배송', '3. 제작·검수', '4. 업로드',
          '5. 종료', '6. 결과보고', '7. 정산']
TYPES = ['A. 리뷰·시딩형', 'B. 챌린지형', 'C. 틱톡샵 어필리에이트형']


def dv_list(ws, items, rng, allow_blank=True):
    dv = DataValidation(type='list', formula1='"' + ','.join(items) + '"', allow_blank=allow_blank,
                        showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add(rng)


def header(ws, cols, widths=None):
    """cols: list of (name, kind, note). kind: None | 'opt' | 'calc' | 'bool' | 'date' | 'num' | 'usd' | 'pct'"""
    for i, (name, kind, note) in enumerate(cols, 1):
        c = ws.cell(row=1, column=i, value=name)
        c.font = WHITE
        c.fill = OPT if kind == 'opt' else CALC if kind == 'calc' else HDR
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        if note:
            c.comment = Comment(note, 'AEGIS 표준')
        ws.column_dimensions[L(i)].width = (widths or {}).get(name, max(10, min(28, len(name) * 2 + 4)))
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{L(len(cols))}1'


def fmt_cols(ws, cols):
    for i, (name, kind, _) in enumerate(cols, 1):
        col = L(i)
        f = {'date': 'yyyy-mm-dd', 'num': '#,##0', 'usd': '#,##0.00', 'pct': '0.0%'}.get(kind)
        if f:
            for r in range(2, N + 2):
                ws[f'{col}{r}'].number_format = f
        if kind == 'bool':
            dv_list(ws, ['TRUE', 'FALSE'], f'{col}2:{col}{N + 1}')


def col_of(cols, name):
    return L([c[0] for c in cols].index(name) + 1)


def kv_sheet(ws, rows, title_note):
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 58
    ws['A1'], ws['B1'], ws['C1'] = '항목', '값', '설명'
    for c in ('A1', 'B1', 'C1'):
        ws[c].font, ws[c].fill = WHITE, HDR
    ws.freeze_panes = 'A2'
    r = 2
    for row in rows:
        if row[0].startswith('■'):
            ws.cell(row=r, column=1, value=row[0]).font = BOLD
            for cc in range(1, 4):
                ws.cell(row=r, column=cc).fill = SEC
        else:
            label, val, desc = (list(row) + ['', ''])[:3]
            ws.cell(row=r, column=1, value=label)
            cell = ws.cell(row=r, column=2, value=val)
            if isinstance(val, str) and val.startswith('='):
                cell.font = Font(color='2563EB', bold=True)
            ws.cell(row=r, column=3, value=desc).font = GREY
        r += 1
    ws.cell(row=r + 1, column=1, value=title_note).font = GREY
    return {ws.cell(row=i, column=1).value: i for i in range(2, r)}


# ───────────────────────────── 광고주용 ─────────────────────────────
def client_template(path):
    wb = Workbook()
    s = wb.active
    s.title = '00. 캠페인 요약'

    CL = [('번호', None, None), ('차수', None, '1차·2차… (다회차 캠페인)'), ('제품', None, '진행 제품이 여러 개면 제품명'),
          ('닉네임', None, None), ('틱톡 아이디', None, '@ 없이'), ('틱톡 주소', None, None), ('팔로워', 'num', '숫자만'),
          ('기존/신규', None, '이전에 아이기스랩 캠페인 참여 여부'),
          ('초안 링크', None, '드라이브 영상 링크'), ('1차 피드백', None, '수정 없으면 "검수 완료"'),
          ('1차 수정본', None, None), ('2차 피드백', None, None), ('2차 수정본', None, None),
          ('최종 승인', 'bool', '광고주 최종 승인 시 TRUE'), ('수정 횟수', 'calc', '자동: 수정본 개수'),
          ('예상 업로드일', 'date', None), ('업로드일', 'date', 'yyyy-mm-dd'), ('영상 링크', None, None),
          ('타플랫폼 업로드·바이오', 'opt', '인스타 릴스 등'), ('애드코드', None, 'Spark Ads 코드'), ('비고', None, None)]
    SH = [('번호', None, None), ('차수', None, None), ('닉네임', None, None), ('틱톡 아이디', None, None),
          ('제품', None, None), ('수령인 이름', None, '개인정보'), ('주소', None, '개인정보'), ('City', None, None),
          ('State', None, None), ('우편번호', None, None), ('국가', None, None), ('전화번호', None, '개인정보'),
          ('택배사', None, None), ('송장번호', None, None), ('주문번호', 'opt', '아마존 주문 등 (챌린지형)'),
          ('발송일', 'date', None), ('상태', None, '대기 → 발송 → 배송중/통관 → 완료'), ('비고', None, None)]
    RP = [('순서', None, None), ('차수', None, None), ('제품', None, None), ('닉네임', None, None), ('아이디', None, None),
          ('틱톡 주소', None, None), ('팔로워', 'num', None), ('업로드일', 'date', None), ('영상 주소', None, None),
          ('조회수(D+7)', 'num', '업로드 7일 후 측정 — 보고 기준'), ('좋아요', 'num', 'D+7'), ('댓글', 'num', 'D+7'),
          ('공유', 'num', 'D+7'), ('저장', 'num', 'D+7'), ('참여율', 'calc', '자동: (좋아요+댓글+공유+저장)/조회수'),
          ('측정일(D+7)', 'date', None), ('조회수(D+30)', 'num', '업로드 30일 후 재측정'),
          ('참여 합계(D+30)', 'num', '좋아요+댓글+공유+저장'), ('측정일(D+30)', 'date', None),
          ('판매수량', 'opt', '틱톡샵 어필리에이트형만'), ('GMV($)', 'opt', '틱톡샵 어필리에이트형만'), ('비고', None, None)]

    c = lambda cols, n: col_of(cols, n)
    LST, RPT, TML = "'2. 크리에이터 리스트'", "'4. 결과보고서'", "'1. 타임라인'"
    rng = lambda sheet, cols, name: f"{sheet}!{c(cols, name)}2:{c(cols, name)}{N + 1}"
    views, links = rng(RPT, RP, '조회수(D+7)'), rng(RPT, RP, '영상 주소')
    eng = f"{RPT}!{c(RP, '좋아요')}2:{c(RP, '저장')}{N + 1}"

    rows = [
        ('■ 캠페인 정보',),
        ('캠페인ID', '', '예: 2027-01-REJURAN-US (마스터 시트와 같은 ID)'),
        ('광고주', '', ''),
        ('브랜드', '', ''),
        ('진행 제품', '', '여러 개면 쉼표로'),
        ('국가', '', 'US, PH, TH, VN …'),
        ('캠페인 유형', '', ' / '.join(TYPES)),
        ('차수', '1차', '재계약이면 2차, 3차'),
        ('목표 인원', '', '계약 인원 (숫자)'),
        ('캠페인 시작일', '', '섭외 시작일 — 타임라인 주차가 여기서 계산됨'),
        ('결과보고 예정일', '', ''),
        ('가이드라인 링크', '', 'Canva·구글 사이트 등'),
        ('제품 링크', '', '아마존·틱톡샵 상품 페이지'),
        ('챌린지 해시태그·음원', '', '챌린지형만'),
        ('담당', '', ''),
        ('■ 성과 요약 (자동 계산 — 입력하지 마세요)',),
        ('확정 인원', f"=COUNTA({rng(LST, CL, '닉네임')})", '크리에이터 리스트 기준'),
        ('업로드 수', f"=COUNTA({links})", '결과보고서 영상 주소 기준'),
        ('목표 대비 이행률', '=IFERROR(B19/B10,"")', '업로드 수 ÷ 목표 인원'),
        ('총 조회수(D+7)', f"=SUM({views})", ''),
        ('평균 조회수', f'=IFERROR(AVERAGE({views}),"")', ''),
        ('중앙값 조회수', f'=IFERROR(MEDIAN({views}),"")', '소수 바이럴 영상에 덜 흔들리는 값'),
        ('10만+ 영상 수', f'=COUNTIF({views},">=100000")', ''),
        ('총 참여(D+7)', f"=SUM({eng})", '좋아요+댓글+공유+저장'),
        ('평균 참여율', '=IFERROR(B25/B21,"")', '총 참여 ÷ 총 조회수'),
        ('총 조회수(D+30)', f"=SUM({rng(RPT, RP, '조회수(D+30)')})", ''),
        ('평균 수정 횟수', f'=IFERROR(AVERAGE({rng(LST, CL, "수정 횟수")}),"")', '검수 품질 지표'),
        ('리드타임(일)', f'=IFERROR({TML}!F7-{TML}!E2,"")', '섭외 실제 시작 → 결과보고서 실제 전달'),
        ('판매수량 합계', f"=SUM({rng(RPT, RP, '판매수량')})", '틱톡샵형만'),
        ('■ 개인정보',),
        ('배송 탭 보관 기준', '캠페인 종료 30일 후 수령인·주소·전화 삭제', '광고주 공유가 필요 없으면 배송 탭은 공유 전 숨김'),
    ]
    idx = kv_sheet(s, rows, '이 탭의 라벨(A열)은 마스터 시트가 읽습니다. 이름을 바꾸지 마세요.')
    assert idx['목표 인원'] == 10 and idx['업로드 수'] == 19 and idx['총 조회수(D+7)'] == 21 and idx['총 참여(D+7)'] == 25, idx
    dv_list(s, TYPES, f"B{idx['캠페인 유형']}")
    dv_list(s, ['1차', '2차', '3차', '4차', '5차'], f"B{idx['차수']}")
    for k in ('캠페인 시작일', '결과보고 예정일'):
        s[f'B{idx[k]}'].number_format = 'yyyy-mm-dd'
    for k in ('총 조회수(D+7)', '평균 조회수', '중앙값 조회수', '총 참여(D+7)', '총 조회수(D+30)', '판매수량 합계'):
        s[f'B{idx[k]}'].number_format = '#,##0'
    for k in ('목표 대비 이행률', '평균 참여율'):
        s[f'B{idx[k]}'].number_format = '0.0%'
    s[f"B{idx['평균 수정 횟수']}"].number_format = '0.0'

    # 1. 타임라인
    t = wb.create_sheet('1. 타임라인')
    TL = [('단계', None, None), ('내용', None, None), ('예정 시작', 'date', None), ('예정 완료', 'date', None),
          ('실제 시작', 'date', None), ('실제 완료', 'date', None), ('상태', None, '예정 / 진행중 / 완료 / 지연'),
          ('비고', None, None)]
    weeks = 10
    header(t, TL, {'내용': 48, '비고': 24})
    steps = [
        ('1', '크리에이터 섭외 & 가이드라인 최종 수정 및 협의'),
        ('2', '크리에이터 주소 취합 후 전달 (차수별로 순차적으로 상품 배송)'),
        ('3', '크리에이터들 영상 제작 및 검수'),
        ('4', '영상 순차 업로드 진행'),
        ('5', '캠페인 종료'),
        ('6', '결과보고서 전달 (업로드 D+7 기준)'),
        ('7', '사후 성과 업데이트 (업로드 D+30 기준)'),
    ]
    for i, (n, txt) in enumerate(steps, 2):
        t.cell(row=i, column=1, value=int(n)).alignment = Alignment(horizontal='center')
        t.cell(row=i, column=2, value=txt).alignment = WRAP
        t.row_dimensions[i].height = 30
    for r in range(2, 9):
        for col in 'CDEF':
            t[f'{col}{r}'].number_format = 'm/d'
    dv_list(t, ['예정', '진행중', '완료', '지연'], 'G2:G8')
    start = "'00. 캠페인 요약'!$B$11"
    first = len(TL) + 1
    for w in range(weeks):
        col = L(first + w)
        cell = t[f'{col}1']
        cell.value = f'=IFERROR({start}-WEEKDAY({start},3),"")' if w == 0 else f'=IFERROR({L(first + w - 1)}1+7,"")'
        cell.number_format = 'm/d'
        cell.font, cell.fill = WHITE, HDR
        cell.alignment = Alignment(horizontal='center')
        t.column_dimensions[col].width = 7
    g = f'{L(first)}2:{L(first + weeks - 1)}8'
    fc = L(first)
    t.conditional_formatting.add(g, FormulaRule(
        formula=[f'AND({fc}$1<>"",$E2<>"",{fc}$1<=IF($F2="",TODAY(),$F2),{fc}$1+6>=$E2)'],
        fill=PatternFill('solid', fgColor='34D399'), stopIfTrue=True))
    t.conditional_formatting.add(g, FormulaRule(
        formula=[f'AND({fc}$1<>"",$C2<>"",$D2<>"",{fc}$1<=$D2,{fc}$1+6>=$C2)'],
        fill=PatternFill('solid', fgColor='BFDBFE')))
    t.conditional_formatting.add('G2:G8', FormulaRule(formula=['$G2="지연"'], font=Font(color='DC2626', bold=True)))
    t['B10'] = '파란색 = 예정 기간, 초록색 = 실제 진행 기간 (진행 중이면 오늘까지). 주차는 요약 탭의 캠페인 시작일 기준.'
    t['B10'].font = GREY

    # 2. 크리에이터 리스트
    l = wb.create_sheet('2. 크리에이터 리스트')
    header(l, CL, {'1차 피드백': 30, '2차 피드백': 30, '영상 링크': 30, '틱톡 주소': 26})
    fmt_cols(l, CL)
    K1, M2, D = c(CL, '1차 수정본'), c(CL, '2차 수정본'), c(CL, '닉네임')
    O = c(CL, '수정 횟수')
    for r in range(2, N + 2):
        l[f'{O}{r}'] = f'=IF({D}{r}="","",COUNTA({K1}{r},{M2}{r}))'
    dv_list(l, ['1차', '2차', '3차', '4차', '5차'], f"{c(CL, '차수')}2:{c(CL, '차수')}{N + 1}")
    dv_list(l, ['기존', '신규'], f"{c(CL, '기존/신규')}2:{c(CL, '기존/신규')}{N + 1}")

    # 3. 배송
    d = wb.create_sheet('3. 배송')
    header(d, SH, {'주소': 34})
    fmt_cols(d, SH)
    dv_list(d, ['USPS', 'UPS', 'FEDEX', 'DHL', 'AMZN_US', '우체국EMS', '기타'], f"{c(SH, '택배사')}2:{c(SH, '택배사')}{N + 1}")
    dv_list(d, ['대기', '발송', '배송중', '통관', '완료', '문제'], f"{c(SH, '상태')}2:{c(SH, '상태')}{N + 1}")
    dv_list(d, ['1차', '2차', '3차', '4차', '5차'], f"{c(SH, '차수')}2:{c(SH, '차수')}{N + 1}")
    st = c(SH, '상태')
    d.conditional_formatting.add(f'{st}2:{st}{N + 1}', FormulaRule(formula=[f'${st}2="문제"'], font=Font(color='DC2626', bold=True)))
    d.conditional_formatting.add(f'{st}2:{st}{N + 1}', FormulaRule(formula=[f'${st}2="완료"'], font=Font(color='059669', bold=True)))

    # 4. 결과보고서
    p = wb.create_sheet('4. 결과보고서')
    header(p, RP, {'영상 주소': 30, '틱톡 주소': 26})
    fmt_cols(p, RP)
    J, Kc, Nc, Oc = c(RP, '조회수(D+7)'), c(RP, '좋아요'), c(RP, '저장'), c(RP, '참여율')
    for r in range(2, N + 2):
        p[f'{Oc}{r}'] = f'=IF({J}{r}="","",IFERROR(SUM({Kc}{r}:{Nc}{r})/{J}{r},""))'
    dv_list(p, ['1차', '2차', '3차', '4차', '5차'], f"{c(RP, '차수')}2:{c(RP, '차수')}{N + 1}")

    guide(wb, [
        '광고주용 캠페인 시트 표준 (v1)',
        '',
        '파일명: [YYYY-MM] 브랜드_국가_인원 (광고주용)   예) [2027-01] 리쥬란_US_50인 (광고주용)',
        '탭 이름·순서를 바꾸지 않습니다. 탭을 추가해야 하면 맨 뒤에 붙입니다.',
        '모든 표는 1행이 헤더입니다. 위에 배너·병합 셀을 넣지 않습니다. (캠페인 정보는 00 요약 탭에)',
        '날짜는 yyyy-mm-dd 로 입력합니다.',
        '헤더 색: 검정 = 필수 입력, 회색 = 유형에 따라 선택, 파랑 = 자동 계산 (입력 금지)',
        '',
        '성과 측정 기준',
        ' · 보고용: 업로드 7일 후(D+7) 조회수·좋아요·댓글·공유·저장 → 측정일 기록',
        ' · 사후용: 업로드 30일 후(D+30) 조회수·참여 합계 재측정',
        ' · 측정 시점을 고정해야 캠페인끼리 성과를 비교할 수 있습니다.',
        '',
        '유형별 추가 칸',
        ' · A. 리뷰·시딩형: 기본 그대로',
        ' · B. 챌린지형: 요약 탭 "챌린지 해시태그·음원", 배송 탭 "주문번호"',
        ' · C. 틱톡샵 어필리에이트형: 결과보고서 "판매수량", "GMV($)"',
        ' · 다회차(2차 이상): 모든 탭의 "차수" 칸, 크리에이터 리스트 "기존/신규"',
        '',
        '개인정보: 배송 탭의 수령인·주소·전화는 캠페인 종료 30일 후 삭제합니다.',
        '구글시트로 올린 뒤: TRUE/FALSE 칸(최종 승인)은 열 선택 → 삽입 → 체크박스로 바꾸면 편합니다.',
    ])
    wb.save(path)


# ───────────────────────────── 내부용 ─────────────────────────────
def internal_template(path):
    wb = Workbook()
    s = wb.active
    s.title = '00. 요약'
    RM = [('번호', None, None), ('제품', None, None), ('닉네임', None, None), ('틱톡 아이디', None, None),
          ('틱톡 주소', None, None), ('팔로워', 'num', None), ('제안 단가($)', 'usd', '영상 1개 기준, 숫자만'),
          ('연락 이메일', None, None), ('1차 연락일', 'date', None), ('리마인드1', 'date', None), ('리마인드2', 'date', None),
          ('상태', None, '연락전 → 소통중 → (금액협상) → 확정 / 거절 / 무응답'), ('메모', None, None)]
    CF = [('번호', None, None), ('차수', None, None), ('제품', None, None), ('닉네임', None, None),
          ('틱톡 아이디', None, None), ('틱톡 주소', None, None), ('팔로워', 'num', None),
          ('확정 단가($)', 'usd', '영상 1개 기준, 숫자만 — 매출·마진 계산에 사용'), ('확정', 'bool', None),
          ('연락 이메일', None, None), ('페이팔', None, '개인정보'), ('제품 도착', 'bool', None), ('마감일', 'date', None),
          ('업로드', 'bool', None), ('업로드일', 'date', None), ('영상 링크', None, None), ('애드코드', None, None),
          ('애드코드 전달', 'bool', '광고주에게 전달 완료'), ('클린본', 'bool', '클린본 수령'), ('정산', 'bool', '크리에이터 지급 완료'),
          ('정산일', 'date', None), ('담당(국내/VA)', None, None),
          ('크리에이터 평가', None, '크리에이터 DB로 모입니다: 우수 / 보통 / 주의 / 재섭외 불가'), ('메모', None, None)]
    TM = [('날짜', 'date', None), ('단계', None, '공식 8단계'), ('담당', None, None), ('소요시간(h)', 'usd', '0.5 단위'),
          ('AI사용', 'bool', 'AI로 처리한 작업이면 TRUE'), ('내용', None, None)]
    c = lambda cols, n: col_of(cols, n)
    CFs, TMs = "'03. 확정'", "'04. 시간기록'"
    r_ = lambda sh, cols, n: f"{sh}!{c(cols, n)}2:{c(cols, n)}{N + 1}"
    ok, price, up, paid = r_(CFs, CF, '확정'), r_(CFs, CF, '확정 단가($)'), r_(CFs, CF, '업로드'), r_(CFs, CF, '정산')
    hrs, ai = r_(TMs, TM, '소요시간(h)'), r_(TMs, TM, 'AI사용')
    rows = [
        ('캠페인ID', '', '마스터 시트·광고주용 시트와 같은 ID'),
        ('확정인원', f'=COUNTIF({ok},TRUE)', ''),
        ('크리에이터비용(USD)', f'=SUMIFS({price},{ok},TRUE)', '확정된 크리에이터 단가 합'),
        ('업로드수', f'=COUNTIF({up},TRUE)', ''),
        ('투입시간(h)', f'=SUM({hrs})', ''),
        ('AI사용시간(h)', f'=SUMIFS({hrs},{ai},TRUE)', ''),
        ('평균 단가(USD)', f'=IFERROR(AVERAGEIFS({price},{ok},TRUE),"")', ''),
        ('정산완료 인원', f'=COUNTIF({paid},TRUE)', ''),
        ('정산금액(USD)', f'=SUMIFS({price},{paid},TRUE)', ''),
        ('미정산 인원', '=B5-B9', '업로드했는데 아직 지급 안 된 인원 확인'),
    ]
    idx = kv_sheet(s, rows, '이 탭은 마스터 시트가 자동으로 읽습니다. A열 항목 이름을 바꾸지 마세요.')
    assert idx['확정인원'] == 3 and idx['정산완료 인원'] == 9, idx
    for k in ('크리에이터비용(USD)', '평균 단가(USD)', '정산금액(USD)'):
        s[f'B{idx[k]}'].number_format = '#,##0.00'

    rm = wb.create_sheet('02. 연락 리마인드')
    header(rm, RM, {'메모': 34})
    fmt_cols(rm, RM)
    stc = c(RM, '상태')
    dv_list(rm, ['연락전', '소통중', '금액협상', '샘플승인', '확정', '거절', '무응답'], f'{stc}2:{stc}{N + 1}')

    cf = wb.create_sheet('03. 확정')
    header(cf, CF, {'메모': 30, '영상 링크': 28})
    fmt_cols(cf, CF)
    dv_list(cf, ['1차', '2차', '3차', '4차', '5차'], f"{c(CF, '차수')}2:{c(CF, '차수')}{N + 1}")
    dv_list(cf, ['국내', 'VA'], f"{c(CF, '담당(국내/VA)')}2:{c(CF, '담당(국내/VA)')}{N + 1}")
    ev = c(CF, '크리에이터 평가')
    dv_list(cf, ['우수', '보통', '주의', '재섭외 불가'], f'{ev}2:{ev}{N + 1}')
    up_c, paid_c = c(CF, '업로드'), c(CF, '정산')
    cf.conditional_formatting.add(f'A2:{L(len(CF))}{N + 1}', FormulaRule(
        formula=[f'AND(${up_c}2=TRUE,${paid_c}2<>TRUE)'], fill=PatternFill('solid', fgColor='FEF3C7')))

    tm = wb.create_sheet('04. 시간기록')
    header(tm, TM, {'내용': 40, '단계': 18})
    fmt_cols(tm, TM)
    dv_list(tm, STAGES, f'B2:B{N + 1}')

    guide(wb, [
        '내부용 캠페인 시트 표준 (v1) — 광고주에게 공유하지 않습니다',
        '',
        '파일명: [YYYY-MM] 브랜드_국가_인원 (내부용)',
        '"01. 설문지 응답" 탭은 구글폼을 이 시트에 연결하면 자동으로 생깁니다 (템플릿에는 없음).',
        '흐름: 01 설문 응답 → 02 연락 리마인드 (상태 관리) → 확정되면 03 확정으로 옮김 → 업로드·애드코드·정산까지 체크',
        '',
        '반드시 지킬 것',
        ' · 확정 단가($)는 숫자만 (예: 35). "$35", "35달러" 금지 → 매출·마진 자동 계산',
        ' · 확정·제품 도착·업로드·애드코드 전달·클린본·정산은 TRUE/FALSE (구글시트에서 체크박스로 변환 가능)',
        ' · 노란 행 = 업로드는 했는데 정산 안 된 크리에이터',
        ' · 캠페인이 끝나면 "크리에이터 평가"를 꼭 채웁니다 → 다음 캠페인 섭외 때 크리에이터 DB로 활용',
        ' · 04 시간기록: 작업할 때마다 한 줄 (단계 · 담당 · 소요시간 · AI 사용 여부) → AI 효율(before/after) 근거',
        '',
        '공식 단계: ' + ' → '.join(STAGES),
    ])
    wb.save(path)


def guide(wb, lines):
    g = wb.create_sheet('안내')
    g.column_dimensions['A'].width = 120
    for i, line in enumerate(lines, 1):
        cell = g.cell(row=i, column=1, value=line)
        if i == 1:
            cell.font = Font(bold=True, size=14)
        elif line and not line.startswith(' ') and i > 2 and ':' not in line[:6]:
            cell.font = BOLD if len(line) < 30 else Font()


client_template(f'{OUT}/[템플릿] 광고주용_캠페인시트_v1.xlsx')
internal_template(f'{OUT}/[템플릿] 내부용_캠페인시트_v1.xlsx')
print('ok')
