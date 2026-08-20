# -*- coding: utf-8 -*-
"""업무현황판.xlsx 를 만드는 스크립트.

이 파일이 엑셀 파일의 '설계도'입니다.
항목이나 서식을 바꾸고 싶으면 이 스크립트를 고친 뒤 다시 실행하세요.

    python3 tools/build_workbook.py

기본 폴더명 규칙
    [{날짜}_{작업구분}]{작업명}_{요청부서}_{의뢰자}
    → [221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경
"""

import datetime as dt

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ── 규모 (늘리려면 이 두 숫자만 바꾸고 다시 실행) ────────────────────────────
MAX_JOBS = 100          # 업무현황판 최대 행 수
MAX_SUBS = 20           # 하위폴더 최대 개수

# ── 업무현황판 좌표 ──────────────────────────────────────────────────────────
ROW_PATH = 2            # 폴더생성경로
ROW_RULE = 3            # 폴더명 규칙
ROW_DFMT = 4            # 날짜 형식
ROW_HEAD = 5            # 머리글
ROW_FIRST = 6           # 첫 데이터 행
ROW_LAST = ROW_FIRST + MAX_JOBS - 1                 # 105

CELL_PATH = "$C$%d" % ROW_PATH
CELL_RULE = "$C$%d" % ROW_RULE
CELL_DFMT = "$C$%d" % ROW_DFMT

# 업무현황판 열
C_DATE, C_KIND, C_NAME, C_DEPT, C_OWNER = 2, 3, 4, 5, 6      # B~F  입력
C_STATUS = 7                                                  # G    상태(자동)
C_FOLDER, C_FULL = 8, 9                                       # H~I  자동
C_H1, C_H2, C_H3, C_H4 = 11, 12, 13, 14                       # K~N  숨김 계산

# ── 하위폴더 좌표 ────────────────────────────────────────────────────────────
SUB_HEAD = 5
SUB_FIRST = SUB_HEAD + 1                            # 6
SUB_LAST = SUB_FIRST + MAX_SUBS - 1                 # 25

# ── 실행스크립트 좌표 ────────────────────────────────────────────────────────
BAT_FIRST = 5
BAT_MKDIR = 10
BAT_MKDIR_LAST = BAT_MKDIR + MAX_JOBS - 1           # 109
BAT_LAST = BAT_MKDIR_LAST + 4                       # 113

PATH_TOKEN = "@@PATH@@"     # 하위폴더 시트에서 상위 경로 자리를 표시하는 임시 표식
MAX_PATH_WARN = 240         # 윈도우 경로 260자 제한에 대한 여유

# ── 서식 ────────────────────────────────────────────────────────────────────
FONT = "맑은 고딕"

F_TITLE = Font(name=FONT, size=16, bold=True, color="1F3864")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_LABEL = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_BODY = Font(name=FONT, size=10)
F_IN = Font(name=FONT, size=10, color="0000FF")          # 파란 글씨 = 직접 입력
F_CALC = Font(name=FONT, size=9, color="808080")         # 회색 = 자동 계산
F_PATH = Font(name="Consolas", size=9, color="0000FF")
F_PATHC = Font(name="Consolas", size=9, color="808080")
F_NOTE = Font(name=FONT, size=9, color="808080")
F_BOLD = Font(name=FONT, size=10, bold=True)
F_BTN = Font(name=FONT, size=12, bold=True, color="1F3864")
F_MONO = Font(name="Consolas", size=10)
F_HIDE = Font(name=FONT, size=8, color="D9D9D9")
F_STAT = Font(name=FONT, size=9, color="548235")

FILL_HEAD = PatternFill("solid", fgColor="2E5C8A")       # 머리글 남색
FILL_LABEL = PatternFill("solid", fgColor="44546A")      # 항목 라벨 회남색
FILL_IN = PatternFill("solid", fgColor="FFF2CC")         # 입력 칸 노랑
FILL_CALC = PatternFill("solid", fgColor="F2F2F2")       # 자동 계산 회색
FILL_BTN = PatternFill("solid", fgColor="D6E4F0")        # 버튼 하늘색
FILL_OK = PatternFill("solid", fgColor="E2EFDA")         # 강조 연두
FILL_TITLE = PatternFill("solid", fgColor="DDEBF7")      # 제목 연하늘
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")        # 문제 행 분홍

_thin = Side(style="thin", color="BFBFBF")
_med = Side(style="medium", color="1F3864")
BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
BTNBOX = Border(left=_med, right=_med, top=_med, bottom=_med)

AL_L = Alignment(horizontal="left", vertical="center", indent=1)
AL_C = Alignment(horizontal="center", vertical="center")
AL_W = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)


def set_widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def put(ws, row, col, value=None, font=F_BODY, fill=None, align=AL_L, border=BOX):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fill:
        c.fill = fill
    c.alignment = align
    if border:
        c.border = border
    return c


def fill_merged(ws, ref, fill=None, border=BOX):
    """병합 범위 전체에 배경/테두리를 입힌다 (앵커 셀만 칠하면 나머지가 빈다)."""
    for row in ws[ref]:
        for c in row:
            if fill:
                c.fill = fill
            if border:
                c.border = border


# ═══════════════════════════════════════════════════════════════════════════
# 업무현황판 — 영상에 나온 그 시트 (+ 사용성 개선)
# ═══════════════════════════════════════════════════════════════════════════
def d(s):
    return dt.datetime.strptime(s, "%Y-%m-%d").date()


SAMPLE = [
    (d("2022-12-15"), "Banner",    "크리스마스 프로모션 이벤트 배너 제작",   "디자인팀",   "안여련"),
    (d("2022-12-20"), "Guide",     "2023 웹사이트 리뉴얼 디자인 가이드 제작", "디자인팀",   "노도송"),
    (d("2022-12-05"), "Report",    "22.11월 웹사이트 UX 분석 리포트 작성",   "UX팀",       "황영인"),
    (d("2022-12-07"), "Instagram", "크리스마스 데이트 코스 콘텐츠 배포",     "마케팅팀",   "도륜성"),
    (d("2022-11-25"), "Banner",    "12월 1주차 라이브방송 배너 제작",        "디자인팀",   "김재령"),
    (d("2022-12-05"), "Banner",    "12월 2주차 라이브방송 배너 제작",        "디자인팀",   "박수우"),
    (d("2022-12-10"), "Instagram", "인스타그램 성수동 맛집 콘텐츠 배포",     "마케팅팀",   "형윤경"),
    (d("2022-12-10"), "Instagram", "인스타그램 압구정 맛집 콘텐츠 배포",     "마케팅팀",   "형윤경"),
    (d("2022-12-12"), "Instagram", "인스타그램 성신여대 맛집 콘텐츠 배포",   "마케팅팀",   "형윤경"),
    (d("2022-12-05"), "SEO",       "웹사이트 SEO 디스크립션 태그 최신화",    "마케팅팀",   "표진율"),
    (d("2022-11-17"), "Youtube",   "남양주 카페 추천 쇼츠 영상 제작",        "영상제작실", "황윤경"),
    (d("2022-11-24"), "Youtube",   "경주 맛집 추천 쇼츠 영상 제작",          "영상제작실", "황윤경"),
    (d("2022-12-05"), "Youtube",   "남양주 카페 추천 쇼츠 영상 제작",        "영상제작실", "황윤경"),
    (d("2022-12-05"), "Report",    "구글 애널리틱스 12월 1주차 분석 리포트", "UX팀",       "황영인"),
    (d("2022-12-05"), "Keywords",  "12월 1주차 콘텐츠 키워드 최신화 작업",   "마케팅팀",   "표진율"),
]

KINDS = "Banner,Guide,Report,Instagram,SEO,Youtube,Keywords,기획,회의,기타"
DEPTS = "디자인팀,마케팅팀,UX팀,영상제작실,영업팀,기획팀"

DEFAULT_PATH = r"C:\Users\사용자\Desktop\작업폴더"
DEFAULT_RULE = "[{날짜}_{작업구분}]{작업명}_{요청부서}_{의뢰자}"
DEFAULT_DFMT = "yymmdd"


def build_board(wb):
    ws = wb.create_sheet("업무현황판")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {
        "A": 2, "B": 13, "C": 13, "D": 40, "E": 13, "F": 11, "G": 13,
        "H": 48, "I": 60,
        "J": 2, "K": 14, "L": 14, "M": 14, "N": 14,
    })

    # ── 제목 ────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=C_DATE, end_row=1, end_column=C_FULL)
    t = ws.cell(row=1, column=C_DATE, value="업무현황판")
    t.font = F_TITLE
    t.alignment = AL_C
    fill_merged(ws, "B1:I1", FILL_TITLE, None)
    ws.row_dimensions[1].height = 30

    # ── 설정 3줄 ────────────────────────────────────────────────────────
    for row, label, value, font, tip in [
        (ROW_PATH, "폴더생성경로", DEFAULT_PATH, F_PATH,
         "폴더가 만들어질 상위 폴더입니다.\n탐색기에서 폴더를 연 뒤 주소창을 클릭하면 나오는\n경로를 그대로 붙여넣으세요."),
        (ROW_RULE, "폴더명 규칙", DEFAULT_RULE, F_IN,
         "쓸 수 있는 태그\n{날짜} {작업구분} {작업명} {요청부서} {의뢰자}\n\n태그가 아닌 글자는 그대로 폴더명에 들어갑니다."),
        (ROW_DFMT, "날짜 형식", DEFAULT_DFMT, F_IN,
         "yymmdd      → 221117\nyyyy-mm-dd → 2022-11-17\nmmdd         → 1117\nyyyymmdd   → 20221117"),
    ]:
        lab = put(ws, row, C_DATE, label, F_LABEL, FILL_LABEL, AL_C)
        lab.comment = Comment(tip, "업무폴더생성기", height=120, width=300)
        ws.merge_cells(start_row=row, start_column=C_KIND, end_row=row, end_column=C_OWNER)
        put(ws, row, C_KIND, value, font, FILL_IN, AL_L)
        fill_merged(ws, "C%d:F%d" % (row, row), FILL_IN)
        ws.row_dimensions[row].height = 20

    # 설정 줄 오른쪽 여백도 깔끔하게
    for row in (ROW_PATH, ROW_RULE):
        put(ws, row, C_STATUS, None, F_BODY, None, AL_C, None)

    # ── [폴더 만들기] 버튼 자리 ─────────────────────────────────────────
    ws.merge_cells(start_row=ROW_PATH, start_column=C_FOLDER,
                   end_row=ROW_RULE, end_column=C_FULL)
    btn = ws.cell(row=ROW_PATH, column=C_FOLDER, value="▶   폴 더   만 들 기")
    btn.font = F_BTN
    btn.alignment = AL_C
    fill_merged(ws, "H%d:I%d" % (ROW_PATH, ROW_RULE), FILL_BTN, BTNBOX)
    btn.comment = Comment(
        "이 자리에 매크로 단추를 올려 두세요.\n\n"
        "개발 도구 → 삽입 → 양식 컨트롤 «단추»\n"
        "→ 이 칸 위에 드래그해서 그리기\n"
        "→ 매크로 «폴더만들기» 선택 → 확인\n\n"
        "설정이 번거로우면 «폴더만들기.bat» 을\n"
        "더블클릭해도 똑같이 만들어집니다.\n"
        "자세한 내용은 [사용법] 시트를 보세요.",
        "업무폴더생성기", height=210, width=310)

    # ── 요약 줄 ─────────────────────────────────────────────────────────
    put(ws, ROW_DFMT, C_STATUS,
        '=IF(SUMPRODUCT((LEFT($G$%d:$G$%d,1)="⚠")*1)>0,"⚠ "&SUMPRODUCT((LEFT($G$%d:$G$%d,1)="⚠")*1)&" 건 확인","✔ 이상 없음")'
        % (ROW_FIRST, ROW_LAST, ROW_FIRST, ROW_LAST),
        Font(name=FONT, size=9, bold=True, color="C00000"), FILL_OK, AL_C)
    put(ws, ROW_DFMT, C_FOLDER,
        '="▶  만들 폴더 : "&SUMPRODUCT((LEN($H$%d:$H$%d)>0)*1)&" 개"' % (ROW_FIRST, ROW_LAST),
        Font(name=FONT, size=10, bold=True, color="006100"), FILL_OK, AL_C)
    put(ws, ROW_DFMT, C_FULL,
        "매크로를 못 쓰는 PC라면 [실행스크립트] 시트를 쓰세요.", F_NOTE, FILL_OK, AL_L)

    # ── 머리글 ──────────────────────────────────────────────────────────
    for col, label in [(C_DATE, "날짜"), (C_KIND, "작업구분"), (C_NAME, "작업명"),
                       (C_DEPT, "요청부서"), (C_OWNER, "의뢰자"), (C_STATUS, "상태"),
                       (C_FOLDER, "폴더명 (자동)"), (C_FULL, "전체 경로 (자동)")]:
        put(ws, ROW_HEAD, col, label, F_HEAD, FILL_HEAD, AL_C)
    ws.row_dimensions[ROW_HEAD].height = 22

    for col, label in ((C_H1, "계산1_규칙"), (C_H2, "계산2_금지문자"),
                       (C_H3, "계산3_중복정리"), (C_H4, "계산4_앞_제거")):
        put(ws, ROW_HEAD, col, label, F_HIDE, None, AL_C, None)

    # ── 입력 도우미 (목록에 없는 값도 그냥 입력됩니다) ──────────────────
    for col, items in ((C_KIND, KINDS), (C_DEPT, DEPTS)):
        dv = DataValidation(type="list", formula1='"%s"' % items,
                            allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(dv)
        dv.add("%s%d:%s%d" % (get_column_letter(col), ROW_FIRST,
                              get_column_letter(col), ROW_LAST))

    # ── 데이터 ──────────────────────────────────────────────────────────
    for i in range(MAX_JOBS):
        r = ROW_FIRST + i
        sample = SAMPLE[i] if i < len(SAMPLE) else None

        for col in (C_DATE, C_KIND, C_NAME, C_DEPT, C_OWNER):
            v = sample[col - C_DATE] if sample else None
            c = put(ws, r, col, v, F_IN, FILL_IN,
                    AL_C if col != C_NAME else AL_L)
            if col == C_DATE:
                c.number_format = "yyyy-mm-dd"

        # 계산1 : 폴더명 규칙에 값 끼워넣기
        #         날짜 칸이 텍스트로 붙여넣기 된 경우도 날짜로 알아본다
        put(ws, r, C_H1, (
            '=IF($D{r}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({rule},'
            '"{{날짜}}",IF($B{r}="","",IF(ISNUMBER($B{r}),TEXT($B{r},{dfmt}),'
            'IFERROR(TEXT(DATEVALUE($B{r}),{dfmt}),$B{r})))),'
            '"{{작업구분}}",$C{r}),"{{작업명}}",$D{r}),'
            '"{{요청부서}}",$E{r}),"{{의뢰자}}",$F{r}))'
        ).format(r=r, rule=CELL_RULE, dfmt=CELL_DFMT), F_HIDE, None, AL_L, None)

        # 계산2 : 폴더명에 못 쓰는 문자 제거   \ / : * ? " < > |
        put(ws, r, C_H2, (
            '=IF($K{r}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('
            'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($K{r},'
            '"\\",""),"/",""),":",""),"*",""),"?",""),CHAR(34),""),"<",""),">",""),"|",""))'
        ).format(r=r), F_HIDE, None, AL_L, None)

        # 계산3 : 빈 항목이 남긴 구분자 정리
        #         «__» → «_» ,  «[_» → «[» ,  «_]» → «]»
        #         (날짜를 비워 두면 «[_Banner]» 처럼 되는 것을 막는다)
        put(ws, r, C_H3, (
            '=IF($L{r}="","",TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($L{r},'
            '"__","_"),"__","_"),"__","_"),"[_","["),"_]","]")))'
        ).format(r=r), F_HIDE, None, AL_L, None)

        # 계산4 : 맨 앞 «_» 제거
        put(ws, r, C_H4, (
            '=IF($M{r}="","",IF(LEFT($M{r},1)="_",MID($M{r},2,255),$M{r}))'
        ).format(r=r), F_HIDE, None, AL_L, None)

        # 폴더명 : 맨 뒤 «_» 제거
        put(ws, r, C_FOLDER, (
            '=IF($N{r}="","",IF(RIGHT($N{r},1)="_",LEFT($N{r},LEN($N{r})-1),$N{r}))'
        ).format(r=r), F_CALC, FILL_CALC, AL_L)

        # 전체 경로
        put(ws, r, C_FULL, (
            '=IF($H{r}="","",IF(RIGHT({p},1)="\\",{p},{p}&"\\")&$H{r})'
        ).format(r=r, p=CELL_PATH), F_PATHC, FILL_CALC, AL_L)

        # 상태 : 중복 · 경로 길이 · 날짜 누락을 미리 잡아 준다
        put(ws, r, C_STATUS, (
            '=IF($D{r}="","",'
            'IF(SUMPRODUCT(($H${f}:$H${l}=$H{r})*1)>1,"⚠ 이름 중복",'
            'IF(LEN($I{r})>{mx},"⚠ 경로 너무 김",'
            'IF($B{r}="","⚠ 날짜 없음","✔ 준비됨"))))'
        ).format(r=r, f=ROW_FIRST, l=ROW_LAST, mx=MAX_PATH_WARN),
            F_STAT, FILL_CALC, AL_C)

    for col in (C_H1, C_H2, C_H3, C_H4):
        ws.column_dimensions[get_column_letter(col)].hidden = True

    # 문제가 있는 줄은 한눈에 보이도록 분홍색으로
    ws.conditional_formatting.add(
        "B%d:I%d" % (ROW_FIRST, ROW_LAST),
        FormulaRule(formula=['LEFT($G%d,1)="⚠"' % ROW_FIRST], fill=FILL_BAD))

    ws.freeze_panes = "B%d" % ROW_FIRST
    ws.auto_filter.ref = "B%d:G%d" % (ROW_HEAD, ROW_LAST)
    return ws


# ═══════════════════════════════════════════════════════════════════════════
# 하위폴더  (선택 — 비워 두면 영상과 똑같이 업무 폴더 하나만 만듭니다)
# ═══════════════════════════════════════════════════════════════════════════
def build_subfolders(wb):
    ws = wb.create_sheet("하위폴더")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 8, "C": 30, "D": 52, "E": 2, "F": 40})

    ws.merge_cells("B1:D1")
    t = ws.cell(row=1, column=2, value="하위 폴더   (선택)")
    t.font = F_TITLE
    t.alignment = AL_C
    fill_merged(ws, "B1:D1", FILL_TITLE, None)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("B3:D3")
    n = ws.cell(row=3, column=2, value=(
        "비워 두면 영상처럼 업무 폴더 하나만 만듭니다.   "
        "여기에 이름을 적으면 모든 업무 폴더 안에 그 하위 폴더까지 함께 만들어집니다.   "
        "역슬래시(\\)를 쓰면 2단계도 됩니다.   예)  03_작업파일\\원본"
    ))
    n.font = F_NOTE
    n.alignment = AL_W
    ws.row_dimensions[3].height = 34

    for col, label in ((2, "순번"), (3, "하위 폴더 이름"), (4, "설명")):
        put(ws, SUB_HEAD, col, label, F_HEAD, FILL_HEAD, AL_C)
    put(ws, SUB_HEAD, 6, "계산_명령어조각", F_HIDE, None, AL_C, None)
    ws.row_dimensions[SUB_HEAD].height = 22

    for i in range(MAX_SUBS):
        r = SUB_FIRST + i
        put(ws, r, 2, i + 1, F_CALC, FILL_CALC, AL_C)
        put(ws, r, 3, None, F_IN, FILL_IN, AL_L)
        put(ws, r, 4, None, F_IN, FILL_IN, AL_L)
        prev = "F%d" % (r - 1) if i else '""'
        put(ws, r, 6, (
            '={prev}&IF($C{r}="",""," "&CHAR(34)&"{tok}\\"&$C{r}&CHAR(34))'
        ).format(prev=prev, r=r, tok=PATH_TOKEN), F_HIDE, None, AL_L, None)

    ws.column_dimensions["F"].hidden = True
    ws.freeze_panes = "B%d" % SUB_FIRST

    ws.merge_cells(start_row=SUB_LAST + 2, start_column=2,
                   end_row=SUB_LAST + 2, end_column=4)
    ex = ws.cell(row=SUB_LAST + 2, column=2, value=(
        "자주 쓰는 구성 예시)   01_기획    02_참고자료    03_작업파일    04_산출물    99_보관"
    ))
    ex.font = F_NOTE
    return ws


# ═══════════════════════════════════════════════════════════════════════════
# 실행스크립트  (매크로가 막힌 PC용 — 복사해서 .bat 으로 저장)
# ═══════════════════════════════════════════════════════════════════════════
def build_script(wb):
    ws = wb.create_sheet("실행스크립트")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 150})

    t = ws.cell(row=1, column=2, value="실행 스크립트   (매크로를 못 쓰는 PC용)")
    t.font = F_TITLE
    t.alignment = AL_C
    t.fill = FILL_TITLE
    ws.row_dimensions[1].height = 30

    g = ws.cell(row=3, column=2, value=(
        "①  아래 B%d 칸부터 B%d 칸까지 선택 → Ctrl+C        "
        "②  메모장에 Ctrl+V        "
        "③  «폴더생성.bat» 이름으로, 인코딩 «UTF-8» 로 저장        "
        "④  저장한 파일 더블클릭"
        % (BAT_FIRST, BAT_LAST)
    ))
    g.font = Font(name=FONT, size=11, bold=True, color="1F3864")
    g.fill = FILL_OK
    g.alignment = AL_L
    g.border = BOX
    ws.row_dimensions[3].height = 24

    for i, line in enumerate([
        "@echo off",
        "chcp 65001 > nul",
        "echo.",
        "echo [업무현황판] 폴더를 만드는 중입니다...",
        "echo.",
    ]):
        ws.cell(row=BAT_FIRST + i, column=2, value=line)

    sub_all = "하위폴더!$F$%d" % SUB_LAST
    for i in range(MAX_JOBS):
        jr = ROW_FIRST + i
        ws.cell(row=BAT_MKDIR + i, column=2, value=(
            '=IF(업무현황판!$I{j}="","","mkdir "&CHAR(34)&업무현황판!$I{j}&CHAR(34)&'
            'SUBSTITUTE({sub},"{tok}",업무현황판!$I{j}))'
        ).format(j=jr, sub=sub_all, tok=PATH_TOKEN))

    for i, line in enumerate([
        "echo.",
        "echo 완료되었습니다.",
        '="explorer "&CHAR(34)&업무현황판!' + CELL_PATH + "&CHAR(34)",
        "pause",
    ]):
        ws.cell(row=BAT_MKDIR_LAST + 1 + i, column=2, value=line)

    for r in range(BAT_FIRST, BAT_LAST + 1):
        c = ws.cell(row=r, column=2)
        c.font = F_MONO
        c.fill = FILL_CALC
        c.alignment = AL_L

    ws.cell(row=BAT_LAST + 2, column=2,
            value="※ 중간에 빈 줄이 섞여 있어도 괜찮습니다. .bat 은 빈 줄을 그냥 넘어갑니다."
            ).font = F_NOTE
    ws.cell(row=BAT_LAST + 3, column=2,
            value="※ 이미 있는 폴더는 «already exists» 라고만 뜨고 안의 파일은 그대로입니다."
            ).font = F_NOTE
    ws.freeze_panes = "B4"
    return ws


# ═══════════════════════════════════════════════════════════════════════════
# 사용법
# ═══════════════════════════════════════════════════════════════════════════
GUIDE = [
    ("", ""),
    ("H", "처음 한 번만"),
    ("", "[업무현황판] 시트의 «폴더생성경로» 를 내 PC 경로로 바꿉니다."),
    ("", "탐색기에서 폴더를 연 뒤 주소창을 클릭하면 나오는 경로를 그대로 붙여넣으면 됩니다."),
    ("", ""),
    ("H", "매일 하는 일"),
    ("", "평소처럼 날짜 · 작업구분 · 작업명 · 요청부서 · 의뢰자 를 한 줄씩 적습니다."),
    ("", "적는 순간 «폴더명» 과 «전체 경로» 가 자동으로 만들어지고, «상태» 에 문제가 있으면 표시됩니다."),
    ("", "그다음 폴더를 만들면 끝입니다."),
    ("", "날짜 칸에서 Ctrl + ; 를 누르면 오늘 날짜가 바로 들어갑니다."),
    ("", ""),
    ("H", "폴더 만드는 방법 — 편한 걸 하나만 고르세요"),
    ("", ""),
    ("1", "폴더만들기.bat 더블클릭     ← 가장 간편 (설정 필요 없음)"),
    ("", "엑셀 파일을 저장한 뒤, 같은 폴더에 있는 «폴더만들기.bat» 을 더블클릭하면 끝입니다."),
    ("", "매크로 설정도, 개발 도구도 필요 없습니다."),
    ("", ""),
    ("2", "엑셀 안에 버튼 만들기     ← 영상과 똑같은 방법 (최초 1회 설정)"),
    ("", "① 파일 → 옵션 → 리본 사용자 지정 → 오른쪽 목록에서 «개발 도구» 체크"),
    ("", "② Alt + F11 → 파일 → 파일 가져오기 → vba\\폴더만들기.bas 선택"),
    ("", "③ 개발 도구 → 삽입 → 양식 컨트롤 «단추» → 현황판의 파란 칸 위에 드래그"),
    ("", "④ 매크로 목록에서 «폴더만들기» 선택 → 확인"),
    ("", "⑤ 파일 → 다른 이름으로 저장 → 파일 형식 «Excel 매크로 사용 통합 문서 (*.xlsm)»"),
    ("", "     ※ .xlsx 로 저장하면 매크로가 사라집니다. 반드시 .xlsm 으로 저장하세요."),
    ("", ""),
    ("3", "실행스크립트 시트에서 복사     ← 매크로도 .bat 도 막힌 회사 PC용"),
    ("", "[실행스크립트] 시트의 안내대로 복사해서 메모장에 붙여넣고 .bat 으로 저장하면 됩니다."),
    ("", ""),
    ("H", "상태 칸에 뜨는 표시"),
    ("", "✔ 준비됨            — 이대로 만들면 됩니다."),
    ("", "⚠ 이름 중복        — 폴더명이 똑같은 줄이 또 있습니다. 날짜나 작업명을 구분해 주세요."),
    ("", "⚠ 경로 너무 김    — 윈도우 경로 한계(260자)에 걸릴 수 있습니다. 작업명을 줄여 주세요."),
    ("", "⚠ 날짜 없음        — 날짜 칸이 비어 있어 폴더명 앞부분이 빠집니다."),
    ("", ""),
    ("H", "알아두면 좋은 것"),
    ("", "· 이미 있는 폴더는 건너뜁니다. 안의 파일이 지워지지 않으니 여러 번 눌러도 안전합니다."),
    ("", "· 폴더명에 쓸 수 없는 문자 (  \\  /  :  *  ?  \"  <  >  |  ) 는 자동으로 지워집니다."),
    ("", "· «작업명» 이 비어 있는 줄은 만들지 않습니다."),
    ("", "· [하위폴더] 시트에 이름을 적으면 업무 폴더 안에 하위 폴더까지 같이 만들어집니다."),
    ("", "· 작업구분 · 요청부서 칸은 목록에서 고를 수 있고, 목록에 없는 값도 그냥 입력됩니다."),
    ("", ""),
    ("H", "폴더명 규칙 바꾸기"),
    ("", "[{날짜}_{작업구분}]{작업명}_{요청부서}_{의뢰자}          ← 기본값"),
    ("", "        → [221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경"),
    ("", "{날짜}_{요청부서}_{작업명}"),
    ("", "        → 221117_영상제작실_남양주 카페 추천 쇼츠 영상 제작"),
    ("", "[{작업구분}] {작업명}"),
    ("", "        → [Youtube] 남양주 카페 추천 쇼츠 영상 제작"),
]


def build_guide(wb):
    ws = wb.create_sheet("사용법")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 10, "C": 104})

    ws.merge_cells("B1:C1")
    t = ws.cell(row=1, column=2, value="사용법")
    t.font = F_TITLE
    t.alignment = AL_C
    fill_merged(ws, "B1:C1", FILL_TITLE, None)
    ws.row_dimensions[1].height = 30

    r = 3
    for tag, text in GUIDE:
        if tag == "H":
            c = ws.cell(row=r, column=2, value="■")
            c.font = Font(name=FONT, size=10, bold=True, color="2E5C8A")
            c.alignment = AL_C
            c = ws.cell(row=r, column=3, value=text)
            c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
        elif tag:
            c = ws.cell(row=r, column=2, value=tag)
            c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
            c.fill = FILL_HEAD
            c.alignment = AL_C
            c = ws.cell(row=r, column=3, value=text)
            c.font = F_BOLD
        else:
            c = ws.cell(row=r, column=3, value=text)
            c.font = F_BODY
        ws.cell(row=r, column=3).alignment = AL_L
        r += 1
    return ws


def main(path="업무현황판.xlsx"):
    wb = Workbook()
    wb.remove(wb.active)
    build_board(wb)
    build_subfolders(wb)
    build_script(wb)
    build_guide(wb)
    wb.active = 0
    wb.save(path)
    print("생성 완료:", path)


if __name__ == "__main__":
    import sys
    main(sys.argv[1] if len(sys.argv) > 1 else "업무현황판.xlsx")
