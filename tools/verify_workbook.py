# -*- coding: utf-8 -*-
"""엑셀 수식이 실제로 의도대로 계산되는지 검증한다.

LibreOffice 대신 Excel 수식 해석기(formulas)로 통합 문서를 실제 계산한 뒤,
폴더명 · 상태 · 실행스크립트 결과를 기대값과 대조한다.

    python3 tools/verify_workbook.py
"""

import logging
import shutil
import sys
import tempfile
from pathlib import Path

import formulas
from openpyxl import load_workbook

logging.disable(logging.WARNING)

SRC = Path("업무현황판.xlsx")
FAILED = []


def check(label, got, want):
    ok = got == want
    print("  %s %s" % ("PASS" if ok else "FAIL", label))
    if not ok:
        print("       기대: %r" % (want,))
        print("       실제: %r" % (got,))
        FAILED.append(label)


def calc(path):
    """워크북을 계산해서 (시트, 셀) → 값 조회 함수를 돌려준다."""
    name = Path(path).name
    sol = formulas.ExcelModel().loads(str(path)).finish().calculate()

    def val(sheet, ref):
        v = sol.get("'[%s]%s'!%s" % (name, sheet, ref))
        try:
            v = v.value[0, 0]
        except Exception:
            pass
        return v

    return val


def edit(path, edits):
    """(시트, 셀, 값) 목록을 적용한 사본을 만든다."""
    wb = load_workbook(path)
    for sheet, ref, value in edits:
        wb[sheet][ref] = value
    out = Path(tempfile.mkdtemp()) / Path(path).name
    wb.save(out)
    return out


# ═══════════════════════════════════════════════════════════════════════
print("[1] 기본 샘플 — 영상과 폴더명이 같은가")
val = calc(SRC)

check("첫 줄 폴더명",
      val("업무현황판", "H6"),
      "[221215_Banner]크리스마스 프로모션 이벤트 배너 제작_디자인팀_안여련")
check("영상에 보인 Youtube 줄",
      val("업무현황판", "H16"),
      "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")
check("전체 경로",
      val("업무현황판", "I16"),
      "C:\\Users\\사용자\\Desktop\\작업폴더\\"
      "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")
check("만들 폴더 개수", val("업무현황판", "H4"), "▶  만들 폴더 : 15 개")
check("경고 요약", val("업무현황판", "G4"), "✔ 이상 없음")
check("모든 줄 상태 = 준비됨",
      {val("업무현황판", "G%d" % r) for r in range(6, 21)}, {"✔ 준비됨"})
check("빈 줄은 폴더명도 빔", val("업무현황판", "H21"), "")
check("빈 줄은 상태도 빔", val("업무현황판", "G21"), "")

print()
print("[2] 실행스크립트 — .bat 명령이 제대로 만들어지는가")
check("머리글", val("실행스크립트", "B5"), "@echo off")
check("첫 mkdir",
      val("실행스크립트", "B10"),
      'mkdir "C:\\Users\\사용자\\Desktop\\작업폴더\\'
      '[221215_Banner]크리스마스 프로모션 이벤트 배너 제작_디자인팀_안여련"')
check("데이터 없는 줄은 빈 줄", val("실행스크립트", "B25"), "")
check("마지막 explorer 줄",
      val("실행스크립트", "B112"),
      'explorer "C:\\Users\\사용자\\Desktop\\작업폴더"')

# ═══════════════════════════════════════════════════════════════════════
print()
print("[3] 이름 중복 / 날짜 없음 / 금지문자 — 문제를 잡아내는가")
DATE = __import__("datetime").date(2022, 11, 17)
p = edit(SRC, [
    # 16행과 똑같은 내용을 22행에 넣어 중복을 만든다
    ("업무현황판", "B22", DATE),
    ("업무현황판", "C22", "Youtube"),
    ("업무현황판", "D22", "남양주 카페 추천 쇼츠 영상 제작"),
    ("업무현황판", "E22", "영상제작실"),
    ("업무현황판", "F22", "황윤경"),
    # 날짜가 빈 줄
    ("업무현황판", "C23", "Report"),
    ("업무현황판", "D23", "날짜 없는 작업"),
    ("업무현황판", "E23", "UX팀"),
    ("업무현황판", "F23", "홍길동"),
    # 폴더명에 못 쓰는 문자가 섞인 줄
    ("업무현황판", "B24", __import__("datetime").date(2022, 12, 15)),
    ("업무현황판", "C24", "Banner"),
    ("업무현황판", "D24", 'A/B*테스트?용:배너<시안>|1"차'),
    ("업무현황판", "E24", "디자인팀"),
    ("업무현황판", "F24", "김철수"),
])
val2 = calc(p)
check("중복된 쪽(16행) 경고", val2("업무현황판", "G16"), "⚠ 이름 중복")
check("중복된 쪽(22행) 경고", val2("업무현황판", "G22"), "⚠ 이름 중복")
check("날짜 없는 줄 경고", val2("업무현황판", "G23"), "⚠ 날짜 없음")
check("날짜 없을 때 앞 _ 제거",
      val2("업무현황판", "H23"), "[Report]날짜 없는 작업_UX팀_홍길동")
check("금지문자 9종 제거",
      val2("업무현황판", "H24"),
      "[221215_Banner]AB테스트용배너시안1차_디자인팀_김철수")
check("금지문자 줄은 정상 처리", val2("업무현황판", "G24"), "✔ 준비됨")
check("경고 요약이 건수를 셈", val2("업무현황판", "G4"), "⚠ 3 건 확인")
check("날짜 있으면 [ 뒤 _ 없음",
      val2("업무현황판", "H24"),
      "[221215_Banner]AB테스트용배너시안1차_디자인팀_김철수")
check("개수는 18개로 늘어남", val2("업무현황판", "H4"), "▶  만들 폴더 : 18 개")

# ═══════════════════════════════════════════════════════════════════════
print()
print("[4] 폴더명 규칙 · 날짜 형식을 바꿔도 따라오는가")
p = edit(SRC, [
    ("업무현황판", "C2", "D:\\2026\\영업팀\\"),          # 끝에 \ 가 붙은 경로
    ("업무현황판", "C3", "{날짜}_{요청부서}_{작업명}"),
    ("업무현황판", "C4", "yyyy-mm-dd"),
])
val3 = calc(p)
check("규칙 변경 반영",
      val3("업무현황판", "H16"), "2022-11-17_영상제작실_남양주 카페 추천 쇼츠 영상 제작")
check("경로 끝 \\ 가 겹치지 않음",
      val3("업무현황판", "I16"),
      "D:\\2026\\영업팀\\2022-11-17_영상제작실_남양주 카페 추천 쇼츠 영상 제작")

# ═══════════════════════════════════════════════════════════════════════
print()
print("[5] 하위폴더를 적으면 mkdir 에 따라붙는가")
p = edit(SRC, [
    ("하위폴더", "C6", "01_기획"),
    ("하위폴더", "C7", "02_참고자료"),
    ("하위폴더", "C9", "04_산출물"),          # 중간(8행)을 일부러 비워 둔다
])
val4 = calc(p)
base = "C:\\Users\\사용자\\Desktop\\작업폴더\\[221215_Banner]크리스마스 프로모션 이벤트 배너 제작_디자인팀_안여련"
check("빈 줄을 건너뛰고 이어붙임",
      val4("실행스크립트", "B10"),
      'mkdir "%s" "%s\\01_기획" "%s\\02_참고자료" "%s\\04_산출물"' % (base, base, base, base))

# ═══════════════════════════════════════════════════════════════════════
print()
print("[6] 경로가 너무 길면 경고하는가")
p = edit(SRC, [("업무현황판", "D6", "가" * 230)])
val5 = calc(p)
check("240자 초과 경고", val5("업무현황판", "G6"), "⚠ 경로 너무 김")

# ═══════════════════════════════════════════════════════════════════════
print()
if FAILED:
    print("실패 %d 건: %s" % (len(FAILED), ", ".join(FAILED)))
    sys.exit(1)
print("전부 통과")
