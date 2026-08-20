# -*- coding: utf-8 -*-
"""업무현황판.xlsx 를 읽어서 업무 폴더를 만든다.

윈도우에서는 «폴더만들기.bat» 을 더블클릭하는 쪽이 편하고,
이 스크립트는 맥 · 리눅스에서 쓰거나 자동화에 끼워 넣을 때 씁니다.

    python3 tools/create_folders.py                      # 엑셀에 적힌 경로에 만든다
    python3 tools/create_folders.py --dry-run            # 만들지 않고 목록만 본다
    python3 tools/create_folders.py --base ~/작업폴더     # 경로를 따로 지정한다

폴더명을 만드는 규칙은 엑셀 수식과 똑같습니다
(tools/verify_workbook.py 가 두 결과가 같은지 확인합니다).
"""

import argparse
import datetime as dt
import os
import re
import sys

from openpyxl import load_workbook

SHEET_BOARD = "업무현황판"
SHEET_SUBS = "하위폴더"

CELL_BASE = "C2"        # 폴더생성경로
CELL_RULE = "C3"        # 폴더명 규칙
CELL_DFMT = "C4"        # 날짜 형식

ROW_FIRST, ROW_LAST = 6, 105
COL_DATE, COL_KIND, COL_NAME, COL_DEPT, COL_OWNER = 2, 3, 4, 5, 6

SUB_FIRST, SUB_LAST, SUB_COL = 6, 25, 3

ILLEGAL = '\\/:*?"<>|'          # 윈도우 폴더명에 쓸 수 없는 문자
MAX_PATH_WARN = 240

# 엑셀 날짜 서식 → 파이썬 strftime  (긴 것부터 바꿔야 한다)
_DFMT = [("yyyy", "%Y"), ("yy", "%y"), ("mmm", "%b"),
         ("mm", "%m"), ("dd", "%d"), ("m", "%m"), ("d", "%d")]


def excel_date_format(value, fmt):
    """엑셀 TEXT(날짜, 서식) 과 같은 결과를 낸다."""
    if isinstance(value, dt.datetime):
        value = value.date()
    if not isinstance(value, dt.date):
        # 날짜가 아니라 텍스트로 들어온 경우 — 날짜로 읽어 보고, 안 되면 그대로 둔다
        text = str(value).strip()
        for pattern in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%y-%m-%d"):
            try:
                value = dt.datetime.strptime(text, pattern).date()
                break
            except ValueError:
                continue
        else:
            return text

    out, rest = [], (fmt or "yymmdd")
    while rest:
        for token, py in _DFMT:
            if rest.startswith(token):
                out.append(value.strftime(py))
                rest = rest[len(token):]
                break
        else:
            out.append(rest[0])
            rest = rest[1:]
    return "".join(out)


def excel_trim(text):
    """엑셀 TRIM — 앞뒤 공백을 없애고 사이의 연속 공백은 하나로 줄인다."""
    return " ".join(text.split())


def build_folder_name(rule, dfmt, date, kind, name, dept, owner):
    """엑셀의 계산1~4 + 폴더명 열과 똑같은 순서로 폴더 이름을 만든다."""
    if not name:
        return ""

    # 계산1 — 규칙에 값 끼워넣기
    out = rule
    out = out.replace("{날짜}", excel_date_format(date, dfmt) if date else "")
    out = out.replace("{작업구분}", kind)
    out = out.replace("{작업명}", name)
    out = out.replace("{요청부서}", dept)
    out = out.replace("{의뢰자}", owner)

    # 계산2 — 폴더명에 못 쓰는 문자 제거
    for ch in ILLEGAL:
        out = out.replace(ch, "")

    # 계산3 — 빈 항목이 남긴 구분자 정리
    for _ in range(3):
        out = out.replace("__", "_")
    out = out.replace("[_", "[").replace("_]", "]")
    out = excel_trim(out)

    # 계산4 + 폴더명 — 앞뒤에 남은 _ 제거
    if out.startswith("_"):
        out = out[1:]
    if out.endswith("_"):
        out = out[:-1]
    return out


def cell_text(ws, row, col):
    v = ws.cell(row=row, column=col).value
    return "" if v is None else str(v).strip()


def read_plan(path, base_override=None):
    """엑셀에서 만들 폴더 목록을 뽑아낸다."""
    wb = load_workbook(path, data_only=False)
    if SHEET_BOARD not in wb.sheetnames:
        raise SystemExit("«%s» 시트를 찾을 수 없습니다: %s" % (SHEET_BOARD, path))
    ws = wb[SHEET_BOARD]

    base = base_override or str(ws[CELL_BASE].value or "").strip()
    rule = str(ws[CELL_RULE].value or "").strip()
    dfmt = str(ws[CELL_DFMT].value or "yymmdd").strip()
    if not base:
        raise SystemExit("폴더생성경로(%s)가 비어 있습니다." % CELL_BASE)
    if not rule:
        raise SystemExit("폴더명 규칙(%s)이 비어 있습니다." % CELL_RULE)

    subs = []
    if SHEET_SUBS in wb.sheetnames:
        sub_ws = wb[SHEET_SUBS]
        for r in range(SUB_FIRST, SUB_LAST + 1):
            name = cell_text(sub_ws, r, SUB_COL)
            if name:
                subs.append(name)

    jobs, seen = [], {}
    for r in range(ROW_FIRST, ROW_LAST + 1):
        name = cell_text(ws, r, COL_NAME)
        if not name:
            continue
        folder = build_folder_name(
            rule, dfmt,
            ws.cell(row=r, column=COL_DATE).value,
            cell_text(ws, r, COL_KIND), name,
            cell_text(ws, r, COL_DEPT), cell_text(ws, r, COL_OWNER),
        )
        if not folder:
            continue
        jobs.append({"row": r, "folder": folder,
                     "duplicate": folder.lower() in seen,
                     "first_row": seen.get(folder.lower())})
        seen.setdefault(folder.lower(), r)

    return {"base": base, "rule": rule, "dfmt": dfmt, "subs": subs, "jobs": jobs}


def join(base, *parts):
    """엑셀에 적힌 «\\» 구분자를 이 OS 의 구분자로 바꿔서 이어 붙인다."""
    pieces = []
    for part in parts:
        pieces.extend(p for p in re.split(r"[\\/]+", part) if p)
    return os.path.join(base.rstrip("\\/") or os.sep, *pieces) if pieces else base


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="업무현황판.xlsx 를 읽어서 업무 폴더를 만듭니다.")
    ap.add_argument("xlsx", nargs="?", default="업무현황판.xlsx",
                    help="엑셀 파일 경로 (기본값: 업무현황판.xlsx)")
    ap.add_argument("--base", help="폴더생성경로를 이 값으로 덮어씁니다")
    ap.add_argument("--dry-run", action="store_true",
                    help="실제로 만들지 않고 목록만 보여 줍니다")
    args = ap.parse_args(argv)

    plan = read_plan(args.xlsx, args.base)
    print("폴더생성경로 : %s" % plan["base"])
    print("폴더명 규칙  : %s   (날짜 %s)" % (plan["rule"], plan["dfmt"]))
    if plan["subs"]:
        print("하위 폴더    : %s" % ", ".join(plan["subs"]))
    print("만들 폴더    : %d 개%s" % (len(plan["jobs"]),
                                      "   [미리보기]" if args.dry_run else ""))
    print("-" * 70)

    made = skipped = 0
    warnings = []

    for job in plan["jobs"]:
        target = join(plan["base"], job["folder"])
        if job["duplicate"]:
            warnings.append("%d행: 폴더명이 %d행과 같습니다 — %s"
                            % (job["row"], job["first_row"], job["folder"]))
        if len(target) > MAX_PATH_WARN:
            warnings.append("%d행: 경로가 %d자로 너무 깁니다 — %s"
                            % (job["row"], len(target), job["folder"]))

        targets = [target] + [join(target, s) for s in plan["subs"]]
        exists = os.path.isdir(target)
        if args.dry_run:
            print("  %s %s" % ("[있음]" if exists else "[생성]", job["folder"]))
            continue

        try:
            for t in targets:
                os.makedirs(t, exist_ok=True)
        except OSError as e:
            warnings.append("%d행: 만들지 못했습니다 — %s (%s)"
                            % (job["row"], job["folder"], e))
            continue

        if exists:
            skipped += 1
        else:
            made += 1
            print("  [생성] %s" % job["folder"])

    print("-" * 70)
    if args.dry_run:
        print("미리보기라서 아무것도 만들지 않았습니다.")
    else:
        print("새로 만든 폴더 %d 개 · 이미 있어서 건너뛴 폴더 %d 개" % (made, skipped))

    if warnings:
        print()
        print("확인해 주세요 (%d 건)" % len(warnings))
        for w in warnings:
            print("  ! %s" % w)
    return 0


if __name__ == "__main__":
    sys.exit(main())
