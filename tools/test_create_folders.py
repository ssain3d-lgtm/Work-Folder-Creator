# -*- coding: utf-8 -*-
"""create_folders.py 테스트.

    python3 -m unittest discover -s tools -p "test_*.py" -v
"""

import datetime as dt
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook

import create_folders as cf

XLSX = Path(__file__).resolve().parent.parent / "업무현황판.xlsx"

RULE = "[{날짜}_{작업구분}]{작업명}_{요청부서}_{의뢰자}"


def name(date, kind, job, dept, owner, rule=RULE, dfmt="yymmdd"):
    return cf.build_folder_name(rule, dfmt, date, kind, job, dept, owner)


class 폴더명규칙(unittest.TestCase):

    def test_영상과_똑같은_폴더명(self):
        self.assertEqual(
            name(dt.date(2022, 11, 17), "Youtube",
                 "남양주 카페 추천 쇼츠 영상 제작", "영상제작실", "황윤경"),
            "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")

    def test_금지문자는_지운다(self):
        self.assertEqual(
            name(dt.date(2022, 12, 15), "Banner",
                 'A/B*테스트?용:배너<시안>|1"차', "디자인팀", "김철수"),
            "[221215_Banner]AB테스트용배너시안1차_디자인팀_김철수")

    def test_날짜가_없으면_대괄호_옆_밑줄도_없앤다(self):
        self.assertEqual(
            name(None, "Report", "날짜 없는 작업", "UX팀", "홍길동"),
            "[Report]날짜 없는 작업_UX팀_홍길동")

    def test_작업구분이_없으면_닫는_대괄호_앞_밑줄도_없앤다(self):
        self.assertEqual(
            name(dt.date(2022, 12, 5), "", "구분 없는 작업", "UX팀", "홍길동"),
            "[221205]구분 없는 작업_UX팀_홍길동")

    def test_뒤쪽_항목이_비면_밑줄이_남지_않는다(self):
        self.assertEqual(
            name(dt.date(2022, 12, 5), "SEO", "의뢰자 없는 작업", "마케팅팀", ""),
            "[221205_SEO]의뢰자 없는 작업_마케팅팀")
        self.assertEqual(
            name(dt.date(2022, 12, 5), "SEO", "부서도 의뢰자도 없음", "", ""),
            "[221205_SEO]부서도 의뢰자도 없음")

    def test_작업명이_비면_만들지_않는다(self):
        self.assertEqual(name(dt.date(2022, 12, 5), "SEO", "", "UX팀", "홍길동"), "")

    def test_날짜형식을_바꿀_수_있다(self):
        d = dt.date(2022, 11, 17)
        self.assertEqual(name(d, "Youtube", "작업", "실", "나", dfmt="yyyy-mm-dd"),
                         "[2022-11-17_Youtube]작업_실_나")
        self.assertEqual(name(d, "Youtube", "작업", "실", "나", dfmt="yyyymmdd"),
                         "[20221117_Youtube]작업_실_나")
        self.assertEqual(name(d, "Youtube", "작업", "실", "나", dfmt="mmdd"),
                         "[1117_Youtube]작업_실_나")

    def test_규칙을_바꿀_수_있다(self):
        self.assertEqual(
            name(dt.date(2022, 11, 17), "Youtube", "쇼츠 제작", "영상제작실", "황윤경",
                 rule="{날짜}_{요청부서}_{작업명}"),
            "221117_영상제작실_쇼츠 제작")

    def test_텍스트로_붙여넣은_날짜도_알아본다(self):
        self.assertEqual(
            name("2022-11-17", "Youtube", "작업", "실", "나"),
            "[221117_Youtube]작업_실_나")

    def test_날짜가_아닌_텍스트는_그대로_쓴다(self):
        self.assertEqual(
            name("미정", "Youtube", "작업", "실", "나"),
            "[미정_Youtube]작업_실_나")

    def test_공백은_엑셀_TRIM_처럼_정리한다(self):
        self.assertEqual(
            name(dt.date(2022, 12, 5), "SEO", "공백    많은     작업", "팀", "나"),
            "[221205_SEO]공백 많은 작업_팀_나")


class 실제로_폴더를_만든다(unittest.TestCase):

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)

    def test_엑셀_그대로_15개를_만든다(self):
        cf.main([str(XLSX), "--base", self.tmp])
        made = sorted(os.listdir(self.tmp))
        self.assertEqual(len(made), 15)
        self.assertIn(
            "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경", made)
        self.assertIn(
            "[221205_Keywords]12월 1주차 콘텐츠 키워드 최신화 작업_마케팅팀_표진율", made)

    def test_두_번_돌려도_안전하다(self):
        cf.main([str(XLSX), "--base", self.tmp])
        target = os.path.join(
            self.tmp, "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")
        keep = os.path.join(target, "작업중.txt")
        with open(keep, "w", encoding="utf-8") as f:
            f.write("이 파일은 지워지면 안 됩니다")

        cf.main([str(XLSX), "--base", self.tmp])          # 다시 실행
        self.assertEqual(len(os.listdir(self.tmp)), 15)
        self.assertTrue(os.path.isfile(keep), "기존 파일이 사라졌습니다")

    def test_미리보기는_아무것도_만들지_않는다(self):
        cf.main([str(XLSX), "--base", self.tmp, "--dry-run"])
        self.assertEqual(os.listdir(self.tmp), [])

    def test_하위폴더까지_만든다(self):
        wb = load_workbook(XLSX)
        sub = wb["하위폴더"]
        sub["C6"] = "01_기획"
        sub["C7"] = "02_참고자료"
        sub["C9"] = "03_작업파일\\원본"          # 중간을 비우고 2단계 하위 폴더
        edited = os.path.join(self.tmp, "판.xlsx")
        wb.save(edited)

        out = os.path.join(self.tmp, "out")
        cf.main([edited, "--base", out])

        job = os.path.join(
            out, "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")
        self.assertTrue(os.path.isdir(os.path.join(job, "01_기획")))
        self.assertTrue(os.path.isdir(os.path.join(job, "02_참고자료")))
        self.assertTrue(os.path.isdir(os.path.join(job, "03_작업파일", "원본")))
        self.assertEqual(sorted(os.listdir(job)), ["01_기획", "02_참고자료", "03_작업파일"])

    def test_이름이_겹치면_알려_준다(self):
        wb = load_workbook(XLSX)
        ws = wb["업무현황판"]
        for col, v in ((2, dt.date(2022, 11, 17)), (3, "Youtube"),
                       (4, "남양주 카페 추천 쇼츠 영상 제작"),
                       (5, "영상제작실"), (6, "황윤경")):
            ws.cell(row=30, column=col, value=v)          # 16행과 똑같이
        edited = os.path.join(self.tmp, "판.xlsx")
        wb.save(edited)

        plan = cf.read_plan(edited, self.tmp)
        dups = [j for j in plan["jobs"] if j["duplicate"]]
        self.assertEqual(len(dups), 1)
        self.assertEqual(dups[0]["first_row"], 16)


class 엑셀_수식과_결과가_같은가(unittest.TestCase):
    """파이썬 구현과 엑셀 수식이 갈라지지 않았는지 대조한다."""

    def test_15줄_모두_엑셀_계산값과_일치(self):
        try:
            import logging

            import formulas
        except ImportError:
            self.skipTest("formulas 패키지가 없어 건너뜁니다")
        logging.disable(logging.WARNING)

        sol = formulas.ExcelModel().loads(str(XLSX)).finish().calculate()

        def excel(ref):
            v = sol.get("'[%s]업무현황판'!%s" % (XLSX.name, ref))
            try:
                v = v.value[0, 0]
            except Exception:
                pass
            return v

        plan = cf.read_plan(XLSX)
        self.assertEqual(len(plan["jobs"]), 15)
        for job in plan["jobs"]:
            self.assertEqual(job["folder"], excel("H%d" % job["row"]),
                             "%d행에서 파이썬과 엑셀 결과가 다릅니다" % job["row"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
