# -*- coding: utf-8 -*-
"""app/업무폴더생성기.html 을 실제 Chromium 에서 띄워 확인한다.

    python3 -m unittest tools.test_app -v
"""

import json
import os
import sys
import unittest
from pathlib import Path

from playwright.sync_api import sync_playwright

APP = (Path(__file__).resolve().parent.parent / "app" / "업무폴더생성기.html").as_uri()

# 이 환경에는 크로미움이 미리 깔려 있고 playwright 가 기대하는 빌드 번호와 다르다.
CHROME = "/opt/pw-browsers/chromium"
LAUNCH = {"executable_path": CHROME} if os.path.exists(CHROME) else {}

RULE = "[{날짜}_{작업구분}]{작업명}_{요청부서}_{의뢰자}"


class 앱동작(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls._pw = sync_playwright().start()
        cls.browser = cls._pw.chromium.launch(**LAUNCH)

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls._pw.stop()

    def setUp(self):
        self.errors = []
        self.page = self.browser.new_page()
        self.page.on("pageerror", lambda e: self.errors.append(str(e)))
        self.page.on("console", lambda m: self.errors.append(m.text)
                     if m.type == "error" else None)
        self.page.goto(APP)
        self.addCleanup(self.page.close)

    def name(self, date, kind, job, dept, owner, rule=RULE, dfmt="yymmdd"):
        return self.page.evaluate(
            "a => WFC.buildFolderName(a.rule, a.dfmt, a.job)",
            {"rule": rule, "dfmt": dfmt,
             "job": {"date": date, "kind": kind, "name": job,
                     "dept": dept, "owner": owner}})

    # ── 폴더명 규칙 : 파이썬/엑셀 테스트와 같은 기대값 ────────────────
    def test_영상과_똑같은_폴더명(self):
        self.assertEqual(
            self.name("2022-11-17", "Youtube",
                      "남양주 카페 추천 쇼츠 영상 제작", "영상제작실", "황윤경"),
            "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")

    def test_금지문자는_지운다(self):
        self.assertEqual(
            self.name("2022-12-15", "Banner",
                      'A/B*테스트?용:배너<시안>|1"차', "디자인팀", "김철수"),
            "[221215_Banner]AB테스트용배너시안1차_디자인팀_김철수")

    def test_날짜가_없으면_대괄호_옆_밑줄도_없앤다(self):
        self.assertEqual(self.name("", "Report", "날짜 없는 작업", "UX팀", "홍길동"),
                         "[Report]날짜 없는 작업_UX팀_홍길동")

    def test_작업구분이_없으면_닫는_대괄호_앞_밑줄도_없앤다(self):
        self.assertEqual(self.name("2022-12-05", "", "구분 없는 작업", "UX팀", "홍길동"),
                         "[221205]구분 없는 작업_UX팀_홍길동")

    def test_뒤쪽_항목이_비면_밑줄이_남지_않는다(self):
        self.assertEqual(self.name("2022-12-05", "SEO", "의뢰자 없음", "마케팅팀", ""),
                         "[221205_SEO]의뢰자 없음_마케팅팀")
        self.assertEqual(self.name("2022-12-05", "SEO", "부서도 없음", "", ""),
                         "[221205_SEO]부서도 없음")

    def test_작업명이_비면_만들지_않는다(self):
        self.assertEqual(self.name("2022-12-05", "SEO", "", "UX팀", "홍길동"), "")

    def test_날짜형식(self):
        for fmt, want in (("yyyy-mm-dd", "[2022-11-17_Youtube]작업_실_나"),
                          ("yyyymmdd", "[20221117_Youtube]작업_실_나"),
                          ("mmdd", "[1117_Youtube]작업_실_나"),
                          ("yy.mm.dd", "[22.11.17_Youtube]작업_실_나")):
            self.assertEqual(self.name("2022-11-17", "Youtube", "작업", "실", "나",
                                       dfmt=fmt), want, fmt)

    def test_규칙변경(self):
        self.assertEqual(
            self.name("2022-11-17", "Youtube", "쇼츠 제작", "영상제작실", "황윤경",
                      rule="{날짜}_{요청부서}_{작업명}"),
            "221117_영상제작실_쇼츠 제작")

    def test_날짜가_아닌_텍스트는_그대로(self):
        self.assertEqual(self.name("미정", "Youtube", "작업", "실", "나"),
                         "[미정_Youtube]작업_실_나")

    def test_여러_날짜_표기를_알아본다(self):
        for text in ("2022-11-17", "2022/11/17", "2022.11.17", "20221117", "22-11-17"):
            self.assertEqual(self.name(text, "Youtube", "작업", "실", "나"),
                             "[221117_Youtube]작업_실_나", text)

    def test_공백정리(self):
        self.assertEqual(self.name("2022-12-05", "SEO", "공백   많은    작업", "팀", "나"),
                         "[221205_SEO]공백 많은 작업_팀_나")

    # ── 화면 동작 ─────────────────────────────────────────────────
    def test_처음_열면_예시_3줄이_보인다(self):
        self.assertEqual(self.page.locator("#rows tr").count(), 3)
        self.assertIn("[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경",
                      self.page.locator("#rows tr").first.inner_text())
        self.assertIn("만들 폴더 3 개", self.page.locator("#count").inner_text())

    def test_입력하면_미리보기가_바로_바뀐다(self):
        box = self.page.locator('#rows input[data-row="0"][data-field="name"]')
        box.fill("새 작업 이름")
        self.assertIn("[221117_Youtube]새 작업 이름_영상제작실_황윤경",
                      self.page.locator("#rows tr").first.inner_text())

    def test_줄_추가와_삭제(self):
        self.page.click("#btnAdd")
        self.assertEqual(self.page.locator("#rows tr").count(), 4)
        self.page.locator("#rows .del").first.click()
        self.assertEqual(self.page.locator("#rows tr").count(), 3)

    def test_이름이_겹치면_경고한다(self):
        # 2번째 줄을 1번째와 똑같이 만든다
        for f, v in (("date", "2022-11-17"), ("kind", "Youtube"),
                     ("name", "남양주 카페 추천 쇼츠 영상 제작"),
                     ("dept", "영상제작실"), ("owner", "황윤경")):
            self.page.locator('#rows input[data-row="1"][data-field="%s"]' % f).fill(v)
        second = self.page.locator("#rows tr").nth(1)
        self.assertIn("이름 중복", second.inner_text())
        self.assertIn("bad", second.get_attribute("class") or "")
        self.assertIn("확인 필요 1 건", self.page.locator("#count").inner_text())

    def test_날짜가_비면_경고한다(self):
        self.page.locator('#rows input[data-row="0"][data-field="date"]').fill("")
        self.assertIn("날짜 없음", self.page.locator("#rows tr").first.inner_text())

    def test_엑셀에서_붙여넣기(self):
        self.page.click("#btnPaste")
        self.page.fill("#pasteBox",
                       "날짜\t작업구분\t작업명\t요청부서\t의뢰자\n"
                       "2022-12-20\tGuide\t2023 웹사이트 리뉴얼 디자인 가이드 제작\t디자인팀\t노도송\n"
                       "2022-12-07\tInstagram\t크리스마스 데이트 코스 콘텐츠 배포\t마케팅팀\t도륜성\n")
        self.page.click("#pasteOk")
        text = self.page.locator("#rows").inner_text()
        self.assertIn("[221220_Guide]2023 웹사이트 리뉴얼 디자인 가이드 제작_디자인팀_노도송", text)
        self.assertIn("[221207_Instagram]크리스마스 데이트 코스 콘텐츠 배포_마케팅팀_도륜성", text)
        # 머리글 줄은 걸러지고, 기존 3줄 + 2줄 = 5줄
        self.assertEqual(self.page.locator("#rows tr").count(), 5)

    def test_하위폴더를_넣으면_bat_에_따라붙는다(self):
        for v in ("01_기획", "03_작업파일\\원본"):
            self.page.fill("#subInput", v)
            self.page.press("#subInput", "Enter")
        self.assertEqual(self.page.locator("#subList .chip").count(), 2)

        bat = self.page.evaluate("WFC.batText()")
        job = ("C:\\Users\\사용자\\Desktop\\작업폴더\\"
               "[221117_Youtube]남양주 카페 추천 쇼츠 영상 제작_영상제작실_황윤경")
        # 업무 폴더와 하위 폴더가 mkdir 한 줄의 인자로 나란히 들어간다
        self.assertIn('mkdir "%s" "%s\\01_기획" "%s\\03_작업파일\\원본"'
                      % (job, job, job), bat)
        self.assertTrue(bat.startswith("@echo off"))
        self.assertIn("pause", bat)
        self.assertEqual(bat.count("mkdir "), 3)     # 세 줄이면 세 개

    def test_입력이_새로고침_후에도_남는다(self):
        self.page.locator('#rows input[data-row="0"][data-field="name"]').fill("저장 확인용")
        self.page.reload()
        self.assertEqual(
            self.page.locator('#rows input[data-row="0"][data-field="name"]').input_value(),
            "저장 확인용")

    # ── 저장 위치 ─────────────────────────────────────────────────
    def test_저장_위치는_처음에_고르지_않음(self):
        self.assertEqual(self.page.locator("#destName").inner_text(), "고르지 않음")
        self.assertFalse(self.page.locator("#btnPickClear").is_visible())
        self.assertIsNone(self.page.evaluate("WFC.dest"))

    # ── 하위 폴더 ─────────────────────────────────────────────────
    def test_하위폴더에_전체경로를_넣으면_마지막_이름만_쓴다(self):
        self.page.fill("#subInput", "C:\\Users\\sain3\\OneDrive\\사진\\test\\01_기획")
        self.page.press("#subInput", "Enter")
        self.assertEqual(self.page.locator("#subList .chip").count(), 1)
        self.assertIn("01_기획", self.page.locator("#subList .chip").inner_text())
        self.assertIn("이름", self.page.locator("#log").inner_text())
        self.assertEqual(self.page.evaluate("WFC.state.subs"), ["01_기획"])

    def test_2단계_하위폴더는_그대로_둔다(self):
        self.page.fill("#subInput", "03_작업파일\\원본")
        self.page.press("#subInput", "Enter")
        self.assertEqual(self.page.evaluate("WFC.state.subs"), ["03_작업파일\\원본"])

    # ── 명령 복사 ─────────────────────────────────────────────────
    def test_명령_복사는_안내를_보여_준다(self):
        self.page.click("#btnBat")
        self.page.wait_for_function(
            "document.getElementById('log').textContent.includes('메모장')", timeout=8000)
        log = self.page.locator("#log").inner_text()
        self.assertIn("메모장", log)
        self.assertIn("폴더생성.bat", log)
        self.assertIn("UTF-8", log)
        self.assertIn("윈도우가 인터넷에서 받은 .bat 을 막습니다", log)
        self.assertIn("만들 폴더 : 3 개", log)

    def test_내려받기_버튼은_없어졌다(self):
        self.assertIn("명령 복사", self.page.locator("#btnBat").inner_text())

    def test_자바스크립트_오류가_없다(self):
        self.page.click("#btnAdd")
        self.page.click("#btnToday")
        self.page.click("#btnBat")
        self.page.click("#btnPick")          # 창은 못 뜨지만 오류는 없어야 한다
        self.page.evaluate("WFC.batText()")
        self.page.wait_for_timeout(2000)     # 비동기 처리가 끝날 때까지
        self.assertEqual(self.errors, [])


class 저장위치기억(unittest.TestCase):
    """고른 폴더가 새로고침 뒤에도 남는지 — 진짜 디렉터리 핸들로 확인한다.

    file:// 에서는 OPFS(navigator.storage.getDirectory)가 막혀 있어
    진짜 핸들을 만들 수 없다. 이 테스트만 로컬 HTTP 서버로 띄운다.
    """

    @classmethod
    def setUpClass(cls):
        import functools
        import http.server
        import threading

        root = str(Path(__file__).resolve().parent.parent / "app")
        handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=root)
        cls.httpd = http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler)
        cls.url = "http://127.0.0.1:%d/%s" % (
            cls.httpd.server_address[1], "업무폴더생성기.html")
        threading.Thread(target=cls.httpd.serve_forever, daemon=True).start()

        cls._pw = sync_playwright().start()
        cls.browser = cls._pw.chromium.launch(**LAUNCH)

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls._pw.stop()
        cls.httpd.shutdown()

    def test_진짜_폴더핸들이_새로고침_뒤에도_남는다(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.goto(self.url)

        # 폴더 선택 창은 띄울 수 없으므로 OPFS 로 진짜 핸들을 하나 만들어 넣는다
        name = page.evaluate("""async () => {
            const root = await navigator.storage.getDirectory();
            const h = await root.getDirectoryHandle('기억테스트', {create:true});
            await WFC.putHandle(h);
            const back = await WFC.getHandle();
            return [back && back.name, back instanceof FileSystemDirectoryHandle];
        }""")
        self.assertEqual(name, ["기억테스트", True])

        page.reload()
        page.wait_for_function("WFC.dest !== null", timeout=5000)
        self.assertEqual(page.locator("#destName").inner_text(), "기억테스트")
        self.assertTrue(page.locator("#btnPickClear").is_visible())

        page.click("#btnPickClear")
        page.wait_for_function("WFC.dest === null", timeout=5000)
        self.assertEqual(page.locator("#destName").inner_text(), "고르지 않음")

        page.reload()                       # 지운 것도 유지되는지
        page.wait_for_timeout(300)
        self.assertEqual(page.locator("#destName").inner_text(), "고르지 않음")


class 브라우저기능(unittest.TestCase):

    def test_폴더_직접_만들기_지원_여부를_보고한다(self):
        with sync_playwright() as pw:
            b = pw.chromium.launch(**LAUNCH)
            p = b.new_page()
            p.goto(APP)
            can = p.evaluate("typeof window.showDirectoryPicker === 'function'")
            note = p.locator("#modeNote").inner_text()
            label = p.locator("#btnRun").inner_text()
            print("\n    showDirectoryPicker 사용 가능 : %s" % can)
            print("    버튼 문구 : %s" % label)
            # 지원 여부와 상관없이 안내 문구와 버튼이 짝이 맞아야 한다
            if can:
                self.assertIn("폴더 만들기", label)
                self.assertIn("기억합니다", note)
                self.assertTrue(p.locator("#destField").is_visible())
            else:
                self.assertIn("명령 복사", label)
                self.assertIn("폴더를 직접 만드는 기능이 없습니다", note)
                self.assertFalse(p.locator("#destField").is_visible())
            b.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
