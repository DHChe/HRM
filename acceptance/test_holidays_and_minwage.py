# /// script
# requires-python = ">=3.10"
# dependencies = ["docxtpl==0.20.2", "openpyxl==3.1.5", "pyyaml==6.0.3"]
# ///
"""완료 확인 테스트: 이것이 모두 통과하면 작업이 끝난 것이다.

사용자처럼 프로그램을 실행하고, 나온 점검표와 메일만 본다.
실행: uv run acceptance/test_holidays_and_minwage.py
"""
import re, subprocess, sys, tempfile, unittest
from pathlib import Path

import yaml

스킬 = Path(__file__).resolve().parent.parent / ".claude/skills/hr-onoffboarding-docs"


def 읽기(이름):
    return yaml.load((스킬 / "examples" / 이름).read_text("utf-8"), Loader=yaml.BaseLoader)


class 완료확인(unittest.TestCase):
    maxDiff = None

    def 실행(self, 일, 입력):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        d = Path(t.name)
        (d / "입력.yaml").write_text(yaml.safe_dump(입력, allow_unicode=True), "utf-8")
        r = subprocess.run([sys.executable, str(스킬 / "scripts/onoff.py"), 일, "--회사", str(스킬 / "examples/회사.yaml"),
                            "--입력", str(d / "입력.yaml"), "--명부", str(d / "명부.xlsx"), "--출력", str(d / "결과")],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        return {p.name: p.read_text("utf-8") for p in (d / "결과").iterdir() if p.suffix in (".md", ".txt")}

    def 입사(self, 입사일):
        입력 = 읽기("입사.yaml")
        입력["계약"].update(계약일=입사일, 입사일=입사일)
        return self.실행("입사", 입력)["점검표.md"]

    def 퇴사(self, 마지막날, 이직확인서요청일=""):
        입력 = 읽기("퇴사.yaml")
        입력["퇴사"].update(마지막재직일=마지막날, 이직확인서요청일=이직확인서요청일, 사용증명서={"청구일": "", "항목": []})
        return self.실행("퇴사", 입력)

    def 기한(self, 점검표, 할일):
        날짜 = re.findall(rf"^\| (\S+) \| {할일}", 점검표, re.M)
        self.assertEqual(len(날짜), 1, 점검표)
        return 날짜[0]

    # ---- 기대하는 날: 입사. 법정 마감일이 아니라 쉬는 날을 피해 앞당긴 날이다 ----
    def test_입사_기한(self):
        for 입사일, 할일, 정답, 까닭 in (
            ("2027-01-26", "건강보험", "2027-02-05(금)", "14일째인 2/8(월)은 설 연휴"),
            ("2027-01-27", "건강보험", "2027-02-05(금)", "14일째인 2/9(화)는 설 대체공휴일"),
            ("2027-01-28", "건강보험", "2027-02-10(수)", "14일째인 2/10(수)은 평일이라 그대로"),
            ("2027-08-02", "국민연금", "2027-09-13(월)", "다음 달 15일은 추석, 14일은 추석 연휴"),
            ("2027-09-28", "건강보험", "2027-10-08(금)", "14일째인 10/11(월)은 한글날 대체공휴일"),
            ("2026-12-21", "건강보험", "2026-12-31(목)", "1/3(일)에서 금요일로 당기면 그날도 새해 첫날"),
        ):
            with self.subTest(입사일=입사일, 까닭=까닭):
                self.assertEqual(self.기한(self.입사(입사일), 할일), 정답)

    # ---- 기대하는 날: 퇴사 ----
    def test_퇴사_기한(self):
        for 마지막날, 요청일, 할일, 정답, 까닭 in (
            ("2027-04-21", "", "마지막 급여", "2027-05-04(화)", "14일 뒤인 5/5(수)는 어린이날"),
            ("2027-01-26", "", "건강보험", "2027-02-05(금)", "14일 뒤인 2/9(화)는 설 대체공휴일"),
            ("2027-04-21", "2027-05-04", "이직확인서", "2027-05-12(수)", "10일째인 5/13(목)은 부처님오신날"),
        ):
            with self.subTest(마지막날=마지막날, 까닭=까닭):
                self.assertEqual(self.기한(self.퇴사(마지막날, 요청일)["점검표.md"], 할일), 정답)

    def test_퇴사_메일의_지급일도_점검표와_같다(self):
        self.assertIn("2027년 5월 4일", self.퇴사("2027-04-21")["퇴사안내메일.txt"])

    def test_서류_보관일은_당기지_않는다(self):
        # 2030-04-21은 일요일이다. 일찍 버리면 안 되므로 그대로 둔다.
        self.assertEqual(self.기한(self.퇴사("2027-04-21")["점검표.md"], "이날까지 근로자명부"), "2030-04-21(일)")

    # ---- 안내 문구 ----
    def test_점검표가_공휴일도_피했다고_말한다(self):
        s = self.입사("2027-03-08")
        self.assertNotIn("공휴일은 반영하지 않았습니다", s)
        self.assertRegex(s, "주말이나 공휴일이면 앞선 평일로")
        self.assertIn("법정 마감일이 아니라", s)

    def test_공휴일을_모르는_해는_확인하라고_알린다(self):
        self.assertRegex(self.입사("2028-01-10"), r"- \[ \] 2028년 공휴일")

    def test_아는_해에는_필요_없는_확인을_띄우지_않는다(self):
        self.assertNotRegex(self.입사("2027-03-08"), r"- \[ \] \d{4}년 공휴일")
        self.assertNotRegex(self.퇴사("2027-04-21")["점검표.md"], r"- \[ \] \d{4}년 공휴일")

    # ---- 최저임금 ----
    def test_2027년_최저임금은_정부_자료로_확인했다(self):
        값 = yaml.safe_load((스킬 / "rules.yaml").read_text("utf-8"))["최저임금"]["2027"]
        self.assertEqual((값["시간급"], 값["확인"]), (10700, "원문"))
        self.assertIn("moel.go.kr/news/enews/report/enewsView.do?news_seq=19744", 값["출처"])


if __name__ == "__main__":
    unittest.main()
