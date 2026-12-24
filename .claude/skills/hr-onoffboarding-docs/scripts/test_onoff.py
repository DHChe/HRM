# /// script
# requires-python = ">=3.10"
# dependencies = ["docxtpl==0.20.2", "openpyxl==3.1.5", "pyyaml==6.0.3"]
# ///
"""실행: uv run scripts/test_onoff.py"""
import copy, sys, tempfile, unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import onoff
import yaml
from docx import Document
from openpyxl import load_workbook

EX = onoff.HERE / "examples"
읽기 = lambda n: yaml.load((EX / n).read_text("utf-8"), Loader=yaml.BaseLoader)


class 시험(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory()
        self.d = Path(self.t.name)
        self.회사, self.입사, self.퇴사 = 읽기("회사.yaml"), 읽기("입사.yaml"), 읽기("퇴사.yaml")

    def tearDown(self):
        self.t.cleanup()

    def run_(self, 일):
        for k, v in (("회사", self.회사), ("입력", self.입사 if 일 == "입사" else self.퇴사)):
            (self.d / f"{k}.yaml").write_text(yaml.safe_dump(v, allow_unicode=True), "utf-8")
        self.out = self.d / 일
        code = onoff.main([일, "--회사", str(self.d / "회사.yaml"), "--입력", str(self.d / "입력.yaml"),
                           "--명부", str(self.d / "명부.xlsx"), "--출력", str(self.out)])
        p = self.out / "점검표.md"
        return code, p.read_text("utf-8") if p.exists() else ""

    def 막힘(self, 일, 문구):
        code, s = self.run_(일)
        self.assertEqual(code, 2, s)
        self.assertIn(문구, s)
        self.assertEqual([x.name for x in self.out.iterdir()], ["점검표.md"])
        self.assertFalse((self.d / "명부.xlsx").exists())

    def 계약서(self):
        doc = Document(self.out / "근로계약서.docx")
        return "\n".join([p.text for p in doc.paragraphs] + [c.text for t in doc.tables for r in t.rows for c in r.cells])

    def 정산(self):
        return {r[0]: r[1] for r in load_workbook(self.out / "정산_검산.xlsx").active.iter_rows(values_only=True)}

    # 입사
    def test_정상_입사와_법정항목(self):
        code, s = self.run_("입사")
        self.assertEqual(code, 0, s)
        t = self.계약서()
        for x in ("2,800,000원", "3,000,000원", "월 209시간분", "월·화·수·목·금요일", "12:00-13:00", "매주 일요일",
                  "연차유급휴가는 근로기준법에서 정하는 바에 따른다.", "근무장소", "매월 말일", "40시간", "8. 특약사항", "9. 그 밖의 사항"):
            self.assertIn(x, t)
        self.assertNotIn("{", t)
        self.assertIn("2027-01-15(금) | 건강보험", s)   # 17일은 일요일이라 금요일로 당긴다
        self.assertIn("2027-02-15(월) | 국민연금", s)

    def test_최저임금_경계(self):
        self.입사["임금"]["수당"] = []
        self.입사["임금"]["기본급"] = "2236300"
        self.assertEqual(self.run_("입사")[0], 0)
        self.d = Path(tempfile.mkdtemp(dir=self.t.name))
        self.입사["임금"]["기본급"] = "2236299"
        self.막힘("입사", "2027년 최저임금")

    def test_해를_넘기는_계약은_다음해_최저임금도_본다(self):
        self.입사["임금"].update(기본급="2160000", 수당=[])
        self.입사["계약"].update(입사일="2026-12-28", 계약일="2026-12-24")
        self.막힘("입사", "2027년 최저임금")

    def test_수습_감액(self):
        self.입사["임금"].update(기본급="2236300", 수당=[])
        self.입사["계약"]["수습임금비율"] = "0.9"
        self.assertEqual(self.run_("입사")[0], 0)
        for 바꿈 in ({"단순노무": "예"}, {"수습개월": "4"}, {"형태": "기간제", "종료일": "2027-12-31"}):
            with self.subTest(바꿈):
                원래 = copy.deepcopy(self.입사)
                self.d = Path(tempfile.mkdtemp(dir=self.t.name))
                self.입사["계약"].update(바꿈)
                self.막힘("입사", "수습 임금")
                self.입사 = 원래

    def test_휴게_부족(self):
        self.입사["근무"]["휴게"] = ["12:00-12:30"]
        self.막힘("입사", "제54조")

    def test_기간제_2년(self):
        self.입사["계약"].update(형태="기간제", 종료일="2029-01-03")
        self.assertEqual(self.run_("입사")[0], 0)
        self.d = Path(tempfile.mkdtemp(dir=self.t.name))
        self.입사["계약"]["종료일"] = "2029-01-04"
        self.막힘("입사", "2년을 넘습니다")

    def test_미성년과_빈값(self):
        self.입사["직원"]["생년월일"] = "2009-01-05"
        self.입사["계약"]["업무"] = ""
        self.막힘("입사", "만 18세 미만")
        self.assertIn("계약.업무: 값이 없습니다", (self.out / "점검표.md").read_text("utf-8"))

    def test_주민등록번호는_읽지_않는다(self):
        self.입사["직원"]["이력"] = "960520-1234567"
        self.assertEqual(self.run_("입사")[0], 3)
        self.assertFalse(self.out.exists())

    def test_고정연장수당_부족(self):
        self.입사["임금"]["수당"] = [{"이름": "고정연장수당", "금액": "100000", "고정연장시간": "10"}]
        self.막힘("입사", "10시간분이면")

    def test_단시간과_초단시간(self):
        self.입사["근무"].update(요일=["월", "수"], 시작="10:00", 종료="17:00", 휴게=["12:00-13:00"])
        self.입사["임금"].update(단위="시간", 기본급="11000", 수당=[])
        code, s = self.run_("입사")
        self.assertEqual(code, 0, s)
        self.assertIn("주 15시간 미만이라", s)
        self.assertIn("유급 주휴일을 적용하지 않는다", self.계약서())

    def test_5명_미만_문구(self):
        self.회사["상시근로자수"] = "4"
        self.assertEqual(self.run_("입사")[0], 0)
        self.assertIn("5명 미만인 동안 법정 연차유급휴가를 적용하지 않는다", self.계약서())

    # 특약
    def test_특약이_없으면_칸도_없다(self):
        self.입사["특약"] = ""
        code, s = self.run_("입사")
        self.assertEqual(code, 0, s)
        self.assertNotIn("특약사항", self.계약서())
        self.assertIn("8. 그 밖의 사항", self.계약서())
        self.assertIn("본채용을 거부할 근거로 부족", s)

    def test_모든_특약을_넣을_수_있다(self):
        self.입사["특약"]["고르기"] = list(onoff.CLAUSES["특약"])
        code, s = self.run_("입사")
        self.assertEqual(code, 0, s)
        for x in onoff.CLAUSES["특약"].values():
            self.assertIn(x["제목"], self.계약서())

    def test_별도약정은_계약서에_넣지_않는다(self):
        for k in onoff.CLAUSES["별도약정"]:
            with self.subTest(k):
                self.입사["특약"]["고르기"] = [k]
                self.막힘("입사", "계약서에 넣지 않습니다")

    def test_위험한_직접_특약(self):
        for 글, 근거 in (("1년 안에 퇴사하면 100만원을 배상한다.", "제20조"), ("결혼하면 퇴직한다.", "제11조"),
                       ("월급에 퇴직금을 포함한다. 퇴직금은 급여에 포함된다.", "2007다90760"),
                       ("기물 파손 비용은 급여에서 공제한다.", "제43조"), ("연장수당을 청구하지 않는다.", "제15조")):
            with self.subTest(글):
                self.입사["특약"] = {"직접쓰기": [{"제목": "시험", "내용": 글}]}
                self.막힘("입사", 근거)

    def test_괜찮은_직접_특약(self):
        self.입사["특약"] = {"직접쓰기": [{"제목": "재택근무", "내용": "매주 금요일은 재택근무로 한다."}]}
        code, s = self.run_("입사")
        self.assertEqual(code, 0, s)
        self.assertIn("매주 금요일은 재택근무로 한다.", self.계약서())

    # 명부
    def test_명부가_퇴사로_이어지고_사람이_더한_열을_지킨다(self):
        self.run_("입사")
        p = self.d / "명부.xlsx"
        wb = load_workbook(p)
        wb.active.cell(1, 20, "메모"); wb.active.cell(2, 20, "지키기")
        wb.save(p)
        self.퇴사["직원"] = {"사번": "0012"}
        self.퇴사["퇴사"].update(마지막재직일="2028-01-03", 이직확인서요청일="", 사용증명서={"청구일": "", "항목": []})
        code, s = self.run_("퇴사")
        self.assertEqual(code, 0, s)
        ws = load_workbook(p).active
        self.assertEqual((ws.max_row, ws.cell(2, 1).value, ws.cell(2, 15).value, ws.cell(2, 20).value), (2, "0012", "2028-01-03", "지키기"))
        self.assertIn("퇴직금(세전)", self.정산())   # 정확히 1년 근무

    def test_빈칸과_수식_글자(self):
        self.입사["직원"]["이력"] = "=1+1"
        self.run_("입사")
        cell = load_workbook(self.d / "명부.xlsx").active
        self.assertIsNone(cell.cell(2, 15).value)
        self.assertEqual((cell.cell(2, 9).value, cell.cell(2, 9).data_type), ("=1+1", "s"))

    def test_같은_사번_다른_사람(self):
        self.run_("입사")
        self.입사["직원"]["성명"] = "다른이름"
        code, s = self.run_("입사")
        self.assertEqual(code, 2)
        self.assertIn("다른 사람", s)

    def test_남의_엑셀은_덮어쓰지_않는다(self):
        wb = onoff.Workbook(); wb.active.append(["매출"]); wb.save(self.d / "명부.xlsx")
        self.assertEqual(self.run_("입사")[0], 3)

    # 퇴사
    def test_퇴직금_통상임금이_더_큰_경우(self):
        self.assertEqual(self.run_("퇴사")[0], 0)
        self.assertEqual(self.정산()["퇴직금(세전)"], 14105499)

    def test_퇴직금_평균임금이_더_큰_경우(self):
        self.퇴사["정산"].update(최근3개월임금총액="12000000", 최근12개월상여금="0")
        self.run_("퇴사")
        # 12,000,000 / 92 * 30 * 1401 / 365 = 15,019,654.55...
        self.assertEqual(self.정산()["퇴직금(세전)"], 15019655)

    def test_1년_미만과_제외기간(self):
        self.퇴사["정산"]["평균임금제외기간"] = ""
        self.run_("퇴사")
        self.assertIn("계산하지 않음", self.정산()["퇴직금"])
        self.d = Path(tempfile.mkdtemp(dir=self.t.name))
        self.퇴사["직원"]["고용일"] = "2026-01-02"
        self.run_("퇴사")
        self.assertEqual(self.정산()["퇴직금"], "대상 아님")

    def test_증명서는_청구한_항목만(self):
        self.run_("퇴사")
        doc = Document(self.out / "사용증명서.docx")
        self.assertEqual([r.cells[0].text for r in doc.tables[1].rows], ["사용기간", "업무종류"])

    def test_해고는_통지서도_사직서도_만들지_않는다(self):
        self.퇴사["퇴사"]["유형"] = "해고"
        code, s = self.run_("퇴사")
        self.assertEqual(code, 0)
        self.assertIn("노무사와 먼저", s)
        self.assertFalse((self.out / "사직서.docx").exists())


if __name__ == "__main__":
    unittest.main()
