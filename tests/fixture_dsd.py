"""회귀 테스트용 합성 DSD. 실제 회사 자료를 쓰지 않고 작은 감사보고서를 만든다.

make_dsd(path, **variant) 로 기본 문서(모두 맞는 숫자)를 만들고, variant로 일부 칸만 틀리게 바꾼다.
금액은 원 단위(TU AUNIT=WON, AUNITVALUE=1). 값 열 ADELIM 1·2 = 당기(세부·합계), 3·4 = 전기.
"""
import zipfile
from xml.sax.saxutils import escape


def _te(label, level, vals, acode="99999999999999"):
    cells = [f'<TE ACODE="{acode}" ADELIM="0" ALEVEL="{level}">{escape(label)}</TE>']
    for d in range(1, 5):
        v = vals.get(d)
        cells.append(f'<TE ALIGN="RIGHT" ACODE="{acode}" ADELIM="{d}">{"" if v is None else escape(v)}</TE>')
    return '<TR ACOPY="Y" ADELETE="Y">\n' + "\n".join(cells) + "\n</TR>"


def _group(aclass, title, rows):
    body = "\n".join(_te(*r) for r in rows)
    # 편집기 DSD처럼 INSERTION > LIBRARY > FILENAME 순서로 감싼다(Dart4.xsd 스키마 검사를 통과하도록)
    return f"""<INSERTION ABASISNUMBER="E1" AFREQUENCY="1" ADUPLICATION="N">
<COMMENT>{title} 삽입</COMMENT>
<LIBRARYLIST>00760_{aclass[1:3]}#*.dsl</LIBRARYLIST>
<LIBRARY>
<FILENAME ATYPE="dsl">{aclass}</FILENAME>
<TABLE-GROUP ACLASS="{aclass}" ADELETETABLE="N">
<TITLE ATOC="Y">{title}</TITLE>
<TABLE ACLASS="EXTRACTION" AFIXTABLE="Y"><TBODY>
<TR ACOPY="Y" ADELETE="Y"><TD COLSPAN="2">제 11 기 2023년 12월 31일 현재</TD></TR>
<TR ACOPY="Y" ADELETE="Y"><TD COLSPAN="2">제 10 기 2022년 12월 31일 현재</TD></TR>
<TR ACOPY="Y" ADELETE="Y"><TD>회사명 : 주식회사테스트</TD><TU AUNIT="WON" AUNITVALUE="1">(단위 : 원)</TU></TR>
</TBODY></TABLE>
<TABLE ACLASS="FINANCE" AFIXTABLE="N"><THEAD>
<TR ACOPY="N" ADELETE="N"><TH>과목</TH><TH COLSPAN="2">제 11 (당) 기</TH><TH COLSPAN="2">제 10 (전) 기</TH></TR>
</THEAD><TBODY>
{body}
</TBODY></TABLE>
</TABLE-GROUP>
</LIBRARY>
</INSERTION>"""


def _note_table(header, rows):
    head = "<TR ACOPY=\"N\" ADELETE=\"N\">" + "".join(f"<TH>{escape(h)}</TH>" for h in header) + "</TR>"
    body = "\n".join('<TR ACOPY="Y" ADELETE="Y">' + "".join(f"<TD>{escape(c)}</TD>" for c in r) + "</TR>" for r in rows)
    return f'<TABLE ACLASS="NORMAL" BORDER="1"><TBODY>\n{head}\n{body}\n</TBODY></TABLE>'


BS = [
    ("Ⅰ.유동자산", 0, {2: "1,000", 4: "800"}, "11100000010000"),
    ("현금및현금성자산", 1, {1: "600", 3: "500"}, "11101000010000"),
    ("단기대여금", 1, {1: "400", 3: "300"}),
    ("Ⅱ.비유동자산", 0, {2: "2,000", 4: "2,000"}),
    ("토지", 1, {1: "2,000", 3: "2,000"}),
    ("자산총계", 0, {2: "3,000", 4: "2,800"}, "11500000010000"),
    ("Ⅰ.유동부채", 0, {2: "1,000", 4: "900"}),
    ("단기차입금", 1, {1: "1,000", 3: "900"}),
    ("부채총계", 0, {2: "1,000", 4: "900"}, "11800000010000"),
    ("Ⅰ.자본금", 0, {2: "1,500", 4: "1,500"}),
    ("Ⅱ.자본조정", 0, {}),
    ("Ⅲ.이익잉여금", 0, {2: "500", 4: "400"}),
    ("자본총계", 0, {2: "2,000", 4: "1,900"}),
    ("부채와자본총계", 0, {2: "3,000", 4: "2,800"}),
]

# 이익 표시 서식(이익이 양수)
IS_PROFIT = [
    ("Ⅰ.매출액", 0, {2: "10,000", 4: "9,000"}, "12100000010000"),
    ("Ⅱ.매출원가", 0, {2: "6,000", 4: "5,500"}),
    ("Ⅲ.매출총이익", 0, {2: "4,000", 4: "3,500"}),
    ("Ⅳ.판매비와관리비", 0, {2: "3,700", 4: "3,300"}),
    ("급여", 1, {1: "3,700", 3: "3,300"}),
    ("Ⅴ.영업이익", 0, {2: "300", 4: "200"}),
    ("Ⅵ.영업외수익", 0, {2: "50", 4: "20"}),
    ("Ⅶ.영업외비용", 0, {2: "200", 4: "100"}),
    ("Ⅷ.법인세비용차감전순이익", 0, {2: "150", 4: "120"}),
    ("Ⅸ.법인세비용", 0, {2: "50", 4: "20"}),
    ("Ⅹ.당기순이익", 0, {2: "100", 4: "100"}),
]

# K-GAAP '손실(이익)' 서식: 손실이 양수, 이익이 괄호. 당기 손실 270, 전기 이익 180
IS_LOSS = [
    ("Ⅰ.매출액", 0, {2: "10,000", 4: "9,000"}, "12100000010000"),
    ("Ⅱ.매출원가", 0, {2: "9,800", 4: "8,800"}),
    ("Ⅲ.매출총이익", 0, {2: "200", 4: "200"}),
    ("Ⅳ.판매비와관리비", 0, {2: "500", 4: "500"}),
    ("Ⅴ.영업손실", 0, {2: "300", 4: "300"}),
    ("Ⅵ.영업외수익", 0, {2: "50", 4: "500"}),
    ("Ⅶ.영업외비용", 0, {2: "20", 4: "20"}),
    ("Ⅷ.법인세비용차감전순손실(이익)", 0, {2: "270", 4: "(180)"}),
    ("Ⅸ.법인세등", 0, {2: "-", 4: "80"}),
    ("Ⅹ.당기순손실(이익)", 0, {2: "270", 4: "(100)"}),
]

CF_KGAAP = [
    ("Ⅰ.영업활동으로인한현금흐름", 0, {2: "100", 4: "100"}),
    ("당기순이익", 1, {1: "100", 3: "100"}),
    ("Ⅱ.투자활동으로인한현금흐름", 0, {2: "(100)", 4: "-"}),
    ("단기대여금의증가", 1, {1: "(100)", 3: "-"}),
    ("Ⅲ.재무활동으로인한현금흐름", 0, {2: "100", 4: "-"}),
    ("단기차입금의증가", 1, {1: "100", 3: "-"}),
    ("Ⅳ.현금의증가(감소)", 0, {2: "100", 4: "100"}),
    ("Ⅴ.기초의현금", 0, {2: "500", 4: "400"}),
    ("Ⅵ.기말의현금", 0, {2: "600", 4: "500"}),
]

# K-IFRS 명칭 + 환율변동효과(당기 +10: 활동 합 90 + 환율 10 = 100)
CF_IFRS = [
    ("Ⅰ.영업활동현금흐름", 0, {2: "90", 4: "100"}),
    ("당기순이익", 1, {1: "100", 3: "100"}),
    ("외화환산이익", 1, {1: "(10)", 3: "-"}),
    ("Ⅱ.투자활동현금흐름", 0, {2: "(100)", 4: "-"}),
    ("단기대여금의증가", 1, {1: "(100)", 3: "-"}),
    ("Ⅲ.재무활동현금흐름", 0, {2: "100", 4: "-"}),
    ("단기차입금의증가", 1, {1: "100", 3: "-"}),
    ("Ⅳ.현금및현금성자산의순증가(감소)", 0, {2: "90", 4: "100"}),
    ("Ⅴ.기초현금및현금성자산", 0, {2: "500", 4: "400"}),
    ("Ⅵ.외화표시현금및현금성자산의환율변동효과", 0, {2: "10", 4: "-"}),
    ("Ⅶ.기말현금및현금성자산", 0, {2: "600", 4: "500"}),
]

ROLL = (["구분", "기초", "취득", "처분", "기말"],
        [["토지", "2,000", "-", "-", "2,000"],
         ["비품", "100", "50", "30", "120"],
         ["합계", "2,100", "50", "30", "2,120"]])

SUBTOTAL = (["구분", "금액"],
            [["보통예금", "100"], ["정기예금", "200"], ["소계", "300"], ["현금", "50"], ["합계", "350"]])

CONTRA = (["구분", "금액"],
          [["건물", "600"], ["기계장치", "400"], ["합계", "1,000"], ["감가상각누계액", "400"], ["총계", "600"]])

PARAS = [
    "1. 일반사항&cr;당사는 2015년에 설립되었으며 식품을 제조합니다.&cr;당사의 보고기간 종료일은 2023년 12월 31일입니다.",
    "2. 유형자산&cr;유형자산의 변동내역은 다음과 같습니다.",
]


def contents(is_rows=IS_PROFIT, cf_rows=CF_KGAAP, bs_rows=BS, roll=ROLL, subtotal=SUBTOTAL, contra=CONTRA,
             paras=PARAS, company="주식회사테스트"):
    groups = "\n".join([_group("PBS-2:A", "재 무 상 태 표", bs_rows), _group("PIS-2:A", "손 익 계 산 서", is_rows),
                        _group("PCF-2:A", "현 금 흐 름 표", cf_rows)])
    notes = "\n".join([f"<P>{escape(paras[0]).replace('&amp;cr;', '&amp;cr;')}</P>",
                       f"<P>{escape(paras[1])}</P>",
                       _note_table(*roll),
                       "<P>3. 현금및현금성자산&amp;cr;현금및현금성자산의 내역은 다음과 같습니다.</P>",
                       _note_table(*subtotal),
                       "<P>4. 감가상각누계액</P>",
                       _note_table(*contra)])
    return f"""<?xml version="1.0" encoding="utf-8"?>
<DOCUMENT>
<DOCUMENT-HEADER>
<DOCUMENT-NAME ACODE="00760">감사보고서</DOCUMENT-NAME>
<FORMULA-VERSION>4.1</FORMULA-VERSION>
<COMPANY-NAME AREGCIK="00000000">{escape(company)}</COMPANY-NAME>
<SUMMARY>
<EXTRACTION ACODE="TOT_ASSETS">0</EXTRACTION>
</SUMMARY>
</DOCUMENT-HEADER>
<BODY>
<SECTION-1 ACLASS="MANDATORY" APARTSOURCE="SOURCE">
<TITLE ATOC="Y">(첨부)재 무 제 표</TITLE>
{groups}
<SECTION-2 ACLASS="MANDATORY">
<TITLE ATOC="Y">주석</TITLE>
{notes}
</SECTION-2>
</SECTION-1>
</BODY>
</DOCUMENT>
"""


def make_dsd(path, **kw):
    # 압축 항목 시각을 고정한다. 현재 시각이 들어가면 같은 내용이라도 파일 해시가 초마다 달라진다(목업 저장 범위 시험이 흔들림)
    def put(z, name, data):
        z.writestr(zipfile.ZipInfo(name, date_time=(2024, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        put(z, "contents.xml", contents(**kw).encode("utf-8"))
        put(z, "meta.xml", b'<?xml version="1.0" encoding="utf-8"?>\n<META><DOC ID="test"/></META>\n')
    return path


def replace_row(rows, label, new):
    """rows에서 label 행을 new(같은 형식 튜플)로 바꾼 복사본."""
    return [new if r[0] == label else r for r in rows]


# IS_LOSS와 짝인 현금흐름표: 당기순손실 270은 현금흐름표에서 (270)
CF_LOSS = [
    ("Ⅰ.영업활동으로인한현금흐름", 0, {2: "100", 4: "100"}),
    ("당기순손실", 1, {1: "(270)", 3: "100"}),
    ("감가상각비", 1, {1: "370", 3: "-"}),
    ("Ⅱ.투자활동으로인한현금흐름", 0, {2: "(100)", 4: "-"}),
    ("단기대여금의증가", 1, {1: "(100)", 3: "-"}),
    ("Ⅲ.재무활동으로인한현금흐름", 0, {2: "100", 4: "-"}),
    ("단기차입금의증가", 1, {1: "100", 3: "-"}),
    ("Ⅳ.현금의증가(감소)", 0, {2: "100", 4: "100"}),
    ("Ⅴ.기초의현금", 0, {2: "500", 4: "400"}),
    ("Ⅵ.기말의현금", 0, {2: "600", 4: "500"}),
]
