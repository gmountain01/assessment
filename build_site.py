# -*- coding: utf-8 -*-
"""5권(AI 서·논술형 평가) 진행 현황 사이트 데이터 생성 → index.html 의 /*DATA*/ 구간을 갈아 끼운다.
4권 build_site.py 를 복사해 고침.
근거: 00_자료조사/교사AI도서_전수조사_20261028.xlsx(도서), 00_기획서/toc_cache.jsonl + 01_자료조사/toc_extra.jsonl(예스24 목차, 전수조사 캐시에 없던 268번),
      deep-research-report.md(고교 서·논술형 평가 조사, 2026-12-03 · 출처 링크 재확인)
실행: python build_site.py
"""
import json, re
from pathlib import Path
import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent

# 툴: 조사 보고서 「국내 공공·민간 플랫폼 비교」·「해외 플랫폼」 표 + 참고 도서에 나온 채점·피드백 도구.
# 판정 ◎ 학교 도입 우선 검토 / ○ 교사 보조·실험용 / △ 참고만(검증 자료 부족·종료·한국어 제한)
TOOLS = [
 # 이름, 분류, 주요 기능, 한국어, 가격·접근성, 개인정보·통제, 공개 신뢰도 근거, 판정, 별칭, 링크, (출처 링크, 출처 이름)
 ("경기 하이러닝 AI 서·논술형 평가", "공공 채점 시스템", "성취기준·루브릭 기반 자동채점, 손글씨 OCR, 평가 설계, 피드백, 리포트", "O",
  "경기도교육청 소속 학교(개인 요금 없음)", "교사가 AI 결과를 최종 검증·보완하는 구조", "2025 국어·사회·과학 → 2026 수학·영어 확대, 초등까지 확대 발표",
  "◎ 학교용 우선 검토", ["하이러닝"], "https://hi.goe.go.kr/",
  ("https://www.goe.go.kr/resource/goe/na/bbs_2675/2025/09/0b74a0d9-16a7-48fe-81f1-d0058c77ffe8.pdf", "경기교육 서·논술형 평가시스템 이해자료(PDF)")),
 ("서울 채움AI", "공공 채점 시스템", "AI 서·논술형 채점·피드백, 문제해결력 평가", "O",
  "서울시교육청 대상(개인 요금 없음). 부산·인천에 이어 2026-09 전남광주·전북과 공동 운영 협약. 공개 접속 주소는 확인 못 함", "교육청 시스템 안에서 운영", "2025 개발 → 2026 실천학교 66→120교, 자동채점 모형 연구(이규민 외 2026)",
  "◎ 서울 학교 우선", ["채움AI", "채움 AI"], "",
  ("https://enews.sen.go.kr/news/view.do?bbsSn=190894&step1=3&step2=1", "서울시교육청 보도자료(채움AI 공동 운영)")),
 ("CLIPO(클리포)", "민간 채점·피드백", "평가 설계, 자동채점, OCR, 피드백, 세특 초안, 리포트", "O",
  "6개월 무료 체험, 60일·6개월·1년 이용권(공식 페이지에 금액 미표시, 학교는 견적)", "학번·이름 자동 가림, 비밀번호·통신 암호화",
  "경기 하이러닝 AI 서·논술형 공식 기술 파트너 표방, 독립 성능 검증은 확인 필요",
  "○ 기능 많음, 교사 최종 확정", ["클리포", "CLIPO", "Clipo", "clipo"], "https://clipo.ai/",
  ("https://www.clipo.ai/pricing-plan", "CLIPO 요금제 안내")),
 ("써봄", "민간 채점·피드백", "Gemini 기반 한국어 논술 자동채점·첨삭, 4영역 평가", "O",
  "무료 3회, 개인 월 9,900원(교사 요금 확인 필요)", "외부 생성형 AI 사용, 데이터 처리 조건 확인 필요", "독립 타당도 연구 확인 못 함",
  "○ 연습·첨삭용(공식 성적 부적합)", ["써봄"], "https://writegrow.net/", None),
 ("Hyper-Rater(하이퍼러닝)", "민간 채점·피드백", "한국어 논·서술형 자동채점, 문항 생성, 성취 분석", "O",
  "가격 비공개(도입 문의)", "미확인", "업체 제시 연구는 있으나 독립 검증 제한적",
  "△ 도입 전 검증 자료 요구", ["Hyper-Rater", "하이퍼레이터", "하이퍼러닝"], "https://www.hyperlearning.kr/", None),
 ("Solvy", "민간 채점·피드백", "키워드 채점, AI 논리채점, 채점 근거, 피드백(보고서 기준)", "미확인",
  "미확인", "미확인", "교사용 채점 서비스로 검색되지 않음(같은 이름의 학생 숙제 앱만 확인)",
  "△ 서비스 실체 확인 필요", ["Solvy", "솔비"], "", None),
 ("스노클(Snorkl)", "해외 피드백", "학생이 풀이를 말·그림으로 설명하면 AI가 피드백", "미확인",
  "미확인", "미확인", "참고 도서 268 Ⅴ장에서 실습", "○ 교사 보조", ["스노클", "Snorkl"], "https://snorkl.app/", None),
 ("브리스크 티칭(Brisk Teaching)", "해외 피드백", "크롬 확장으로 글에 피드백·루브릭 생성", "미확인",
  "미확인", "미확인", "참고 도서 268 Ⅴ장에서 실습", "○ 교사 보조", ["브리스크", "Brisk"], "https://www.briskteaching.com/", None),
 ("Gradescope", "해외 채점", "PDF·시험지 답안 분류, AI 답안 그룹화, 루브릭 채점", "X",
  "AI 기능은 기관 라이선스", "개인정보 처리 위치·목적 공개, AI는 그룹화만 돕고 교사가 채점", "공식 가이드로 기능 확인",
  "△ 대량 답안 공동채점 참고", ["Gradescope", "그레이드스코프"], "https://www.gradescope.com/",
  ("https://guides.gradescope.com/hc/en-us/articles/24838908062093", "Gradescope AI 답안 그룹화 가이드")),
 ("Writable", "해외 피드백", "3~12학년 글쓰기, 루브릭 기반 AI 피드백·제안 점수, 수정 과정 관리", "X",
  "학교·교육구 견적(단가 비공개)", "교사가 AI 피드백을 검토·수정한 뒤 전달", "공식 도움말로 기능 확인",
  "△ 영어 글쓰기 수업 참고", ["Writable", "라이터블"], "https://www.writable.com/",
  ("https://intercom.help/writable/en/articles/8114305-how-do-i-manage-ai-controls-in-my-district", "Writable AI 관리 도움말")),
 ("ETS e-rater", "해외 채점", "영어 에세이 자동채점·피드백 엔진", "X",
  "기관·제품 단위(개인 요금 없음)", "고부담 평가는 인간 채점자 확인 요구(품질 기준)", "TOEFL·GRE 연구 축적",
  "△ 연구 기준으로 참고", ["e-rater", "이레이터"], "https://www.ets.org/erater.html",
  ("https://www.br.ets.org/content/dam/ets-org/pdfs/about/standards-quality-fairness.pdf", "ETS 품질·공정성 기준(PDF)")),
 ("Pearson WriteToLearn", "해외 채점", "자동 에세이·요약 평가, 즉각 피드백", "X",
  "2026년 7월 31일 서비스 종료", "—", "과거 연구 축적", "△ 종료(연구 사례로만)", ["WriteToLearn"],
  "https://www.pearsonassessments.com/campaign/write-to-learn-3_0.html", None),
 # 2026-12-03 웹 추가 조사로 더한 툴(사이트 접속·페이지 제목으로 확인)
 ("대구 뎁스(DEPTH)", "공공 채점 시스템", "문항·채점기준·예시답안 설계 지원, 손글씨 OCR, 구술 STT, AI 채점·피드백(서·논·구술형)", "O",
  "대구시교육청 자체 개발(2026-10 개통, 중·고 국·수·영·사·과), 2027 희망·선도학교 시범", "교육청 시스템 안에서 운영", "언론 보도로 확인(공식 자료·접속 주소 확인 못 함)",
  "◎ 대구 학교 우선(시범 운영 후)", ["뎁스", "DEPTH"], "",
  ("https://kbmaeil.com/article/20261126500601", "경북매일 보도")),
 ("키위티(KEEwi-T)", "민간 채점·피드백", "학생 글을 AI가 글쓰기 6요소로 1차 평가·첨삭, 교사 검토, 학생용 키위런 자가 수정", "O",
  "학교 구매(조달청 혁신제품 지정), 가격 확인 필요", "미확인", "약 300개 학교 사용 보도(한국교육신문)",
  "○ 한국어 글쓰기 첨삭", ["키위티", "KEEwi", "키위런"], "https://keewi-t.korean.ai/",
  ("https://www.hangyo.com/mobile/article.html?no=105024", "한국교육신문 소개")),
 ("클래스팅 라이팅", "민간 채점·피드백", "손글씨 OCR, 맞춤법·논리 구조·키워드 분석으로 서·논술형 채점 가이드", "O",
  "클래스팅 AI 학교 구매(가격 확인 필요)", "미확인", "2026-02 출시 보도, 독립 검증 확인 못 함",
  "○ 교사 보조", ["클래스팅 라이팅"], "https://www.classting.com/",
  ("https://www.unicornfactory.co.kr/article/2026022409174263565", "유니콘팩토리 출시 보도")),
 ("수학대왕 CLASS 서술형 채점", "민간 채점·피드백", "수학 손글씨 풀이를 OCR로 읽어 단계별 부분점수·첨삭, 교사 최종 검토", "O",
  "가격 확인 필요(체험판 안내 있음)", "미확인", "약 200개 학교 사용 보도, 독립 검증 확인 못 함",
  "○ 수학 서술형 보조", ["수학대왕"], "https://www.iammathking.com/",
  ("https://www.unicornfactory.co.kr/article/2026021209521519533", "유니콘팩토리 보도")),
 ("CoGrader", "해외 채점", "루브릭 기반 글쓰기 과제 점수·피드백 초안, 교사 검토 후 반환", "미확인",
  "무료 플랜 표방(조건 확인 필요)", "미확인", "공식 사이트 기능 소개",
  "△ 영어 에세이 참고", ["CoGrader"], "https://cograder.com/", None),
 ("EssayGrader", "해외 채점", "루브릭 기반 에세이 채점·피드백, 일괄 업로드", "미확인",
  "무료 플랜 표방(조건 확인 필요)", "미확인", "공식 사이트 기능 소개",
  "△ 영어 에세이 참고", ["EssayGrader"], "https://www.essaygrader.ai/", None),
 ("MagicSchool(매직스쿨)", "해외 피드백", "루브릭 생성, 루브릭 기반 글 피드백 등 교사용 AI 도구 묶음", "미확인",
  "무료 플랜 있음(조건 확인 필요)", "미확인", "참고 도서 280에서 루브릭 기반 피드백 실습",
  "○ 교사 보조", ["매직스쿨", "MagicSchool"], "https://www.magicschool.ai/", None),
 ("챗GPT·제미나이 등 범용 생성형 AI", "범용 생성형 AI", "성취기준 분석, 문항·루브릭 초안, 답안 검토·피드백 초안", "O",
  "개인 무료 플랜 있음(학교 계정 조건은 툴마다 다름)", "학생 답안 입력 시 개인정보·학습 활용 여부 확인 필요", "자동채점 연구 다수(GPT-4 수학 서술형 등), 프롬프트·루브릭에 따라 편차",
  "○ 문항·루브릭 초안, 채점은 보조", ["챗GPT", "ChatGPT", "제미나이", "Gemini", "노트북LM", "NotebookLM", "클로드", "Claude"], "",
  ("https://koreascience.or.kr/article/JAKO202417776445275.page?lang=ko", "GPT-4 수학 서술형 자동채점 연구")),
]
# 참고 도서: 전수조사 책 목차를 하나씩 보고 고름(2026-12-03). AI로 서술형·논술형·글쓰기 답안을 채점하거나 피드백하는 꼭지가 있는 책만.
# 루브릭·평가 문항만 만드는 책, 툴 소개만 있는 책(57·128), 퀴즈·문제지 채점 책, 목차 없는 책(269)은 뺐다. 값 = 근거 꼭지(목차 원문)
KEEP = {
 15: "6장. AI와 함께하는 서·논술형 평가 실천",
 268: "Ⅴ 서논술형 평가 채점과 피드백, AI 비서로 열매를 맺다",
 65: "01 하이러닝으로 서·논술형 평가 설계하기 / 03 평가 계획 수립 및 AI 채점 피드백 작성하기",
 30: "Chapter 10 서·논술형 평가 자동 채점부터 피드백까지, 클리포 / AI 논술형 평가(AI논술진단)",
 183: "PART 2 Chapter 3 AI 시대, 질문과 DOK로 깊이를 더하는 서·논술형 평가 — 2. AI 기반 서·논술형 평가 및 피드백의 방향",
 1: "06 ‘자동 채점’하는 챗봇 만들기 — 논술형 채점, 사진 한 장으로 해결해요.",
 3: "4-4 서술형 평가 채점하기",
 5: "003 클리포로 수행평가 채점 및 교과 세특 작성하기",
 13: "10 클리포 AI로 서논술형 채점 자동화하기",
 8: "논술/서술형 평가 ‘AI 자동 피드백 도구’ 만들기",
 34: "14. 생성형 AI로 과정 중심 평가 자동 채점과 피드백 손쉽게 하기",
 29: "Chapter 15. 나만의 AI 첨삭 보조교사: Gemini Gems로 설계하는 수준별 쓰기 피드백 챗봇",
 22: "4) 쓰기 평가 2 - editGPT 스마트하게 사용하기 / 5) 쓰기 평가 3 - 구글 문서를 활용하여 피드백 주기",
 37: "LESSON 05 ChatGPT로 채점기준표 만들기 / 7. [교사] AI가 평가한 결과와 피드백 수정하기",
 51: "12 서술형 평가, GPT와 함께하기 - 서술형 평가 자동 채점 및 피드백 시스템",
 79: "5. 평가 활용하기(챗GPT, 클로드, 클리포)",
 280: "04-2 손글씨 서술형 답안지, 클리포로 자동 채점하기",
 127: "글쓰기 과제를 위한 피드백 / 여러 학생의 글쓰기 과제 비교 평가",
 112: "{22장} 객관식부터 서술형까지 ChatGPT로 편리한 채점",
}
CORE = {15, 268, 65, 30, 183}  # 책 전체나 한 장 이상이 AI 서·논술형 평가


def load_books():
    ws = openpyxl.load_workbook(ROOT / "00_자료조사/교사AI도서_전수조사_20261028.xlsx", read_only=True)["전수조사DB"]
    rows = list(ws.iter_rows(values_only=True))
    H = rows[0]
    return [dict(zip(H, r)) for r in rows[1:]]


def load_toc():
    toc = {}
    for p in [ROOT / "00_기획서/toc_cache.jsonl", ROOT / "00_4권 작업/01_자료조사/toc_extra.jsonl", HERE / "01_자료조사/toc_extra.jsonl"]:
        for line in p.open(encoding="utf-8"):
            d = json.loads(line)
            t = (d.get("toc") or "").split("펼쳐보기")[0].lstrip(">").strip()
            if t:
                toc[d["url"]] = t
    return toc


# 목차 정리(4권과 같음, 로마 숫자 장 Ⅰ·Ⅱ 를 큰 단계로 추가)
FRONT = re.compile(r"^(머리말|머리글|추천사|프롤로그|에필로그|들어가며|들어가는 ?(말|글)|시작하며|시작하는 글|마치며|나가며|맺음말|맺는 글|작가의 말|"
                   r"이 책의 (구성|200% 활용법|특징)|책의 구성|더 알아보기|찾아보기|독자지원센터|참고문헌|용어 정리|저자 소개|감사의 글)(\s|[0-9]|$)")
LEAD = re.compile(r"^(┗|└|ㄴ|[-–·•●▶■□○*]|_+)\s*")
PAGE = re.compile(r"\s+[0-9]{1,3}(\s[0-9]{1,2})?$")

KINDS = [
    (0, re.compile(r"^\[?\s*(PART|Part|part)\s*\.?\s*([0-9]+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)|^\[?\s*(제\s*)?[0-9]+\s*부(?![가-힣])|^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.?\s")),
    (1, re.compile(r"^(CHAPTER|Chapter|chapter)\s*\.?\s*[0-9]+|^(제\s*)?[0-9]+\s*장(?![가-힣])|^부록")),
    (2, re.compile(r"^(SECTION|Section|LESSON|Lesson|_?Class|UNIT|Unit)\b|^[0-9]+\s*-\s*[0-9]+(?![0-9])|^[0-9]+\.[0-9]+\s")),
    (3, re.compile(r"^[0-9]{1,3}\s*[.|]?\s+\S|^(실습|Step|STEP)\s*[0-9]+")),
    (3.5, re.compile(r"^\[[^\]]+\]")),
    (4, re.compile(r"^([가-하]\.|[0-9]+\)|\([0-9]+\)|[①-⑳]|※|팁:)")),
]


def clean_toc(text):
    raw = [l.rstrip() for l in text.split("\n") if l.strip()]
    strip_pg = sum(bool(PAGE.search(l)) for l in raw) >= 0.3 * max(1, len(raw))
    rows = []
    for l in raw:
        indent = len(l) - len(l.lstrip())
        t = l.strip()
        if re.fullmatch(r"[=\-_~·.\s]+", t):
            continue
        t = t.strip("|").strip()
        if strip_pg:
            t = PAGE.sub("", t)
        lead = LEAD.match(t)
        t = LEAD.sub("", t)
        t = re.sub(r"\s*\|\s*", " · ", t).strip(" ·")
        t = re.sub(r"\s{2,}", " ", t)
        if not t or FRONT.match(t):
            continue
        kind = None if lead or indent >= 2 else next((k for k, p in KINDS if p.match(t)), None)
        rows.append([kind, t])
    rank = {k: i + 1 for i, k in enumerate(sorted({k for k, _ in rows if k is not None}))}
    out, cur = [], 0
    for k, t in rows:
        if k is None:
            out.append([min(cur + 1, 5), t])
        else:
            cur = min(rank[k], 4)
            out.append([cur, t])
    return out


def _check_toc():
    r = clean_toc("들어가는 글\nⅠ 교육의 전환점\n01 왜 서논술형인가\n가. 시대 변화\n맺는 글\n참고문헌")
    assert r == [[1, "Ⅰ 교육의 전환점"], [2, "01 왜 서논술형인가"], [3, "가. 시대 변화"]], r


def hits(text, aliases):
    return any(a in text for a in aliases)


def main():
    _check_toc()
    toc = load_toc()
    books = []
    for r in load_books():
        if r["No"] not in KEEP:  # 183(B_담론)처럼 본조사 밖 책도 목록에 있으면 넣는다
            continue
        t = toc.get(r["예스24 링크"]) or ""
        hay = " ".join(str(x or "") for x in (r["도서명"], r["부제"], r["주요 툴"], t))
        used = [i for i, tool in enumerate(TOOLS) if hits(hay, tool[8])]
        books.append({
            "id": r["No"], "title": r["도서명"], "sub": r["부제"] or "", "author": r["저자"] or "",
            "authorType": r["저자유형"] or "", "pub": r["출판사"] or "", "date": str(r["출간일"] or "")[:10],
            "pages": r["쪽수"], "sales": r["판매지수"] or 0, "level": r["학교급"] or "", "cat": r["주제분류"],
            "summary": r["책소개(요약)"] or "", "url": r["예스24 링크"] or "", "toc": clean_toc(t), "tools": used,
            "core": r["No"] in CORE, "why": KEEP[r["No"]],
        })
    assert len(books) == len(KEEP), set(KEEP) - {b["id"] for b in books}
    books.sort(key=lambda b: (-(b["sales"] or 0), b["id"]))
    keys = ["name", "cat", "ai", "ko", "free", "age", "mark", "verdict", "alias", "url"]
    tools = []
    for i, t in enumerate(TOOLS):
        d = dict(zip(keys, t))
        if t[10]:
            d["sourceUrl"], d["sourceLabel"] = t[10]
        d["group"] = t[1]
        d["books"] = [b["id"] for b in books if i in b["tools"]]
        tools.append(d)
    data = json.dumps({"tools": tools, "books": books}, ensure_ascii=False, separators=(",", ":"))
    data = data.replace("</", "<\\/")
    page = HERE / "index.html"
    s = page.read_text(encoding="utf-8")
    s, n = re.subn(r"/\*DATA\*/.*?/\*DATA\*/", lambda m: "/*DATA*/" + data + "/*DATA*/", s, flags=re.S)
    assert n == 1, "index.html 에 /*DATA*/ 구간이 없음"
    page.write_text(s, encoding="utf-8")
    (HERE / "docs").mkdir(exist_ok=True)
    (HERE / "docs/index.html").write_text(
        '<!doctype html><html lang="ko"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">'
        '<style>body{margin:0}img{max-width:100%}[hidden]{display:none!important}</style></head><body>\n'
        + s + '\n</body></html>\n', encoding="utf-8")
    print(f"툴 {len(tools)}종, 도서 {len(books)}권(핵심 {sum(b['core'] for b in books)}권), 목차 있는 책 {sum(1 for b in books if b['toc'])}권")


if __name__ == "__main__":
    main()
