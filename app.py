import io
import json
import os
import re
from datetime import date, datetime

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

# 1. .env 파일에서 환경 변수(GEMINI_API_KEY 등) 불러오기
load_dotenv()

app = Flask(__name__)

# 기획처 목록에서 제외할 교내 부서 목록
EXCLUDED_DEPTS = {
    "산학협력단",
    "앵커사업단",
    "창업지원단",
    "대학일자리플러스센터",
    "평생교육원",
}


# 2. AI가 반환할 데이터 구조(틀) 정의
class ChecklistItem(BaseModel):
    status: str = Field(
        description="반드시 '충족', '미충족', '[확인 필요]' 중 하나만 입력"
    )
    detail: str = Field(
        description="반드시 '[요건 요약] — [수원대 충족 여부 판정]' 형태로 구체적으로 작성 (예: '수도권 4년제 사립대 신청 가능 — 수원대 충족')"
    )


class QualificationChecklist(BaseModel):
    univ_condition: ChecklistItem = Field(
        description="1. 대학 조건 (신청 가능 대학 종류, 수도권 제한, 기선정 대학 중복 제한. 수원대는 수도권 4년제 일반 사립대)"
    )
    dept_staff_condition: ChecklistItem = Field(
        description="2. 학과·인력 조건 (필요 학과·전공, 참여 교수·학생 최소 기준)"
    )
    external_coop_condition: ChecklistItem = Field(
        description="3. 외부 협력 조건 (참여 기업, 지자체, 타 대학 컨소시엄 필요 여부)"
    )
    matching_fund_condition: ChecklistItem = Field(
        description="4. 돈 조건 (학교 대응투자·매칭 비율)"
    )
    document_condition: ChecklistItem = Field(
        description="5. 서류 조건 (총장 명의 신청서, 협약서(MOU) 등 별도 필수 서류)"
    )


class NoticeItem(BaseModel):
    project_name: str = Field(
        description="공고문에 나온 사업명 그대로. 없으면 '[확인 필요]'"
    )
    ministry: str = Field(
        description="소관 정부부처명 또는 지자체명 (예: '교육부', '과학기술정보통신부', '중소벤처기업부', '산업통상자원부', '경기도'). Google 검색을 통해 반드시 파악하여 빠짐없이 기재"
    )
    notice_stage: str = Field(
        description="공고 상태: '정식공고', '사전안내', '공고 전' 중 하나"
    )
    announce_date: str = Field(
        description="공고일. 사전안내만 나온 경우 예상 공고 시기, 공고가 없으면 작년 일정 참고. 알 수 없으면 '[확인 필요]'"
    )
    deadline_raw: str = Field(
        description="신청 마감일을 공고문 원문 글자 그대로 추출. 없으면 '[확인 필요]'"
    )
    deadline_date: str = Field(
        description="D-day 계산용 신청 마감 날짜(반드시 YYYY-MM-DD 형식). 날짜를 알 수 없으면 빈 문자열 ''"
    )
    selection_date: str = Field(
        description="선정 발표일. 없으면 '[확인 필요]'"
    )
    start_date: str = Field(
        description="사업 시작일. 없으면 '[확인 필요]'"
    )
    funding: str = Field(
        description="연구비 또는 지원금액 원문 그대로 추출. 금액 정보가 없으면 절대 지어내지 말고 반드시 '[확인 필요]'"
    )
    checklist: QualificationChecklist
    recommended_dept: str = Field(
        description="수원대 내 실제 부서명 중 가장 적합한 하나 (모호한 '관련 학과·단과대학' 대신 '기획처', '산학협력단', '창업지원단', '교무처', '대학교육혁신원', '정보전산원', '취업지원처', '국제협력처', '대학원', '공과대학', 'ICT융합대학', '인문사회융합대학', '경상대학' 등 실제 부서명 사용)"
    )
    exclude_from_planning: bool = Field(
        description="산학협력단(교수 개인 연구과제·용역), 앵커사업단(경기 RISE), 창업지원단, 대학일자리플러스센터, 평생교육원 소관이면 true, 아니면 false"
    )
    coop_dept: str = Field(
        description="구체적인 수원대 협조 부서명 (예: '산학협력단, 공과대학', '교무처, 대학교육혁신원'). 없으면 '없음'"
    )
    recommend_reason: str = Field(
        description="해당 부서를 주관 부서로 추천한 이유 한 줄"
    )
    cautions: str = Field(
        description="기타 주의사항 요약. 없으면 '[확인 필요]'"
    )
    notice_url: str = Field(
        description="공고문에 나온 원문 URL(http:// 또는 https://로 시작). 공고문에 링크가 없으면 빈 문자열 ''"
    )
    field_category: str = Field(
        description="공고의 대표 분야 1~2단어(예: '과학·기술', 'AI·디지털', '반도체', '교육·학사', '바이오·헬스', '환경·에너지', '인문사회')"
    )
    matches_selected_fields: bool = Field(
        description="사용자가 선택한 관심 분야가 주어졌을 때 해당 분야와 관련이 있으면 true, 관련이 없으면 false. 선택된 분야가 '전체'이거나 없으면 true"
    )


class NoticeList(BaseModel):
    notices: list[NoticeItem]


def get_gemini_client() -> genai.Client:
    """환경 변수에서 API 키를 확인하고 Gemini 클라이언트를 생성합니다."""
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key or "여기에" in api_key:
        raise ValueError(
            "Gemini API 키가 설정되지 않았습니다. "
            "gov-notice-helper 폴더 안의 .env 파일에 GEMINI_API_KEY를 입력해 주세요."
        )
    return genai.Client(api_key=api_key)


NOISE_LINE_PATTERN = re.compile(
    r"^(로그인|로그아웃|회원가입|마이페이지|전체메뉴|사이트맵|본문\s*바로가기|주메뉴\s*바로가기|"
    r"개인정보처리방침|저작권정책|이메일무단수집거부|영상정보처리기기|찾아오시는\s*길|"
    r"이전글|다음글|목록|인쇄|스크랩|공유하기|TOP|맨위로|닫기|검색)$",
    re.IGNORECASE,
)


def preprocess_raw_input(raw_text: str) -> str:
    """Ctrl+A 통복사 시 섞이는 웹사이트 내비게이션·로그인·푸터 등 잡텍스트를 정리합니다."""
    cleaned_lines = []
    for line in raw_text.splitlines():
        stripped = line.strip()
        if not stripped:
            cleaned_lines.append("")
            continue
        if NOISE_LINE_PATTERN.match(stripped):
            continue
        if re.search(r"copyright\s*(©|\(c\))?", stripped, re.IGNORECASE) and len(stripped) < 120:
            continue
        cleaned_lines.append(stripped)

    joined = "\n".join(cleaned_lines)
    return re.sub(r"\n{3,}", "\n\n", joined).strip()


def extract_notices_with_ai(raw_text: str, selected_fields: list[str] | None = None) -> list[dict]:
    """Gemini AI(Google Search Grounding 포함)를 호출해 공고문·URL·제목에서 핵심 항목을 추출·보완합니다."""
    client = get_gemini_client()
    model_name = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
    cleaned_text = preprocess_raw_input(raw_text)

    fields_text = (
        ", ".join(selected_fields)
        if selected_fields and "전체" not in selected_fields
        else "전체(모든 분야)"
    )

    system_instruction = (
        "당신은 경기도 화성시 소재 수도권 4년제 사립 종합대학인 '수원대학교 기획처'의 최고 수준 행정 분석가입니다.\n"
        "1. [노이즈 제거] 사용자가 웹페이지를 Ctrl+A로 통복사하여 상단 메뉴, 로그인, 푸터, 저작권, 다른 게시판 목록 등 잡텍스트가 섞여 들어와도 "
        "모두 무시하고 실제 '사업 공고 본문'만 정확히 발라내어 분석하세요.\n"
        "2. [실시간 검색 보완] 원문 일부가 잘렸거나 마감일·연구비·매칭비율·제출서류·소관 부처 등이 빠져 있는 경우, "
        "또는 공고 URL이나 사업명만 짧게 입력된 경우 반드시 google_search 도구를 사용해 실제 공고 상세 내용과 공고문 기준을 실시간으로 검색해 빈칸을 채우세요.\n"
        "3. ['[확인 필요]' 남발 차단] 검색과 문맥 추론을 통해 최대한 구체적인 수치와 조건으로 작성하고, "
        "도저히 확인 불가능한 예외적인 경우에만 최소한으로 '[확인 필요]'를 사용하세요."
    )

    prompt = f"""
아래 입력 텍스트를 분석하세요. 입력에는 '---' 등으로 구분된 여러 공고문, 웹사이트 통복사 텍스트, 또는 짧은 공고 URL/제목이 들어 있을 수 있습니다.

[0. 기준 대학 및 관심 분야]
- 기준 대학: 수원대학교 (경기도 화성시 소재, 수도권 4년제 일반 사립 종합대학)
- 선택된 관심 분야: {fields_text}
- 각 공고의 대표 분야를 field_category에 적고, 선택된 관심 분야가 '전체(모든 분야)'가 아닐 경우 해당 분야와 관련 있는지 판별하여 matches_selected_fields(true/false)를 표시하세요.

[1. 자격요건 5대 체크리스트 — 구체적 작성 필수]
각 항목의 status는 "충족", "미충족", "[확인 필요]" 중 하나로 표시하고,
detail은 반드시 **"[요건 요약] — [수원대 충족 여부 판정]"** 형태로 구체적으로 작성하세요.
(예: "수도권 포함 전국 4년제 일반대학 신청 가능(기선정 대학 중복 불가) — 수원대 충족")
1) 대학 조건: 일반대·전문대, 국립·사립 구분, 수도권 제한 여부, 기선정 대학 중복 제한 여부
2) 학과·인력 조건: 필요한 학과·전공(반도체, AI, 이공계 등), 참여 교원·학생 최소 기준
3) 외부 협력 조건: 기업, 지자체, 타 대학(컨소시엄) 필수 여부
4) 돈(매칭) 조건: 대학 대응투자·매칭 비율 (검색을 통해 구체적 비율·조건 확인)
5) 서류 조건: 총장 명의 신청서, 협약서(MOU), 사업계획서 등 필수 제출 서류

[2. 일정 및 연구비·주관 부처 확인]
- 공고일, 신청 마감일(원문 글자 그대로), 선정 발표일, 사업 시작일, 연구비(지원 규모), 소관 정부부처(ministry: 교육부, 과기정통부, 중기부, 산업부, 경기도 등)를 빠짐없이 채우세요.
- 원문에 없으면 google_search로 실제 공고문을 검색하여 보완하세요.
- 사전안내만 나온 경우 notice_stage="사전안내" 및 announce_date에 예상 공고 시기 표기, 공고 전이면 "공고 전" 및 작년 일정 참고 표기.
- deadline_date는 D-day 계산을 위해 'YYYY-MM-DD' 형식으로만 적고, 알 수 없으면 빈 문자열("")로 두세요.

[3. 수원대 주관 부서·협조 부서 구체화]
- '관련 학과·단과대학' 같은 모호한 표현은 절대 쓰지 말고 실제 수원대 부서명을 사용하세요:
  (기획처, 산학협력단, 창업지원단, 교무처, 대학교육혁신원, 정보전산원, 취업지원처, 국제협력처, 대학원, 공과대학, ICT융합대학, 인문사회융합대학, 경상대학, 바이오화학산업학부 등)
- 제외 대상(exclude_from_planning=true): 산학협력단(교수 개인 연구과제·용역), 앵커사업단(경기 RISE), 창업지원단, 대학일자리플러스센터, 평생교육원 소관 사업

[입력 원문]
{cleaned_text}
""".strip()

    search_tool = types.Tool(google_search=types.GoogleSearch())

    try:
        response = client.models.generate_content(
            model=model_name,
            contents=prompt,
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                tools=[search_tool],
                response_mime_type="application/json",
                response_schema=NoticeList,
                temperature=0.1,
            ),
        )
    except Exception:
        # 일부 모델에서 google_search + JSON schema 동시 사용이 제한될 경우 2단계(검색 보완 -> 구조화 추출)로 자동 전환
        research_resp = client.models.generate_content(
            model=model_name,
            contents=(
                f"{prompt}\n\n"
                "위 공고들에 대해 google_search로 빠진 마감일, 연구비, 소관 정부부처, 매칭비율, 제출서류, "
                "지원자격을 모두 검색·보완하여 공고별로 상세한 한국어 텍스트로 정리해 주세요."
            ),
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                tools=[search_tool],
                temperature=0.1,
            ),
        )
        enriched_text = research_resp.text or cleaned_text
        response = client.models.generate_content(
            model=model_name,
            contents=f"{prompt}\n\n[검색으로 보완된 상세 자료]\n{enriched_text}",
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                response_mime_type="application/json",
                response_schema=NoticeList,
                temperature=0.0,
            ),
        )

    if not response.text:
        raise RuntimeError("AI로부터 응답을 받지 못했습니다. 잠시 후 다시 시도해 주세요.")

    parsed = json.loads(response.text)
    return parsed.get("notices", [])


def summarize_eligibility(checklist: dict) -> str:
    """5대 체크리스트 상태를 종합해 자격 충족 여부 요약을 계산합니다."""
    keys = [
        "univ_condition",
        "dept_staff_condition",
        "external_coop_condition",
        "matching_fund_condition",
        "document_condition",
    ]
    statuses = [((checklist.get(k) or {}).get("status") or "[확인 필요]").strip() for k in keys]

    if any(s == "미충족" for s in statuses):
        return "미충족"
    if all(s == "충족" for s in statuses):
        return "충족"
    if all(s == "[확인 필요]" for s in statuses):
        return "[확인 필요]"
    return "일부 [확인 필요]"


def process_and_filter_notices(
    notices: list[dict], selected_fields: list[str] | None = None
) -> tuple[list[dict], list[dict]]:
    """
    D-day 계산, 제외 규칙(마감 1달 미만 / 타 부서 전담 사업 / 미선택 분야) 적용, 정렬을 수행합니다.
    반환값: (기획처 목록에 남는 공고 리스트, 제외된 공고 안내 리스트)
    """
    today = date.today()
    included = []
    excluded = []
    filter_by_field = bool(selected_fields) and ("전체" not in selected_fields)

    for item in notices:
        project_name = item.get("project_name") or "[확인 필요]"

        # 제외 규칙 0: 사용자가 특정 관심 분야를 선택한 경우, 해당되지 않는 공고 제외
        if filter_by_field and item.get("matches_selected_fields") is False:
            excluded.append({
                "project_name": project_name,
                "reason": f"선택한 관련 분야({', '.join(selected_fields)})에 해당하지 않음",
            })
            continue
        dept_raw = (item.get("recommended_dept") or "기획처").strip()
        dept_clean = dept_raw.replace("(추천)", "").strip()
        is_excluded_dept = bool(item.get("exclude_from_planning")) or any(
            ex in dept_clean for ex in EXCLUDED_DEPTS
        )

        # D-day 계산
        deadline_str = (item.get("deadline_date") or "").strip()
        dday_text = "[확인 필요]"
        diff_days = None
        sort_key = (1, 999999)

        if deadline_str:
            try:
                target_date = datetime.strptime(deadline_str, "%Y-%m-%d").date()
                diff_days = (target_date - today).days
                if diff_days > 0:
                    dday_text = f"D-{diff_days}"
                    sort_key = (0, diff_days)
                elif diff_days == 0:
                    dday_text = "D-Day"
                    sort_key = (0, 0)
                else:
                    dday_text = f"마감 (D+{abs(diff_days)})"
                    sort_key = (2, abs(diff_days))
            except ValueError:
                pass

        # 제외 규칙 1: 마감까지 1달(30일) 미만 남은 공고는 목록에서 제외
        if diff_days is not None and diff_days < 30:
            excluded.append({
                "project_name": project_name,
                "reason": f"마감까지 1달(30일) 미만 남음 ({dday_text})",
            })
            continue

        # 제외 규칙 2: 산학협력단·앵커사업단·창업지원단 등 기획처 제외 대상 부서
        if is_excluded_dept:
            excluded.append({
                "project_name": project_name,
                "reason": f"{dept_clean} 소관 사업으로 기획처 목록에서 제외",
            })
            continue

        checklist = item.get("checklist") or {}
        eligibility_summary = summarize_eligibility(checklist)

        included.append({
            "project_name": project_name,
            "ministry": item.get("ministry") or "[확인 필요]",
            "notice_stage": item.get("notice_stage") or "정식공고",
            "announce_date": item.get("announce_date") or "[확인 필요]",
            "deadline_raw": item.get("deadline_raw") or "[확인 필요]",
            "dday": dday_text,
            "selection_date": item.get("selection_date") or "[확인 필요]",
            "start_date": item.get("start_date") or "[확인 필요]",
            "funding": item.get("funding") or "[확인 필요]",
            "eligibility_summary": eligibility_summary,
            "checklist": checklist,
            "recommended_dept": f"{dept_clean} (추천)",
            "coop_dept": item.get("coop_dept") or "[확인 필요]",
            "recommend_reason": item.get("recommend_reason") or "[확인 필요]",
            "cautions": item.get("cautions") or "[확인 필요]",
            "notice_url": (item.get("notice_url") or "").strip(),
            "field_category": (item.get("field_category") or "기타").strip(),
            "_sort_key": sort_key,
        })

    included.sort(key=lambda x: x["_sort_key"])
    for item in included:
        item.pop("_sort_key", None)

    return included, excluded


def build_announcement_text(notices: list[dict]) -> str:
    """
    교내 부서·학과 안내용 공지 초안을 생성합니다.
    (학교 내부 연락처 등 민감 정보는 AI에 보내지 않고 코드 내 템플릿으로만 분리해 결합합니다.)
    """
    if not notices:
        return ""

    today_str = date.today().strftime("%Y년 %m월 %d일")
    lines = [
        f"[수원대 기획처 안내] 정부·지자체 재정지원사업 공고 검토 요청 ({today_str} 기준)",
        "",
        "안녕하세요, 기획처입니다.",
        "금주 주요 정부·지자체 지원사업 중 기획처 검토 대상 공고를 마감일 임박 순으로 안내드립니다.",
        "추천 주관·협조 부서에서는 자격요건 및 신청 마감 일시, 주의사항을 확인하시어 검토 의견을 회신해 주시기 바랍니다.",
        "(※ 주관 부서는 기획처 추천안이며, 최종 주관 부서는 기획처에서 확정합니다.)",
        "",
        "=" * 60,
    ]

    for idx, n in enumerate(notices, start=1):
        lines.extend([
            f"{idx}. [{n['notice_stage']}] {n['project_name']}",
            f"  • 주관 부처: {n['ministry']} | 지원규모: {n['funding']}",
            f"  • 자격 충족 여부: {n['eligibility_summary']}",
            f"  • 주관 부서(추천): {n['recommended_dept']} / 협조 부서: {n['coop_dept']}",
            f"  • 추천 이유: {n['recommend_reason']}",
            f"  • 신청 마감일: {n['deadline_raw']} ({n['dday']})",
            f"  • 주요 일정: 공고일({n['announce_date']}) / 선정발표({n['selection_date']}) / 사업시작({n['start_date']})",
            f"  • 주의사항: {n['cautions']}",
            *(
                [f"  • 공고 링크: {n['notice_url']}"]
                if n.get("notice_url")
                else []
            ),
            "-" * 60,
        ])

    lines.extend([
        "",
        "[교내 행정 안내 (발송 전 직접 입력)]",
        "• 교내 검토 의견 회신 기한: [기획처 내부 회신 기한 입력]",
        "• 문의처: [기획처 담당자 성명 / 내선번호 입력]",
    ])

    return "\n".join(lines)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/analyze", methods=["POST"])
def analyze():
    data = request.get_json(silent=True) or {}
    raw_text = (data.get("notices_text") or "").strip()
    selected_fields = data.get("selected_fields") or ["전체"]

    if not raw_text:
        return jsonify({"error": "공고문 내용이 비어 있습니다. 정리할 공고문을 붙여 넣어 주세요."}), 400

    try:
        extracted = extract_notices_with_ai(raw_text, selected_fields)
        if not extracted:
            return jsonify({"error": "입력된 글에서 공고문을 찾지 못했습니다. 내용을 다시 확인해 주세요."}), 400

        included, excluded = process_and_filter_notices(extracted, selected_fields)
        announcement = build_announcement_text(included)

        return jsonify({
            "notices": included,
            "excluded": excluded,
            "announcement": announcement,
        })
    except ValueError as err:
        return jsonify({"error": str(err)}), 400
    except Exception as err:
        return jsonify({
            "error": (
                "AI 공고 분석 중 문제가 발생했습니다. "
                "API 키가 올바른지 또는 인터넷 연결 상태를 확인해 주세요. "
                f"(상세 내용: {err})"
            )
        }), 500


@app.route("/download-excel", methods=["POST"])
def download_excel():
    data = request.get_json(silent=True) or {}
    notices = data.get("notices") or []

    if not notices:
        return jsonify({"error": "엑셀로 저장할 공고 데이터가 없습니다."}), 400

    wb = Workbook()
    ws = wb.active
    ws.title = "수원대_공고정리"

    headers = [
        "공고 구분",
        "자격 충족 여부 요약",
        "신청 마감일",
        "D-day",
        "주관 부서(추천)",
        "협조 부서",
        "추천 이유 한 줄",
        "사업명",
        "주관 부처",
        "연구비",
        "공고일(예상/작년)",
        "선정 발표일",
        "사업 시작일",
        "1.대학 조건",
        "2.학과·인력 조건",
        "3.외부 협력 조건",
        "4.돈(매칭) 조건",
        "5.서류 조건",
        "주의사항",
        "공고 링크",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="맑은 고딕", size=10)
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 30

    def fmt_chk(chk: dict, key: str) -> str:
        c = chk.get(key) or {}
        st = c.get("status", "[확인 필요]")
        dt = c.get("detail", "[확인 필요]")
        return f"[{st}] {dt}"

    for row_idx, item in enumerate(notices, start=2):
        chk = item.get("checklist") or {}
        row_values = [
            item.get("notice_stage", ""),
            item.get("eligibility_summary", ""),
            item.get("deadline_raw", ""),
            item.get("dday", ""),
            item.get("recommended_dept", ""),
            item.get("coop_dept", ""),
            item.get("recommend_reason", ""),
            item.get("project_name", ""),
            item.get("ministry", ""),
            item.get("funding", ""),
            item.get("announce_date", ""),
            item.get("selection_date", ""),
            item.get("start_date", ""),
            fmt_chk(chk, "univ_condition"),
            fmt_chk(chk, "dept_staff_condition"),
            fmt_chk(chk, "external_coop_condition"),
            fmt_chk(chk, "matching_fund_condition"),
            fmt_chk(chk, "document_condition"),
            item.get("cautions", ""),
            item.get("notice_url") or "[확인 필요]",
        ]
        ws.append(row_values)

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            cell.font = body_font
            if col_idx in (1, 2, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[row_idx].height = 48

    col_widths = [12, 16, 20, 12, 18, 16, 30, 32, 20, 22, 18, 16, 16, 26, 26, 26, 26, 26, 30, 34]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"수원대_정부사업_공고정리_{date.today().strftime('%Y%m%d')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


class DetailedPlanDraft(BaseModel):
    background_and_necessity: str = Field(
        description="추진 배경 및 필요성 (정부 정책 방향과 수원대학교 지역·대학 특성화 연계성, 3~4문단)"
    )
    vision_and_goals: str = Field(
        description="사업 목표 및 3대 핵심 추진 전략 (구체적 실행 방향과 주관·협조 부서 역할 분담)"
    )
    detailed_programs: str = Field(
        description="세부 추진 과제 및 산학·지역 협력 방안 (학과·인력·외부협력 조건을 반영한 구체적 프로그램안)"
    )
    roadmap_and_org: str = Field(
        description="단계별 추진 일정 로드맵 및 교내 추진 체계(TF 구성, 주관·협조부서 협력 방안)"
    )
    budget_and_risk: str = Field(
        description="예산 운용 계획 및 대응투자·행정 유의사항 관리 방안 (근거 없는 금액은 '[확인 필요]'로 표기)"
    )
    expected_effects: str = Field(
        description="기대효과 및 정량·정성 성과지표(KPI) 제안"
    )


def generate_detailed_plan_with_ai(notice: dict) -> dict:
    """선택한 공고 정보를 바탕으로 수원대 맞춤형 구체적 사업계획안 초안을 AI로 작성합니다."""
    client = get_gemini_client()
    model_name = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")

    prompt = f"""
당신은 **수원대학교 기획처**의 베테랑 사업계획서 작성 전문가입니다.
수원대학교는 **경기도 화성시(수도권) 소재 4년제 일반 사립대학**입니다.
아래 확정된 공고 정보를 바탕으로, 내부 보고 및 유관 부서 회의에 바로 활용할 수 있는 **구체적이고 설득력 있는 사업계획안 초안**을 작성하세요.

[작성 규칙]
1. 공고문에 없는 예산 금액이나 마감 날짜를 새로 지어내지 마세요. (없는 정보는 '[확인 필요]' 표기)
2. 추상적인 한 줄 요약이 아니라, 실제 대학 기획처 보고서에 들어갈 수준으로 구체적인 추진 과제, 부서 간 역할, 성과지표를 서술하세요.
3. 각 항목은 가독성 좋게 줄바꿈과 글머리 기호(•, -)를 사용해 작성하세요.

[공고 정보]
- 사업명: {notice.get('project_name', '')}
- 주관 부처: {notice.get('ministry', '')}
- 관련 분야: {notice.get('field_category', '')}
- 지원 규모(연구비): {notice.get('funding', '')}
- 신청 마감일: {notice.get('deadline_raw', '')} ({notice.get('dday', '')})
- 추천 주관 부서: {notice.get('recommended_dept', '')}
- 협조 부서: {notice.get('coop_dept', '')}
- 추천 이유: {notice.get('recommend_reason', '')}
- 자격요건 요약: {notice.get('eligibility_summary', '')}
- 자격요건 상세: {json.dumps(notice.get('checklist', {}), ensure_ascii=False)}
- 주요 일정: 공고({notice.get('announce_date', '')}), 발표({notice.get('selection_date', '')}), 시작({notice.get('start_date', '')})
- 주의사항: {notice.get('cautions', '')}
""".strip()

    response = client.models.generate_content(
        model=model_name,
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=DetailedPlanDraft,
            temperature=0.3,
        ),
    )
    return json.loads(response.text) if response.text else {}


@app.route("/download-plan", methods=["POST"])
def download_plan():
    """선택한 공고의 구체적 사업계획안 초안(.doc - MS Word/한글 호환)을 AI로 작성해 내려받습니다."""
    data = request.get_json(silent=True) or {}
    notice = data.get("notice") or {}
    if not notice:
        return jsonify({"error": "계획안을 만들 공고 정보가 없습니다."}), 400

    project_name = notice.get("project_name", "정부지원사업")
    ministry = notice.get("ministry", "[확인 필요]")
    funding = notice.get("funding", "[확인 필요]")
    deadline_raw = notice.get("deadline_raw", "[확인 필요]")
    recommended_dept = notice.get("recommended_dept", "기획처(추천)")
    coop_dept = notice.get("coop_dept", "[확인 필요]")
    cautions = notice.get("cautions", "[확인 필요]")
    chk = notice.get("checklist") or {}

    try:
        draft = generate_detailed_plan_with_ai(notice)
    except Exception:
        draft = {}

    def to_html_paragraphs(text: str, fallback: str) -> str:
        content = (text or fallback).strip()
        lines = [line.strip() for line in content.splitlines() if line.strip()]
        return "".join(f"<p>{line}</p>" for line in lines)

    def chk_line(key: str, label: str) -> str:
        c = chk.get(key) or {}
        return f"<tr><td><b>{label}</b></td><td>{c.get('status', '[확인 필요]')}</td><td>{c.get('detail', '[확인 필요]')}</td></tr>"

    html_doc = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<style>
  body {{ font-family: "맑은 고딕", sans-serif; line-height: 1.65; color: #111; }}
  h1 {{ font-size: 18pt; text-align: center; color: #003876; border-bottom: 2px solid #003876; padding-bottom: 8px; }}
  h2 {{ font-size: 13pt; color: #003876; margin-top: 22px; border-left: 4px solid #003876; padding-left: 8px; }}
  p {{ margin: 5px 0; font-size: 10.5pt; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 8px; font-size: 10pt; }}
  th, td {{ border: 1px solid #888; padding: 7px 9px; text-align: left; }}
  th {{ background-color: #eef2f7; width: 22%; }}
</style>
</head>
<body>
  <h1>[수원대학교] {project_name} 사업계획안 (초안)</h1>
  <h2>1. 사업 기본 개요</h2>
  <table>
    <tr><th>사업명</th><td>{project_name}</td></tr>
    <tr><th>주관 부처</th><td>{ministry}</td></tr>
    <tr><th>지원 규모(연구비)</th><td>{funding}</td></tr>
    <tr><th>신청 마감일</th><td>{deadline_raw} ({notice.get('dday', '')})</td></tr>
    <tr><th>주관 부서(추천)</th><td>{recommended_dept} (협조: {coop_dept})</td></tr>
  </table>

  <h2>2. 추진 배경 및 필요성</h2>
  {to_html_paragraphs(draft.get("background_and_necessity", ""), "• 본 사업의 목적과 수원대학교 중장기 발전계획 연계성을 구체적으로 작성해 주세요.")}

  <h2>3. 사업 목표 및 핵심 추진 전략</h2>
  {to_html_paragraphs(draft.get("vision_and_goals", ""), "• 사업 목표 및 주관·협조 부서별 추진 전략을 작성해 주세요.")}

  <h2>4. 세부 추진 과제 및 산학·지역 협력 방안</h2>
  {to_html_paragraphs(draft.get("detailed_programs", ""), "• 세부 프로그램 및 외부 협력 방안을 작성해 주세요.")}

  <h2>5. 단계별 추진 일정 및 교내 추진 체계</h2>
  <p>• 주요 일정: 공고일({notice.get('announce_date', '[확인 필요]')}) / 선정발표({notice.get('selection_date', '[확인 필요]')}) / 사업시작({notice.get('start_date', '[확인 필요]')})</p>
  {to_html_paragraphs(draft.get("roadmap_and_org", ""), "• 교내 TF 구성 및 단계별 추진 일정을 작성해 주세요.")}

  <h2>6. 예산 운용 계획 및 행정 유의사항</h2>
  {to_html_paragraphs(draft.get("budget_and_risk", ""), "• 국고 지원금 및 대학 대응투자 운용 계획을 작성해 주세요.")}
  <p><b>• 공고 필수 유의사항:</b> {cautions}</p>

  <h2>7. 기대효과 및 성과지표(KPI)</h2>
  {to_html_paragraphs(draft.get("expected_effects", ""), "• 기대효과 및 정량·정성 성과지표를 작성해 주세요.")}

  <h2>8. 수원대 자격요건 사전 점검표</h2>
  <table>
    <tr><th>점검 항목</th><th>판정</th><th>공고문 근거 및 준비사항</th></tr>
    {chk_line("univ_condition", "1. 대학 조건")}
    {chk_line("dept_staff_condition", "2. 학과·인력 조건")}
    {chk_line("external_coop_condition", "3. 외부 협력 조건")}
    {chk_line("matching_fund_condition", "4. 돈(매칭) 조건")}
    {chk_line("document_condition", "5. 서류 조건")}
  </table>
</body>
</html>"""

    output = io.BytesIO(html_doc.encode("utf-8-sig"))
    output.seek(0)
    safe_name = "".join(ch for ch in project_name[:20] if ch.isalnum() or ch in (" ", "_", "-")).strip() or "사업"
    return send_file(
        output,
        as_attachment=True,
        download_name=f"수원대_사업계획안_초안_{safe_name}.doc",
        mimetype="application/msword",
    )


@app.route("/download-budget", methods=["POST"])
def download_budget():
    """선택한 공고의 예산안 산출내역서(.xlsx) 양식을 자동 수식과 함께 내려받습니다."""
    data = request.get_json(silent=True) or {}
    notice = data.get("notice") or {}
    if not notice:
        return jsonify({"error": "예산안을 만들 공고 정보가 없습니다."}), 400

    project_name = notice.get("project_name", "정부지원사업")
    funding = notice.get("funding", "[확인 필요]")

    wb = Workbook()
    ws = wb.active
    ws.title = "예산안_산출내역서"

    title_font = Font(name="맑은 고딕", size=13, bold=True, color="003876")
    header_fill = PatternFill(start_color="003876", end_color="003876", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    bold_font = Font(name="맑은 고딕", size=10, bold=True)
    body_font = Font(name="맑은 고딕", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"[수원대학교] {project_name} 예산안 산출내역서 (초안)"
    ws["A1"].font = title_font
    ws["A2"] = f"공고 지원 규모: {funding} | 단위: 천원 (금액 칸을 입력하면 합계가 자동 계산됩니다)"
    ws["A2"].font = Font(name="맑은 고딕", size=9, color="64748B")

    headers = ["비목 구분", "세부 항목", "국고 지원금(천원)", "대학 대응자금(천원)", "소계(천원)", "산출 근거 / 비고"]
    ws.append([])
    ws.append(headers)  # Row 4

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=4, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[4].height = 26

    budget_rows = [
        ("직접비", "인건비 (전담인력·학생인건비 등)", 0, 0, "참여율 및 인원 기준 산출"),
        ("직접비", "연구장비·재료비 (기자재 및 SW 구축)", 0, 0, "견적서 기준"),
        ("직접비", "연구활동비 (회의비·여비·전문가활용비)", 0, 0, "내부 지급 기준 적용"),
        ("직접비", "위탁·외부협력비 (해당 시)", 0, 0, "외부 협력기관 배정분"),
        ("간접비", "대학 간접비 (산학협력단/학교 기준)", 0, 0, "규정 비율 확인 필요"),
    ]

    start_row = 5
    for idx, (cat, item_name, gov_amt, univ_amt, note) in enumerate(budget_rows):
        r = start_row + idx
        ws.append([cat, item_name, gov_amt, univ_amt, f"=C{r}+D{r}", note])
        for c_idx in range(1, 7):
            cell = ws.cell(row=r, column=c_idx)
            cell.border = border
            cell.font = body_font
            if c_idx in (3, 4, 5):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 24

    total_row = start_row + len(budget_rows)
    ws.append([
        "합계",
        "총 사업비",
        f"=SUM(C{start_row}:C{total_row-1})",
        f"=SUM(D{start_row}:D{total_row-1})",
        f"=SUM(E{start_row}:E{total_row-1})",
        "자동 합산",
    ])
    for c_idx in range(1, 7):
        cell = ws.cell(row=total_row, column=c_idx)
        cell.fill = total_fill
        cell.font = bold_font
        cell.border = border
        if c_idx in (3, 4, 5):
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[total_row].height = 26

    widths = [14, 34, 18, 20, 18, 32]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    safe_name = "".join(ch for ch in project_name[:20] if ch.isalnum() or ch in (" ", "_", "-")).strip() or "사업"
    return send_file(
        output,
        as_attachment=True,
        download_name=f"수원대_예산안_양식_{safe_name}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    port = int(os.getenv("PORT", 5000))
    app.run(debug=True, host="127.0.0.1", port=port)
