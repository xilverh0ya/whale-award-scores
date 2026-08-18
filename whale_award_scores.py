#!/usr/bin/env python3
"""구글폼 응답 엑셀에서 개인정보 고래상 평가 점수와 순위를 계산한다."""

from __future__ import annotations

import argparse
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# -----------------------------------------------------------------------------
# 평가 대상 설정
# -----------------------------------------------------------------------------
# Google Forms 응답 엑셀의 평가 항목 헤더는 아래와 같은 형태입니다.
#
#   기획팀(담당자...) [국민체감도·공공성(30/20/10)]
#   임수연 사무관 [성과의 파급력(25/20/15)]
#
# 따라서 기존처럼 헤더가 a, b, c... 로 시작한다고 가정하지 않고,
# 실제 평가 대상명으로 후보를 식별한 뒤 내부 코드(a~i)로 변환합니다.
CANDIDATE_DEFINITIONS: dict[str, dict[str, object]] = {
    "a": {
        "name": "기획팀",
        "header_prefixes": ("기획팀",),
    },
    "b": {
        "name": "국외출장팀",
        "header_prefixes": ("국외출장팀",),
    },
    "c": {
        "name": "법제팀",
        "header_prefixes": ("법제팀",),
    },
    "d": {
        "name": "임수연 사무관",
        "header_prefixes": ("임수연 사무관",),
    },
    "e": {
        "name": "전창민 사무관",
        "header_prefixes": ("전창민 사무관",),
    },
    "f": {
        "name": "윤상은 주무관",
        "header_prefixes": ("윤상은 주무관",),
    },
    "g": {
        "name": "인력·예산팀",
        "header_prefixes": ("인력·예산팀",),
    },
    "h": {
        "name": "공공실태점검팀",
        "header_prefixes": ("공공실태점검팀",),
    },
    "i": {
        "name": "전략기획팀",
        "header_prefixes": ("전략기획팀",),
    },
}

CANDIDATES = tuple(CANDIDATE_DEFINITIONS.keys())


# -----------------------------------------------------------------------------
# 평가자별 가중치 및 상피제 설정
# -----------------------------------------------------------------------------
EVALUATOR_WEIGHTS = {
    "차관님": 0.3,
    "사무처장님": 0.2,
    "대변인님": 0.1,
    "기획조정관님": 0.1,
    "정책국장님": 0.1,
    "조사국장님": 0.1,
    "예방조정심의관님": 0.1,
    "마이데이터 추진단장님": 0.1,
}

EXCLUSIONS = {
    "차관님": set(),
    "사무처장님": set(),
    "대변인님": set(),
    "기획조정관님": {"a", "b"},
    "정책국장님": {"c", "d"},
    "조사국장님": {"e", "f"},
    "예방조정심의관님": {"g", "h"},
    "마이데이터 추진단장님": {"i"},
}

# 구글폼 또는 안내문에서 사용될 수 있는 직책 표기 차이를 흡수합니다.
ROLE_ALIASES = {
    "기조관님": "기획조정관님",
    "사전예방심의관님": "예방조정심의관님",
    "예방조정심의관님": "예방조정심의관님",
    "마이데이터추진단장님": "마이데이터 추진단장님",
}

# 실제 Google Forms 헤더 구조를 해석합니다.
# 예:
#   기획팀(김OO·이OO 사무관) [국민체감도·공공성(30/20/10)]
#   임수연 사무관 [기여도(10/6/3)]
#
# 동일한 질문명이 여러 섹션에 반복될 경우 일부 내보내기 형식에서
# 끝에 숫자가 붙을 수 있으므로 " ...] 2" 형태도 허용합니다.
HEADER_PATTERN = re.compile(
    r"^(.*?)\s*\[(.+?)\((\d+)\s*/\s*(\d+)\s*/\s*(\d+)\)\](?:\s+\d+)?$"
)

LEVEL_INDEX = {"상": 0, "중": 1, "하": 2}

TITLE_FILL = PatternFill("solid", fgColor="1F4E78")
SUBTITLE_FILL = PatternFill("solid", fgColor="D9EAF7")
WHITE_BOLD = Font(color="FFFFFF", bold=True)


def normalize_role(value: object) -> str:
    """평가자 직책 표기를 프로그램 내부 표준 명칭으로 정규화합니다."""
    role = str(value or "").strip()
    return ROLE_ALIASES.get(role, role)


def normalize_text(value: object) -> str:
    """헤더 비교를 위해 불필요한 공백 차이를 제거합니다."""
    return re.sub(r"\s+", " ", str(value or "").strip())


def candidate_name(candidate_code: str) -> str:
    """내부 후보 코드(a~i)를 사용자에게 표시할 실제 명칭으로 변환합니다."""
    definition = CANDIDATE_DEFINITIONS.get(candidate_code)
    if not definition:
        return candidate_code
    return str(definition["name"])


def resolve_candidate_code(candidate_label: str) -> str | None:
    """Google Forms 헤더의 평가 대상 문구를 내부 후보 코드(a~i)로 변환합니다.

    팀 후보의 경우 괄호 안 담당자 명단이 변경되어도 동작하도록
    고정된 팀명으로 시작하는지만 확인합니다.
    """
    normalized_label = normalize_text(candidate_label)

    for code, definition in CANDIDATE_DEFINITIONS.items():
        prefixes = definition["header_prefixes"]
        for prefix in prefixes:
            normalized_prefix = normalize_text(prefix)
            if normalized_label.startswith(normalized_prefix):
                return code

    return None


def parse_timestamp(value: object) -> datetime:
    """응답 타임스탬프를 비교 가능한 datetime으로 변환합니다."""
    if isinstance(value, datetime):
        return value
    if value is None:
        return datetime.min

    text = str(value).strip()
    if not text:
        return datetime.min

    # openpyxl이 날짜 셀을 datetime으로 반환하는 것이 일반적이지만,
    # 문자열로 전달되는 경우도 대비하여 ISO 형식을 우선 처리합니다.
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        pass

    # Google Forms/Excel에서 흔히 보이는 날짜 문자열 형식을 추가로 처리합니다.
    for date_format in (
        "%Y. %m. %d. %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
    ):
        try:
            return datetime.strptime(text, date_format)
        except ValueError:
            continue

    return datetime.min


def read_latest_responses(
    input_path: Path,
) -> tuple[list[object], dict[str, tuple[object, ...]]]:
    """응답 엑셀에서 직책별 가장 최근 응답 한 건씩을 읽습니다."""
    workbook = load_workbook(input_path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = list(sheet.iter_rows(values_only=True))
    workbook.close()

    if not rows:
        raise ValueError("응답 시트가 비어 있습니다.")

    headers = list(rows[0])

    if len(headers) < 3:
        raise ValueError("응답 엑셀의 열 수가 부족합니다. 타임스탬프, 직책, 평가 항목을 확인해 주세요.")

    latest: dict[str, tuple[object, ...]] = {}
    latest_time: dict[str, datetime] = {}

    for row in rows[1:]:
        role = normalize_role(row[1] if len(row) > 1 else None)
        if not role:
            continue

        timestamp = parse_timestamp(row[0] if row else None)
        if role not in latest or timestamp >= latest_time[role]:
            latest[role] = row
            latest_time[role] = timestamp

    return headers, latest


def parse_evaluation_headers(
    headers: list[object],
) -> tuple[dict[int, tuple[str, str, tuple[int, int, int]]], list[str]]:
    """Google Forms 평가 항목 헤더를 열 번호별 평가 정보로 변환합니다."""
    errors: list[str] = []
    parsed_headers: dict[int, tuple[str, str, tuple[int, int, int]]] = {}

    # A열=타임스탬프, B열=직책이므로 C열부터 평가 항목입니다.
    for index, header in enumerate(headers[2:], start=2):
        header_text = normalize_text(header)

        if not header_text:
            # 완전히 빈 헤더는 평가 대상이 아니므로 건너뜁니다.
            continue

        match = HEADER_PATTERN.match(header_text)
        if not match:
            errors.append(f"해석할 수 없는 평가 항목 헤더: {header!r}")
            continue

        candidate_label, item, high, middle, low = match.groups()
        candidate = resolve_candidate_code(candidate_label)

        if candidate is None:
            errors.append(f"등록되지 않은 피평가자 헤더: {candidate_label!r}")
            continue

        parsed_headers[index] = (
            candidate,
            item.strip(),
            (int(high), int(middle), int(low)),
        )

    if not parsed_headers:
        errors.append("인식된 평가 항목이 없습니다. Google Forms 응답 엑셀의 헤더를 확인해 주세요.")

    return parsed_headers, errors


def calculate_scores(
    headers: list[object], responses: dict[str, tuple[object, ...]]
) -> tuple[list[dict[str, object]], list[dict[str, object]], list[str]]:
    """평가자별 원점수, 가중점수, 후보별 최종점수와 순위를 계산합니다."""
    errors: list[str] = []
    details: list[dict[str, object]] = []

    # 필수 평가자 응답 존재 여부를 먼저 검증합니다.
    missing_roles = set(EVALUATOR_WEIGHTS) - set(responses)
    unknown_roles = set(responses) - set(EVALUATOR_WEIGHTS)

    if missing_roles:
        errors.append("응답이 없는 평가자: " + ", ".join(sorted(missing_roles)))
    if unknown_roles:
        errors.append("알 수 없는 평가자: " + ", ".join(sorted(unknown_roles)))

    # 실제 Google Forms 헤더 구조를 파싱합니다.
    parsed_headers, header_errors = parse_evaluation_headers(headers)
    errors.extend(header_errors)

    evaluator_candidate_scores: dict[tuple[str, str], int] = defaultdict(int)
    evaluator_candidate_counts: dict[tuple[str, str], int] = defaultdict(int)

    for role, row in responses.items():
        if role not in EVALUATOR_WEIGHTS:
            continue

        # 같은 평가자가 동일 후보/동일 항목에 두 번 값을 넣었는지 확인합니다.
        # Google Forms 분기 때문에 동일한 헤더가 여러 섹션에 반복되지만,
        # 정상 응답에서는 해당 평가자에게 해당되는 한 섹션에만 값이 존재합니다.
        seen_items: set[tuple[str, str]] = set()

        for column_index, (candidate, item, points) in parsed_headers.items():
            value = row[column_index] if column_index < len(row) else None
            if value is None or str(value).strip() == "":
                continue

            level = str(value).strip()
            display_name = candidate_name(candidate)

            if level not in LEVEL_INDEX:
                errors.append(
                    f"{role} / {display_name} / {item}: 알 수 없는 평가값 {value!r}"
                )
                continue

            if candidate in EXCLUSIONS[role]:
                errors.append(f"{role}가 상피 대상인 {display_name}을(를) 평가했습니다.")
                continue

            item_key = (candidate, item)
            if item_key in seen_items:
                errors.append(f"{role} / {display_name} / {item}: 중복 응답이 있습니다.")
                continue

            seen_items.add(item_key)
            score = points[LEVEL_INDEX[level]]
            evaluator_candidate_scores[(role, candidate)] += score
            evaluator_candidate_counts[(role, candidate)] += 1

        # 각 평가자는 상피 대상을 제외한 모든 후보를 정확히 5개 항목으로 평가해야 합니다.
        for candidate in CANDIDATES:
            count = evaluator_candidate_counts[(role, candidate)]
            display_name = candidate_name(candidate)

            if candidate in EXCLUSIONS[role]:
                if count:
                    errors.append(
                        f"{role} / {display_name}: 상피 대상인데 {count}개 항목이 입력됐습니다."
                    )
            elif count != 5:
                errors.append(
                    f"{role} / {display_name}: 평가 항목이 {count}개입니다(정상값 5개)."
                )

    # 평가자별 상세 점수를 생성합니다.
    for candidate in CANDIDATES:
        display_name = candidate_name(candidate)

        for role, weight in EVALUATOR_WEIGHTS.items():
            excluded = candidate in EXCLUSIONS[role]
            raw_score = evaluator_candidate_scores[(role, candidate)] if not excluded else None

            details.append(
                {
                    "피평가자 코드": candidate,
                    "피평가자": display_name,
                    "평가자": role,
                    "상피여부": "제외" if excluded else "",
                    "원점수": raw_score,
                    "가중치": weight,
                    "가중점수": None if raw_score is None else raw_score * weight,
                    "항목수": evaluator_candidate_counts[(role, candidate)],
                }
            )

    # 후보별 최종점수를 계산합니다.
    summaries: list[dict[str, object]] = []

    for candidate in CANDIDATES:
        display_name = candidate_name(candidate)
        candidate_details = [
            detail
            for detail in details
            if detail["피평가자 코드"] == candidate and not detail["상피여부"]
        ]

        weight_sum = sum(float(detail["가중치"]) for detail in candidate_details)
        weighted_score = sum(float(detail["가중점수"] or 0) for detail in candidate_details)

        if abs(weight_sum - 1.0) > 1e-9:
            errors.append(
                f"{display_name}: 유효 평가자 가중치 합이 {weight_sum:.3f}입니다(정상값 1.000)."
            )

        summaries.append(
            {
                "피평가자 코드": candidate,
                "피평가자": display_name,
                "최종점수": weighted_score,
                "유효 평가자 수": len(candidate_details),
                "가중치 합": weight_sum,
            }
        )

    # 동점자는 같은 순위를 부여하고 다음 순위는 건너뛰는 경쟁 순위 방식입니다.
    # 예: 1, 2, 3, 3, 5
    ordered_scores = sorted(
        (float(summary["최종점수"]) for summary in summaries),
        reverse=True,
    )
    rank_by_score = {
        score: ordered_scores.index(score) + 1
        for score in set(ordered_scores)
    }

    for summary in summaries:
        summary["순위"] = rank_by_score[float(summary["최종점수"])]

    summaries.sort(
        key=lambda item: (
            int(item["순위"]),
            str(item["피평가자"]),
        )
    )

    return summaries, details, errors


def style_sheet(sheet, widths: dict[int, float]) -> None:
    """결과 엑셀 시트에 공통 서식을 적용합니다."""
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for cell in sheet[1]:
        cell.fill = TITLE_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for column, width in widths.items():
        sheet.column_dimensions[get_column_letter(column)].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")


def write_results(
    output_path: Path,
    summaries: list[dict[str, object]],
    details: list[dict[str, object]],
    errors: list[str],
) -> None:
    """계산 결과를 순위/평가자별 점수/검증 시트로 저장합니다."""
    workbook = Workbook()

    # -------------------------------------------------------------------------
    # 1. 순위 시트
    # -------------------------------------------------------------------------
    summary_sheet = workbook.active
    summary_sheet.title = "순위"
    summary_sheet.append(
        ["순위", "피평가자", "코드", "최종점수", "유효 평가자 수", "가중치 합"]
    )

    for row in summaries:
        summary_sheet.append(
            [
                row["순위"],
                row["피평가자"],
                row["피평가자 코드"],
                row["최종점수"],
                row["유효 평가자 수"],
                row["가중치 합"],
            ]
        )

    style_sheet(
        summary_sheet,
        {1: 10, 2: 22, 3: 10, 4: 14, 5: 18, 6: 14},
    )

    for cell in summary_sheet["D"][1:]:
        cell.number_format = "0.000"
    for cell in summary_sheet["F"][1:]:
        cell.number_format = "0.000"

    # -------------------------------------------------------------------------
    # 2. 평가자별 점수 시트
    # -------------------------------------------------------------------------
    detail_sheet = workbook.create_sheet("평가자별 점수")
    detail_sheet.append(
        [
            "피평가자",
            "코드",
            "평가자",
            "상피여부",
            "원점수",
            "가중치",
            "가중점수",
            "항목수",
        ]
    )

    for row in details:
        detail_sheet.append(
            [
                row["피평가자"],
                row["피평가자 코드"],
                row["평가자"],
                row["상피여부"],
                row["원점수"],
                row["가중치"],
                row["가중점수"],
                row["항목수"],
            ]
        )

    style_sheet(
        detail_sheet,
        {1: 22, 2: 10, 3: 30, 4: 12, 5: 12, 6: 12, 7: 14, 8: 12},
    )

    for cell in detail_sheet["F"][1:]:
        cell.number_format = "0.0"
    for cell in detail_sheet["G"][1:]:
        cell.number_format = "0.000"

    # -------------------------------------------------------------------------
    # 3. 검증 시트
    # -------------------------------------------------------------------------
    check_sheet = workbook.create_sheet("검증")
    check_sheet.append(["검증 결과", "내용"])

    if errors:
        for error in errors:
            check_sheet.append(["확인 필요", error])
    else:
        check_sheet.append(
            [
                "정상",
                "평가자, 상피제, 평가 항목 수, 헤더 인식, 가중치 합 검증을 통과했습니다.",
            ]
        )

    style_sheet(check_sheet, {1: 16, 2: 100})
    check_sheet["A2"].fill = SUBTITLE_FILL

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()


def main() -> None:
    """명령행에서 직접 실행할 때 사용하는 진입점입니다."""
    parser = argparse.ArgumentParser(description="개인정보 고래상 평가 결과 계산")
    parser.add_argument("input", type=Path, help="구글폼 응답 XLSX 파일")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="결과 XLSX 파일 경로(기본값: 입력파일명_평가결과.xlsx)",
    )
    args = parser.parse_args()

    input_path = args.input.resolve()
    output_path = (
        args.output.resolve()
        if args.output
        else input_path.with_name(f"{input_path.stem}_평가결과.xlsx")
    )

    headers, responses = read_latest_responses(input_path)
    summaries, details, errors = calculate_scores(headers, responses)
    write_results(output_path, summaries, details, errors)

    print(f"결과 파일: {output_path}")
    print(f"검증 결과: {'정상' if not errors else f'확인 필요 {len(errors)}건'}")

    for summary in summaries:
        print(
            f"{summary['순위']:>2}위  "
            f"{summary['피평가자']}({summary['피평가자 코드']}): "
            f"{summary['최종점수']:.3f}점"
        )

    if errors:
        for error in errors:
            print(f"- {error}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
