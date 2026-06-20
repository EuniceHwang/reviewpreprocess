import re
from pathlib import Path

import pandas as pd


INPUT_FILE = "data/원본상품평.xlsx"
OUTPUT_FILE = "data/정리된_상품평.xlsx"


def normalize_text(value) -> str:
    """
    셀 값을 문자열로 정리한다.
    줄바꿈은 공백으로 바꾸고, None/NaN은 빈 문자열로 처리한다.
    """
    if pd.isna(value):
        return ""
    return str(value).replace("\n", " ").strip()


def is_date_text(text: str) -> bool:
    """
    날짜 형식인지 확인한다.
    예: 2026.01.31 / 2026-01-31 / 2026/01/31
    """
    return bool(re.fullmatch(r"\d{4}[./-]\d{2}[./-]\d{2}", text))


def normalize_date(text: str) -> str:
    """
    날짜 포맷을 YYYY-MM-DD로 통일한다.
    """
    return text.replace(".", "-").replace("/", "-")


def is_rating_text(text: str) -> bool:
    """
    별점 형식인지 확인한다.
    """
    text = text.strip()

    if text in {"1", "2", "3", "4", "5"}:
        return True

    star_count = text.count("★")
    return 1 <= star_count <= 5


def normalize_rating(text: str) -> str:
    """
    별점을 1~5 문자열로 정리한다.
    """
    text = text.strip()

    if text in {"1", "2", "3", "4", "5"}:
        return text

    star_count = text.count("★")
    if 1 <= star_count <= 5:
        return str(star_count)

    match = re.search(r"([1-5])", text)
    if match:
        return match.group(1)

    return ""


def looks_like_author(text: str) -> bool:
    """
    작성자명처럼 보이는 값인지 판별한다.
    """
    text = text.strip()

    if not text:
        return False

    # 너무 길면 작성자명 아닐 가능성 높음
    if len(text) > 20:
        return False

    # 공백 없는 짧은 한글/영문 이름
    if re.fullmatch(r"[A-Za-z가-힣·.\-_*]+", text):
        return True

    # 공백 1개 포함한 영문 이름
    if re.fullmatch(r"[A-Za-z]+ [A-Za-z]+", text):
        return True

    return False


def is_invalid_review_text(text: str) -> bool:
    """
    상품평으로 저장하면 안 되는 텍스트인지 판별한다.
    """
    text = text.strip()

    if not text:
        return True

    # 포함만 되어도 제거
    invalid_keywords = [
        "등록된 상품평이 없습니다",
        "등록된 내용이 없습니다",
        "상품평 이미지",
    ]

    for keyword in invalid_keywords:
        if keyword in text:
            return True

    # 숫자만 있는 경우 제거
    if re.fullmatch(r"\d+", text):
        return True

    return False

def looks_like_real_review(text: str) -> bool:
    """
    실제 상품평 본문처럼 보이는 텍스트인지 판별한다.
    """
    text = text.strip()

    if is_invalid_review_text(text):
        return False

    if looks_like_author(text):
        return False

    # 너무 짧은 텍스트 제거
    if len(text) < 8:
        return False

    return True

def clean_reviews_excel(input_file: str, output_file: str):
    """
    복붙된 쿠팡 상품평 엑셀을 읽어
    날짜 / 별점 / 상품명 / 상품평 만 정리해서 새 엑셀로 저장한다.
    """
    input_path = Path(input_file)
    output_path = Path(output_file)

    if not input_path.exists():
        raise FileNotFoundError(f"입력 파일을 찾을 수 없습니다: {input_file}")

    # 헤더 없이 그대로 읽기
    df = pd.read_excel(input_path, header=None)

    if df.empty:
        raise ValueError("엑셀 파일에 데이터가 없습니다.")

    print(f"[INFO] 원본 행 수: {len(df)}")

    reviews = []
    current_review = None
    after_rating = False  # 별점 이후 구간인지 표시

    for idx, row in df.iterrows():
        col_a = normalize_text(row[0]) if 0 in row.index else ""
        col_b = normalize_text(row[1]) if 1 in row.index else ""

        # 1) B열에 날짜가 나오면 새 리뷰 시작
        if is_date_text(col_b):
            if current_review and current_review["상품평"]:
                reviews.append(current_review)

            current_review = {
                "날짜": normalize_date(col_b),
                "별점": "",
                "상품명": "",
                "상품평": "",
            }
            after_rating = False
            continue

        # 리뷰 블록 시작 전이면 무시
        if current_review is None:
            continue

        # 2) 상품명: B열에 상품명이 들어오는 첫 줄 사용
        if col_b and not current_review["상품명"]:
            current_review["상품명"] = col_b
            continue

        # 3) 별점: A열의 숫자 1~5 또는 별문자
        if col_a and is_rating_text(col_a) and not current_review["별점"]:
            current_review["별점"] = normalize_rating(col_a)
            after_rating = True
            continue

        # 4) 별점 이후에 나오는 값들 중에서 실제 상품평처럼 보이는 첫 텍스트만 저장
        if after_rating and col_a and not current_review["상품평"]:
            if "등록된 상품평이 없습니다" in col_a:
                continue
            if looks_like_real_review(col_a) and not is_invalid_review_text(col_a):
                current_review["상품평"] = col_a

    # 마지막 리뷰 저장
    if current_review and current_review["상품평"]:
        reviews.append(current_review)

    cleaned_df = pd.DataFrame(reviews)

    if cleaned_df.empty:
        raise ValueError("리뷰 데이터를 찾지 못했습니다. 엑셀 구조를 다시 확인하세요.")

    # 불필요한 행 삭제
    cleaned_df = cleaned_df[
        ~cleaned_df["상품평"].astype(str).str.contains("등록된 상품평이 없습니다", na=False)
    ]

    cleaned_df = cleaned_df[
        ~cleaned_df["상품평"].astype(str).str.contains("등록된 내용이 없습니다", na=False)
    ]

    cleaned_df = cleaned_df[
        ~cleaned_df["상품평"].astype(str).str.contains("상품평 이미지", na=False)
    ]

    # 작성자명처럼 보이는 값 삭제
    cleaned_df = cleaned_df[
        ~cleaned_df["상품평"].astype(str).apply(looks_like_author)
    ]

    # 빈값 제거
    cleaned_df = cleaned_df[
        cleaned_df["상품평"].astype(str).str.strip() != ""
    ]

    cleaned_df = cleaned_df.reset_index(drop=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    cleaned_df.to_excel(output_path, index=False)

    # CSV로도 저장 (ChatGPT 분석용)
    csv_output = output_path.with_suffix('.csv')
    cleaned_df.to_csv(csv_output, index=False, encoding='utf-8-sig')
    print(f"[INFO] CSV 파일도 저장됨: {csv_output}")

    print(f"[INFO] 정리 완료: {output_file}")
    print(f"[INFO] 총 리뷰 수: {len(cleaned_df)}건")
    print(cleaned_df.head(10))


if __name__ == "__main__":
    clean_reviews_excel(INPUT_FILE, OUTPUT_FILE)