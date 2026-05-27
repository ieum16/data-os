import io
from pathlib import Path

import pandas as pd

from app import analyze_upload, build_report, make_chart, chart_spec_from_dict, get_job, normalize_report_payload


def sample_dataframe():
    return pd.DataFrame(
        {
            "날짜": pd.date_range("2026-01-01", periods=12, freq="ME"),
            "채널": ["검색", "검색", "소셜", "소셜", "이메일", "검색", "소셜", "이메일", "검색", "소셜", "이메일", "검색"],
            "매출": [1200, 1350, 980, 1100, 760, 1500, 1420, 900, 1700, 1600, 1050, 1850],
            "광고비": [300, 320, 280, 300, 150, 360, 350, 180, 390, 370, 210, 420],
        }
    )


def test_csv_flow():
    df = sample_dataframe()
    payload = df.to_csv(index=False).encode("utf-8-sig")
    result = analyze_upload("sample.csv", payload)
    assert result["job_id"]
    assert result["profile"]["row_count"] == 12
    assert result["profile"]["date_columns"]
    assert result["charts"]


def test_xlsx_report_flow():
    df = sample_dataframe()
    buffer = io.BytesIO()
    df.to_excel(buffer, index=False)
    result = analyze_upload("sample.xlsx", buffer.getvalue())
    job_id = result["job_id"]
    job = get_job(job_id)
    scatter = make_chart(
        job,
        chart_spec_from_dict(
            {
                "chart_type": "scatter",
                "x": "광고비",
                "y": "매출",
                "title": "광고비 vs 매출",
            }
        ),
    )
    report = build_report(job_id, [result["charts"][0]["id"], scatter["id"]])
    assert Path(job.files["docx"]).exists()
    assert Path(job.files["pdf"]).exists()
    assert report["downloads"]["docx"].endswith(job_id)


def test_malformed_ai_payload_falls_back():
    fallback = {
        "summary": "기본 요약",
        "insights": ["인사이트 1", "인사이트 2", "인사이트 3"],
        "actions": ["액션 1", "액션 2", "액션 3"],
    }
    normalized = normalize_report_payload({"note": "summary 키가 없는 응답"}, fallback)
    assert normalized["summary"] == "기본 요약"
    assert normalized["insights"] == fallback["insights"]
    assert normalized["actions"] == fallback["actions"]


if __name__ == "__main__":
    test_csv_flow()
    test_xlsx_report_flow()
    test_malformed_ai_payload_falls_back()
    print("All tests passed")
