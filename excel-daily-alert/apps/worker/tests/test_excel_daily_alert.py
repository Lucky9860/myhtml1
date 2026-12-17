"""Tests for the Excel daily diff alert workflow's pure logic."""

import base64
import io
from datetime import datetime, timezone

import openpyxl
import pytest

from worker.workflows.excel_daily_alert import (
    FIELD_NAMES,
    AlertInput,
    build_draft_html,
    diff_report_rows,
    parse_xlsx_rows,
)


def _make_xlsx(rows: list[tuple]) -> bytes:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["STATUS_DATE", "CONTAINER", "CON_STATUS", "STATUS_DESCRIPTION", "CON_LOCATION", "COUNTRY", "LOC_TYPE", "HUB", "SIZE_TYPE", "RESOURCE_TYPE", "CONTAINER_TYPE", "LEASE_TYPE", "CURRENT_DAYS_DIFF", "IDLE_DAYS_CATEGORY"])
    for row in rows:
        sheet.append(list(row))
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


@pytest.fixture()
def sample_rows() -> list[tuple]:
    return [
        (
            datetime(2026, 10, 29),
            "SGCU9103158",
            "MEA",
            "Empty In Depot Available",
            "USCHSDCMC",
            "US",
            "Depot",
            "EASTERN",
            "40HC",
            "HC",
            "Dry",
            "Y",
            49,
            "31-60 days",
        ),
        (
            datetime(2026, 8, 24),
            "SGRU2261484",
            "MDE",
            "Discharged Empty",
            "USCHSMNCT",
            "US",
            "Terminal",
            "EASTERN",
            "20ST",
            "ST",
            "Dry",
            "L",
            115,
            "91-180 days",
        ),
    ]


def test_parse_xlsx_rows(sample_rows: list[tuple]) -> None:
    rows = parse_xlsx_rows(_make_xlsx(sample_rows))
    assert [r[0] for r in rows] == ["SGCU9103158", "SGRU2261484"]
    assert rows[0][1] == "2026-10-29"
    assert rows[1][1] == "2026-08-24"
    assert rows[0][5] == "49"
    assert len(rows[0]) == len(FIELD_NAMES)


def test_parse_xlsx_rows_skip_blank(sample_rows: list[tuple]) -> None:
    data = _make_xlsx([*sample_rows, (None, None, None, None, None, None, None, None, None, None, None, None, None, None)])
    rows = parse_xlsx_rows(data)
    assert len(rows) == 2


async def test_diff_added_removed_changed() -> None:
    yesterday = [
        ["AAA111", "2026-12-01", "Empty In Depot Available", "USNYCNJSA", "EASTERN", "60", "31-60 days"],
        ["BBB222", "2026-12-01", "Discharged Empty", "USLAXDICE", "WESTERN", "30", "31-60 days"],
    ]
    today = [
        ["AAA111", "2026-12-01", "Empty In Depot Available", "USNYCNJSA", "EASTERN", "75", "31-60 days"],
        ["CCC333", "2026-12-02", "Discharged Empty", "USCHSMNCT", "EASTERN", "5", "1-30 days"],
    ]
    result = await diff_report_rows(today, yesterday, datetime(2026, 12, 16, tzinfo=timezone.utc))
    assert [row["container"] for row in result.added] == ["CCC333"]
    assert [row["container"] for row in result.removed] == ["BBB222"]
    assert [(c["container"], c["field"], c["old"], c["new"]) for c in result.changed] == [
        ("AAA111", "days_idle", "60", "75")
    ]
    assert result.today_count == 2
    assert result.yesterday_count == 2
    assert result.has_changes


async def test_diff_identical_rows_has_no_changes() -> None:
    rows = [["AAA111", "2026-12-01", "Empty In Depot Available", "USNYCNJSA", "EASTERN", "60", "31-60 days"]]
    result = await diff_report_rows(rows, [list(rows[0])], None)
    assert not result.has_changes


def test_build_draft_html_escapes_and_summarizes() -> None:
    from worker.workflows.excel_daily_alert import DiffResult

    diff = DiffResult(
        added=[{"container": "<X1>", "status_date": "2026-12-17"}],
        removed=[],
        changed=[{"container": "AAA111", "field": "days_idle", "old": "60", "new": "75"}],
        today_count=10,
        yesterday_count=10,
        compared_to=datetime(2026, 12, 16, tzinfo=timezone.utc),
    )
    html = build_draft_html(
        "US Empty Idle Report is available",
        datetime(2026, 12, 17, 2, 12, tzinfo=timezone.utc),
        diff.compared_to,
        diff,
    )
    assert "<b>10</b> containers" in html
    assert "AAA111" in html
    assert "&lt;X1&gt;" in html


def test_alert_input_defaults() -> None:
    data = AlertInput()
    assert data.sender == "SSC.LTAWADE@cma-cgm.com"
    assert data.dry_run is False
    assert data.lookback_hours == 36
