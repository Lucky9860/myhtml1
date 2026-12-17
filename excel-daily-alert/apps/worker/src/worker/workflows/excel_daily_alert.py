"""Daily diff alert for the "US Empty Idle Report" Excel email.

Each run (scheduled or manual) finds the latest report email in the Outlook
inbox, extracts its Excel attachment, compares it with the previous report,
and creates an Outlook draft describing what changed. Set ``dry_run`` to
return the draft content without creating it.
"""

import base64
import html
import io
import json
import re
from datetime import datetime, timedelta, timezone
from typing import Any

import mistralai.workflows as workflows
import pydantic
from mistralai.workflows import Depends
from mistralai.workflows.plugins.mistralai.connectors import (
    ConnectorClient,
    connector,
    uses_connectors,
)

outlook = connector("outlook", run_as="deployment")

DEFAULT_SENDER = "SSC.LTAWADE@cma-cgm.com"
DEFAULT_SUBJECT = "US Empty Idle Report is available"
DEFAULT_RECIPIENT = "SSC.LTAWADE@cma-cgm.com"

# (Excel column index, output field) — the report has 14 columns; we keep these seven.
ROW_COLUMNS: tuple[tuple[int, str], ...] = (
    (1, "container"),
    (0, "status_date"),
    (3, "status_description"),
    (4, "location"),
    (7, "hub"),
    (12, "days_idle"),
    (13, "idle_category"),
)
FIELD_NAMES: tuple[str, ...] = tuple(name for _index, name in ROW_COLUMNS)

_SUBJECT_DATE_RE = re.compile(r"Date:\s*(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z)")


class AlertInput(pydantic.BaseModel):
    sender: str = DEFAULT_SENDER
    subject_contains: str = DEFAULT_SUBJECT
    recipient: str = DEFAULT_RECIPIENT
    lookback_hours: int = 36
    min_gap_hours: float = 20.0
    dry_run: bool = False


class ReportRef(pydantic.BaseModel):
    message_id: str
    received_at: datetime


class ReportRows(pydantic.BaseModel):
    message_id: str
    received_at: datetime
    file_name: str
    rows: list[list[str]]


class DiffResult(pydantic.BaseModel):
    added: list[dict[str, str]] = pydantic.Field(default_factory=list)
    removed: list[dict[str, str]] = pydantic.Field(default_factory=list)
    changed: list[dict[str, str]] = pydantic.Field(default_factory=list)
    today_count: int = 0
    yesterday_count: int = 0
    compared_to: datetime | None = None

    @property
    def has_changes(self) -> bool:
        return bool(self.added or self.removed or self.changed)


class AlertResult(pydantic.BaseModel):
    status: str
    today_received: datetime | None = None
    compared_to: datetime | None = None
    today_count: int = 0
    yesterday_count: int = 0
    added: int = 0
    removed: int = 0
    changed: int = 0
    draft_id: str | None = None
    draft_subject: str | None = None
    draft_html: str | None = None


def _parse_call_result(raw: dict[str, Any]) -> Any:
    content = raw.get("content") or []
    for item in content:
        if item.get("type") == "text":
            return json.loads(item["text"])
    raise ValueError(f"connector result has no text content: {list(raw.keys())}")


def _parse_iso(value: str) -> datetime:
    return datetime.fromisoformat(value.replace("Z", "+00:00"))


@workflows.activity(
    name="find-report-emails",
    start_to_close_timeout=timedelta(minutes=5),
)
async def find_report_emails(
    sender: str,
    subject_contains: str,
    after: datetime,
    client: ConnectorClient = Depends(outlook),
) -> list[ReportRef]:
    raw = await client.call_tool(
        tool_name="search_outlook",
        arguments={
            "query": subject_contains,
            "message_from": sender,
            "has_attachments": True,
            "folder_id": "inbox",
            "after": after.strftime("%Y-%m-%d"),
            "limit": 30,
        },
    )
    payload = _parse_call_result(raw)
    results = payload.get("results", payload) if isinstance(payload, dict) else payload
    refs: list[ReportRef] = []
    for item in results.values() if isinstance(results, dict) else results:
        snippets = " ".join(item.get("snippets") or [])
        match = _SUBJECT_DATE_RE.search(snippets)
        if not match:
            continue
        refs.append(
            ReportRef(
                message_id=item["metadata"]["message_id"],
                received_at=_parse_iso(match.group(1)),
            )
        )
    refs.sort(key=lambda ref: ref.received_at, reverse=True)
    return refs


def parse_xlsx_rows(data: bytes) -> list[list[str]]:
    import openpyxl

    workbook = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    rows: list[list[str]] = []
    for index, row in enumerate(sheet.iter_rows(values_only=True)):
        if index == 0:
            continue
        if row is None or not row[1]:
            continue
        cells: list[str] = []
        for excel_index, _name in ROW_COLUMNS:
            value = row[excel_index]
            if value is None:
                cells.append("")
            elif isinstance(value, datetime):
                cells.append(value.date().isoformat())
            else:
                cells.append(str(value).strip())
        rows.append(cells)
    workbook.close()
    rows.sort(key=lambda cells: cells[0])
    return rows


@workflows.activity(
    name="extract-report-rows",
    start_to_close_timeout=timedelta(minutes=10),
)
async def extract_report_rows(
    message_id: str,
    client: ConnectorClient = Depends(outlook),
) -> ReportRows:
    email = _parse_call_result(
        await client.call_tool(
            tool_name="open_outlook_email",
            arguments={"message_id": message_id},
        )
    )
    received_at = (
        _parse_iso(email["received_at"]) if email.get("received_at") else datetime.now(timezone.utc)
    )
    attachments = [
        a
        for a in email.get("attachments") or []
        if a.get("kind") == "file" and (a.get("name") or "").lower().endswith(".xlsx")
    ]
    if not attachments:
        raise ValueError(f"no .xlsx attachment on message {message_id}")
    attachment = attachments[0]
    downloaded = _parse_call_result(
        await client.call_tool(
            tool_name="download_outlook_attachment",
            arguments={"message_id": message_id, "attachment_id": attachment["attachment_id"]},
        )
    )
    content = downloaded.get("content")
    if not content:
        raise ValueError(f"attachment {attachment.get('name')} was not returned as base64 content")
    rows = parse_xlsx_rows(base64.b64decode(content))
    return ReportRows(
        message_id=message_id,
        received_at=received_at,
        file_name=attachment.get("name") or "report.xlsx",
        rows=rows,
    )


@workflows.activity(
    name="diff-report-rows",
    start_to_close_timeout=timedelta(minutes=5),
)
async def diff_report_rows(
    today_rows: list[list[str]],
    yesterday_rows: list[list[str]],
    compared_to: datetime | None = None,
) -> DiffResult:
    def as_dicts(rows: list[list[str]]) -> dict[str, dict[str, str]]:
        return {cells[0]: dict(zip(FIELD_NAMES, cells)) for cells in rows}

    today = as_dicts(today_rows)
    yesterday = as_dicts(yesterday_rows)
    result = DiffResult(
        today_count=len(today),
        yesterday_count=len(yesterday),
        compared_to=compared_to,
    )
    for container in sorted(today.keys() - yesterday.keys()):
        result.added.append(today[container])
    for container in sorted(yesterday.keys() - today.keys()):
        result.removed.append(yesterday[container])
    for container in sorted(today.keys() & yesterday.keys()):
        old = yesterday[container]
        new = today[container]
        for column in FIELD_NAMES[1:]:
            if old[column] != new[column]:
                result.changed.append(
                    {
                        "container": container,
                        "field": column,
                        "old": old[column],
                        "new": new[column],
                    }
                )
    return result


def build_draft_html(
    subject_contains: str,
    today_received: datetime,
    compared_to: datetime | None,
    diff: DiffResult,
) -> str:
    def table(rows: list[dict[str, str]], columns: tuple[str, ...], empty: str) -> str:
        if not rows:
            return f"<p><em>{empty}</em></p>"
        header = "".join(f"<th>{column.replace('_', ' ').title()}</th>" for column in columns)
        body = "".join(
            "<tr>" + "".join(f"<td>{html.escape(row.get(column, ''))}</td>" for column in columns) + "</tr>"
            for row in rows
        )
        return f"<table border='1' cellpadding='4' cellspacing='0' style='border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px'><thead><tr>{header}</tr></thead><tbody>{body}</tbody></table>"

    compared_line = (
        f"Compared with the report from <b>{compared_to:%d %b %Y %H:%M} UTC</b>."
        if compared_to
        else "No previous report was found in the lookback window, so the full report is listed below."
    )
    change_rows = "".join(
        f"<li><b>{html.escape(change['container'])}</b>: {change['field'].replace('_', ' ')} "
        f"<b>{html.escape(change['old'])}</b> &rarr; <b>{html.escape(change['new'])}</b></li>"
        for change in diff.changed
    )
    added_list = table(diff.added[:100], FIELD_NAMES, "No new containers.")
    removed_list = table(diff.removed[:100], FIELD_NAMES, "No removed containers.")
    body = f"""
<html><body style="font-family:Arial,sans-serif;font-size:13px">
<p>Latest report received <b>{today_received:%d %b %Y %H:%M} UTC</b> with <b>{diff.today_count}</b> containers
(previously {diff.yesterday_count}). {compared_line}</p>
<p><b>Summary:</b> {len(diff.added)} new, {len(diff.removed)} removed, {len(diff.changed)} changed values.</p>
<h3>Changed values</h3>
<ul>{change_rows or '<li><em>No changed values.</em></li>'}</ul>
<h3>New containers ({len(diff.added)}{', first 100 shown' if len(diff.added) > 100 else ''})</h3>
{added_list}
<h3>Removed containers ({len(diff.removed)}{', first 100 shown' if len(diff.removed) > 100 else ''})</h3>
{removed_list}
<p><em>Automated daily diff of "{html.escape(subject_contains)}". This is a draft — review and send.</em></p>
</body></html>
"""
    return body


@workflows.activity(
    name="create-alert-draft",
    start_to_close_timeout=timedelta(minutes=5),
)
async def create_alert_draft(
    recipient: str,
    subject: str,
    html_body: str,
    client: ConnectorClient = Depends(outlook),
) -> str:
    raw = await client.call_tool(
        tool_name="draft_outlook_email",
        arguments={
            "message_subject": subject,
            "message_to": recipient,
            "message_body": html_body,
        },
    )
    payload = _parse_call_result(raw)
    return str(payload.get("draft_id", ""))


@workflows.workflow.define(name="excel_daily_diff_alert")
@uses_connectors(outlook)
class ExcelDailyDiffAlert:
    @workflows.workflow.entrypoint
    async def run(self, data: AlertInput) -> AlertResult:
        now = workflows.workflow.now()
        after = now - timedelta(hours=data.lookback_hours)
        refs = await find_report_emails(data.sender, data.subject_contains, after)
        if not refs:
            return AlertResult(status="no_reports_found")
        today = refs[0]
        gap = timedelta(hours=data.min_gap_hours)
        previous = next((ref for ref in refs if ref.received_at <= today.received_at - gap), None)

        today_data = await extract_report_rows(today.message_id)
        yesterday_rows: list[list[str]] = []
        if previous:
            yesterday_data = await extract_report_rows(previous.message_id)
            yesterday_rows = yesterday_data.rows

        diff = await diff_report_rows(today_data.rows, yesterday_rows, previous.received_at if previous else None)
        if not diff.has_changes:
            return AlertResult(
                status="no_changes",
                today_received=today_data.received_at,
                compared_to=previous.received_at if previous else None,
                today_count=diff.today_count,
                yesterday_count=diff.yesterday_count,
            )

        html = build_draft_html(data.subject_contains, today_data.received_at, previous.received_at if previous else None, diff)
        subject = f"US Empty Idle Report — changes {today_data.received_at:%d %b %Y}"
        if data.dry_run:
            return AlertResult(
                status="dry_run",
                today_received=today_data.received_at,
                compared_to=previous.received_at if previous else None,
                today_count=diff.today_count,
                yesterday_count=diff.yesterday_count,
                added=len(diff.added),
                removed=len(diff.removed),
                changed=len(diff.changed),
                draft_subject=subject,
                draft_html=html,
            )
        draft_id = await create_alert_draft(data.recipient, subject, html)
        return AlertResult(
            status="draft_created",
            today_received=today_data.received_at,
            compared_to=previous.received_at if previous else None,
            today_count=diff.today_count,
            yesterday_count=diff.yesterday_count,
            added=len(diff.added),
            removed=len(diff.removed),
            changed=len(diff.changed),
            draft_id=draft_id,
            draft_subject=subject,
        )
