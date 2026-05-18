"""Parallel PDF extraction jobs for the Flask upload flow."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from typing import Literal

import pymupdf

from app.extractor.new_india_parser import FORMAT_ID_KEY, extract_new_india_upload_bytes
from app.extractor.oriental_parser import extract_oriental_upload_bytes
from app.extractor.pdf_parser import ParsedTableResult, extract_upload_bytes
from app.utils.parallel import run_parallel_map

logger = logging.getLogger(__name__)

InsurerPipeline = Literal["oriental", "new_india", "united_india"]


@dataclass(frozen=True)
class PdfUploadJob:
    filename: str
    raw: bytes
    pipeline: InsurerPipeline


@dataclass(frozen=True)
class PdfExtractResult:
    filename: str
    parsed: ParsedTableResult
    pipeline: InsurerPipeline
    format_row_counts: dict[str, int]


def _validate_pdf_bytes(filename: str, raw: bytes) -> None:
    if not raw:
        raise ValueError(f"Empty file: {filename}")
    if not raw.startswith(b"%PDF"):
        raise ValueError(f"Invalid PDF upload (missing %PDF header): {filename}")
    try:
        doc = pymupdf.open(stream=raw, filetype="pdf")
        doc.close()
    except Exception as exc:
        raise ValueError(f"Unreadable or corrupt PDF: {filename}") from exc


def _extract_upload_job(job: PdfUploadJob) -> PdfExtractResult:
    _validate_pdf_bytes(job.filename, job.raw)
    pipeline = job.pipeline

    if pipeline == "oriental":
        parsed = extract_oriental_upload_bytes(job.raw, filename=job.filename)
    elif pipeline == "new_india":
        parsed = extract_new_india_upload_bytes(job.raw, filename=job.filename)
    else:
        parsed = extract_upload_bytes(job.raw, filename=job.filename)
        if not parsed.rows:
            ni_parsed = extract_new_india_upload_bytes(job.raw, filename=job.filename)
            if ni_parsed.rows:
                parsed = ni_parsed
                pipeline = "new_india"
                logger.info("Auto-detected New India tables in %s", job.filename)

    format_row_counts: dict[str, int] = {}
    for row in parsed.rows:
        fmt_id = str(row.get(FORMAT_ID_KEY, "unknown"))
        format_row_counts[fmt_id] = format_row_counts.get(fmt_id, 0) + 1

    logger.info(
        "Upload PDF=%s pipeline=%s valid_table_found=%s row_count=%d formats=%s",
        job.filename,
        pipeline,
        bool(parsed.matched_headers),
        len(parsed.rows),
        format_row_counts,
    )
    return PdfExtractResult(
        filename=job.filename,
        parsed=parsed,
        pipeline=pipeline,
        format_row_counts=format_row_counts,
    )


def extract_upload_jobs_parallel(
    jobs: list[PdfUploadJob],
    *,
    max_workers: int | None = None,
) -> list[PdfExtractResult]:
    """Extract multiple uploaded PDFs concurrently."""
    if not jobs:
        return []
    if len(jobs) == 1:
        return [_extract_upload_job(jobs[0])]
    return run_parallel_map(_extract_upload_job, jobs, max_workers=max_workers)
