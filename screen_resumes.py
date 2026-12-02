"""CLI entry point for screening resume folders or ZIP archives for HR teams."""

from __future__ import annotations

import argparse
import tempfile
from pathlib import Path

from screener import (
    ScreeningConfig,
    build_screening_workbook,
    build_shortlisted_zip,
    extract_resumes,
    score_candidate,
)
from screener.extractor import prepare_source_files


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Screen resumes in a folder or .zip file and export Excel + Shortlisted CVs ZIP."
    )
    parser.add_argument("--input", "-i", required=True, help="Path to resume .zip file or folder")
    parser.add_argument("--role", "-r", default="Order Booker", help="Target job role")
    parser.add_argument("--city", "-c", default="Multan", help="Target city or territory")
    parser.add_argument("--batch-date", "-d", default="02 Dec 2026", help="Batch date label")
    parser.add_argument("--min-exp", type=float, default=0.0, help="Minimum experience in years")
    parser.add_argument("--require-bike-or-license", action="store_true", help="Require bike/riding or license keywords")
    parser.add_argument("--config", help="Optional JSON rules file")
    parser.add_argument("--use-llm", action="store_true", help="Enable optional LLM-assisted scoring")
    parser.add_argument("--output-dir", "-o", default="./output", help="Directory for output .xlsx and .zip")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    cfg = ScreeningConfig.from_json(args.config) if args.config else ScreeningConfig()
    cfg.role = args.role
    cfg.city = args.city
    cfg.batch_date = args.batch_date
    cfg.min_exp_yrs = args.min_exp
    cfg.require_bike_or_license = args.require_bike_or_license
    cfg.use_llm = args.use_llm

    out_dir = Path(args.output_dir)

    with tempfile.TemporaryDirectory() as tmp_work:
        extract_root, files = prepare_source_files(args.input, Path(tmp_work))
        raw_records = extract_resumes(files, extract_root)
        scored = [score_candidate(rec, cfg) for rec in raw_records]

        xlsx_path = build_screening_workbook(scored, cfg, out_dir)
        zip_path = build_shortlisted_zip(scored, extract_root, cfg, out_dir)

    short_cnt = sum(1 for c in scored if c["status"] == "Shortlisted")
    hold_cnt = sum(1 for c in scored if c["status"] == "Hold / Backup")
    notfit_cnt = sum(1 for c in scored if c["status"] == "Not Fit")

    print(f"Screened {len(scored)} resumes for {cfg.role} ({cfg.city}) [{cfg.batch_date}]")
    print(f"  Shortlisted:   {short_cnt}")
    print(f"  Hold / Backup: {hold_cnt}")
    print(f"  Not Fit:       {notfit_cnt}")
    print(f"Saved Excel: {xlsx_path}")
    print(f"Saved ZIP:   {zip_path}")


if __name__ == "__main__":
    main()
