from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import sys
from typing import Callable, Optional

import detector_core


HIGH_CONFIDENCE_SCORE = detector_core.DEFAULT_HIGH_CONFIDENCE_SCORE
ProgressCallback = Callable[[str], None]


@dataclass
class DetectionResult:
    rows_output: Path
    senders_output: Path
    high_confidence_rows_output: Path
    high_confidence_senders_output: Path
    suspicious_row_count: int
    suspicious_sender_count: int
    high_confidence_row_count: int
    high_confidence_sender_count: int
    detected_layout: str
    rule_source: str


def runtime_directory() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def find_default_rulebook() -> Optional[Path]:
    return detector_core.find_default_rulebook_path()


def emit_progress(callback: Optional[ProgressCallback], message: str) -> None:
    if callback is not None:
        callback(message)


def build_output_paths(chat_file: str, output_dir: str) -> tuple[Path, Path, Path, Path]:
    source = Path(chat_file).resolve()
    target_dir = Path(output_dir).resolve()
    stem = source.stem
    return (
        target_dir / f"{stem}_异常对话.csv",
        target_dir / f"{stem}_异常玩家.csv",
        target_dir / f"{stem}_高置信异常对话.csv",
        target_dir / f"{stem}_高置信异常玩家.csv",
    )


def validate_inputs(chat_file: str, rulebook_file: str, output_dir: str) -> tuple[Path, Optional[Path], Path]:
    chat_path = Path(chat_file).expanduser().resolve()
    output_path = Path(output_dir).expanduser().resolve()

    if not chat_path.exists():
        raise FileNotFoundError(f"聊天记录 Excel 不存在: {chat_path}")

    rulebook_path: Optional[Path] = None
    if rulebook_file.strip():
        candidate = Path(rulebook_file).expanduser().resolve()
        if not candidate.exists():
            raise FileNotFoundError(f"规则 Excel 不存在: {candidate}")
        rulebook_path = candidate

    output_path.mkdir(parents=True, exist_ok=True)
    return chat_path, rulebook_path, output_path


def run_detection(
    chat_file: str,
    rulebook_file: str,
    output_dir: str,
    progress_callback: Optional[ProgressCallback] = None,
    high_confidence_score: int = HIGH_CONFIDENCE_SCORE,
) -> DetectionResult:
    chat_path, rulebook_path, output_path = validate_inputs(chat_file, rulebook_file, output_dir)
    rows_output, senders_output, high_rows_output, high_senders_output = build_output_paths(
        str(chat_path),
        str(output_path),
    )

    detection_run = detector_core.run_detection_pipeline(
        chat_file=str(chat_path),
        rulebook_file=str(rulebook_path) if rulebook_path is not None else None,
        progress_callback=lambda message: emit_progress(progress_callback, message),
    )

    emit_progress(progress_callback, "正在写出完整结果...")
    high_rows, high_profiles = detector_core.export_detection_run(
        detection_run=detection_run,
        rows_output=str(rows_output),
        senders_output=str(senders_output),
        high_rows_output=str(high_rows_output),
        high_senders_output=str(high_senders_output),
        high_confidence_score=high_confidence_score,
    )
    emit_progress(progress_callback, "导出完成。")

    return DetectionResult(
        rows_output=rows_output,
        senders_output=senders_output,
        high_confidence_rows_output=high_rows_output,
        high_confidence_senders_output=high_senders_output,
        suspicious_row_count=len(detection_run.suspicious_rows),
        suspicious_sender_count=len(detection_run.suspicious_profiles),
        high_confidence_row_count=len(high_rows),
        high_confidence_sender_count=len(high_profiles),
        detected_layout=detection_run.layout.layout_name,
        rule_source=detection_run.rule_source,
    )
