"""Tablo Otopsi komut satırı arayüzü (inspect, replay, export)."""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from tablo_otopsi import __version__
from tablo_otopsi.auditor import audit_workbook
from tablo_otopsi.generator import export_autopsy_package
from tablo_otopsi.loader import WorkbookLoadError, load_workbook
from tablo_otopsi.models import AuditReport, ShadowReport, Workbook
from tablo_otopsi.shadow import ShadowExecutionError, run_shadow_diff
from tablo_otopsi.transpiler import analyze_sheet_logic

EXIT_OK = 0
EXIT_ERROR = 2
EXIT_DIFF_FOUND = 3


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="tablo-otopsi",
        description=(
            "Excel (.xlsx) ve CSV (.csv) tablolarındaki gizli iş mantığını analiz eden, "
            "bağımsız Python koduna dönüştüren ve gölge çalıştırma ile doğrulayan CLI aracı."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    subparsers = parser.add_subparsers(dest="command", required=True)

    inspect_parser = subparsers.add_parser(
        "inspect",
        help="Tablo yapısını, gizli bağımlılıkları, dış bağlantıları ve riskleri inceler.",
    )
    inspect_parser.add_argument(
        "file",
        metavar="DOSYA",
        help="İncelenecek .xlsx veya .csv dosya yolu.",
    )
    inspect_parser.add_argument(
        "--json",
        action="store_true",
        help="Sonucu makine okunabilir JSON biçiminde yazdırır.",
    )

    replay_parser = subparsers.add_parser(
        "replay",
        help=(
            "Baskın formül mantığını Python koduna dönüştürür ve tablo/geçmiş CSV "
            "satırlarıyla gölge çalıştırmada karşılaştırır."
        ),
    )
    replay_parser.add_argument(
        "file",
        metavar="XLSX",
        help="Analiz edilecek .xlsx dosya yolu.",
    )
    replay_parser.add_argument(
        "--history",
        metavar="CSV",
        default=None,
        help="Karşılaştırmaya dahil edilecek geçmiş veri .csv dosyası.",
    )
    replay_parser.add_argument(
        "--sheet",
        metavar="AD",
        default=None,
        help="Analiz edilecek çalışma sayfasının adı.",
    )
    replay_parser.add_argument(
        "--tolerance",
        type=float,
        default=1e-6,
        help="Sayısal karşılaştırma toleransı (varsayılan: 1e-6).",
    )
    replay_parser.add_argument(
        "--strict",
        action="store_true",
        help="Herhangi bir gölge farkı bulunduğunda çıkış kodu 3 döndürür.",
    )
    replay_parser.add_argument(
        "--json",
        action="store_true",
        help="Sonucu makine okunabilir JSON biçiminde yazdırır.",
    )

    export_parser = subparsers.add_parser(
        "export",
        help=(
            "Tüm JSON raporlarını, Türkçe davranış spesifikasyonunu, Python mantık "
            "kodunu ve otomatik pytest paketini hedef dizine aktarır."
        ),
    )
    export_parser.add_argument(
        "file",
        metavar="XLSX",
        help="Analiz edilecek .xlsx dosya yolu.",
    )
    export_parser.add_argument(
        "--out",
        metavar="DIZIN",
        required=True,
        help="Çıktı dosyalarının yazılacağı hedef dizin.",
    )
    export_parser.add_argument(
        "--sheet",
        metavar="AD",
        default=None,
        help="Analiz edilecek çalışma sayfasının adı.",
    )
    export_parser.add_argument(
        "--history",
        metavar="CSV",
        default=None,
        help="Gölge çalıştırmaya dahil edilecek geçmiş veri .csv dosyası.",
    )
    export_parser.add_argument(
        "--tolerance",
        type=float,
        default=1e-6,
        help="Sayısal karşılaştırma toleransı (varsayılan: 1e-6).",
    )
    export_parser.add_argument(
        "--strict",
        action="store_true",
        help="Herhangi bir gölge farkı bulunduğunda çıkış kodu 3 döndürür.",
    )

    return parser


def _print_json(payload: dict[str, Any]) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True))


def _ensure_sheet_exists(workbook: Workbook, sheet_name: str | None) -> None:
    if sheet_name is not None and workbook.get_sheet(sheet_name) is None:
        available = ", ".join(workbook.sheet_names) or "(yok)"
        raise ValueError(
            f"Sayfa bulunamadı: {sheet_name!r}. Mevcut sayfalar: {available}"
        )


def _format_inspect_summary(workbook: Workbook, audit: AuditReport) -> str:
    summary = audit.summary
    lines: list[str] = [
        "=== Tablo Otopsi İnceleme Özeti ===",
        f"Dosya: {workbook.path} ({workbook.file_format})",
        (
            f"Sayfa: {summary.get('total_sheets', len(workbook.sheets))} | "
            f"Hücre: {summary.get('total_cells', workbook.total_cells)} | "
            f"Formül: {summary.get('total_formulas', workbook.total_formulas)}"
        ),
        (
            f"Gizli Sayfa/Sütun/Satır: {summary.get('hidden_sheets', 0)} / "
            f"{summary.get('hidden_cols_count', 0)} / {summary.get('hidden_rows_count', 0)}"
        ),
        (
            f"Dış Bağlantı: {summary.get('external_links_count', 0)} | "
            f"Döngü: {summary.get('cycle_count', 0)} | "
            f"Manuel İstisna: {summary.get('manual_override_count', 0)} | "
            f"Formül Sapması: {summary.get('formula_deviation_count', 0)}"
        ),
        (
            f"Toplam Bulgu: {len(audit.findings)} | "
            f"En Yüksek Risk Puanı: {summary.get('max_risk_score', 0)}"
        ),
    ]

    if audit.do_not_touch:
        lines.append("")
        lines.append("Bu Hücreye Dokunma (İlk 10):")
        for entry in audit.do_not_touch[:10]:
            reasons = ", ".join(entry.reasons) if entry.reasons else "-"
            lines.append(
                f"  - {entry.sheet}!{entry.cell_ref} "
                f"(risk={entry.risk_score}, etki={entry.blast_radius}): {reasons}"
            )

    if audit.findings:
        lines.append("")
        lines.append("Öne Çıkan Bulgular (İlk 10):")
        for finding in audit.findings[:10]:
            lines.append(
                f"  - [{finding.severity.value.upper()}] "
                f"{finding.sheet}!{finding.cell_ref} ({finding.category.value}): "
                f"{finding.message}"
            )

    return "\n".join(lines)


def _format_replay_summary(shadow: ShadowReport, strict: bool) -> str:
    match_pct = shadow.match_rate * 100.0
    lines: list[str] = [
        "=== Tablo Otopsi Gölge Çalıştırma Özeti ===",
        f"Dosya: {shadow.source_path}",
        (
            f"Kontrol Edilen: {shadow.total_checked} | "
            f"Eşleşen: {shadow.matched_count} | "
            f"Fark: {shadow.mismatch_count} | "
            f"Eşleşme Oranı: %{match_pct:.2f}"
        ),
    ]

    if shadow.reason_counts:
        lines.append("Kök Neden Dağılımı:")
        for reason, count in sorted(shadow.reason_counts.items()):
            lines.append(f"  - {reason}: {count}")

    if shadow.diffs:
        lines.append("İlk Farklar (İlk 15):")
        for diff in shadow.diffs[:15]:
            lines.append(
                f"  - {diff.sheet}!{diff.cell_ref} [{diff.reason.value}]: "
                f"beklenen={diff.expected!r}, uretilen={diff.actual!r}"
            )

    if strict and shadow.mismatch_count > 0:
        lines.append("")
        lines.append(
            "Uyarı: --strict kipinde gölge farkı tespit edildiği için çıkış kodu 3 döndürülüyor."
        )

    return "\n".join(lines)


def _format_export_summary(
    out_dir: Path,
    audit: AuditReport,
    shadow: ShadowReport,
    strict: bool,
) -> str:
    match_pct = shadow.match_rate * 100.0
    lines: list[str] = [
        "=== Tablo Otopsi Dışa Aktarma Özeti ===",
        f"Hedef Dizin: {out_dir}",
        f"Toplam Bulgu: {len(audit.findings)} | Riskli Hücre: {len(audit.do_not_touch)}",
        (
            f"Gölge Kontrol: {shadow.matched_count}/{shadow.total_checked} eşleşti "
            f"(%{match_pct:.2f}), {shadow.mismatch_count} fark"
        ),
        "Üretilen Dosyalar:",
        f"  - {out_dir / 'audit_report.json'}",
        f"  - {out_dir / 'do_not_touch.json'}",
        f"  - {out_dir / 'shadow_diff.json'}",
        f"  - {out_dir / 'behavior_spec.md'}",
        f"  - {out_dir / 'generated_logic.py'}",
        f"  - {out_dir / 'test_generated_logic.py'}",
    ]

    if strict and shadow.mismatch_count > 0:
        lines.append("")
        lines.append(
            "Uyarı: --strict kipinde gölge farkı tespit edildiği için çıkış kodu 3 döndürülüyor."
        )

    return "\n".join(lines)


def _cmd_inspect(args: argparse.Namespace) -> int:
    workbook = load_workbook(args.file)
    audit = audit_workbook(workbook)
    if args.json:
        _print_json(
            {
                "workbook": workbook.to_dict(),
                "audit_report": audit.to_dict(),
            }
        )
    else:
        print(_format_inspect_summary(workbook, audit))
    return EXIT_OK


def _cmd_replay(args: argparse.Namespace) -> int:
    workbook = load_workbook(args.file)
    _ensure_sheet_exists(workbook, args.sheet)
    audit = audit_workbook(workbook)
    shadow = run_shadow_diff(
        workbook,
        audit=audit,
        sheet_name=args.sheet,
        history_csv=args.history,
        tolerance=args.tolerance,
    )
    if args.json:
        _print_json(shadow.to_dict())
    else:
        print(_format_replay_summary(shadow, strict=args.strict))
    if args.strict and shadow.mismatch_count > 0:
        return EXIT_DIFF_FOUND
    return EXIT_OK


def _cmd_export(args: argparse.Namespace) -> int:
    workbook = load_workbook(args.file)
    _ensure_sheet_exists(workbook, args.sheet)
    audit = audit_workbook(workbook)
    plan = analyze_sheet_logic(workbook, audit, args.sheet)
    shadow = run_shadow_diff(
        workbook,
        audit=audit,
        sheet_name=args.sheet,
        history_csv=args.history,
        generated_code=plan.source_code,
        tolerance=args.tolerance,
    )
    out_dir = Path(args.out)
    export_autopsy_package(
        out_dir,
        workbook,
        audit,
        shadow,
        generated_code=plan.source_code,
        transpilation=plan,
        sheet_name=args.sheet,
    )
    print(_format_export_summary(out_dir, audit, shadow, strict=args.strict))
    if args.strict and shadow.mismatch_count > 0:
        return EXIT_DIFF_FOUND
    return EXIT_OK


def main(argv: Sequence[str] | None = None) -> int:
    """Tablo Otopsi CLI giriş noktası."""
    parser = _build_parser()
    args = parser.parse_args(argv)

    try:
        if args.command == "inspect":
            return _cmd_inspect(args)
        if args.command == "replay":
            return _cmd_replay(args)
        if args.command == "export":
            return _cmd_export(args)
        parser.error(f"Bilinmeyen alt komut: {args.command}")
    except (WorkbookLoadError, ShadowExecutionError, ValueError, OSError) as exc:
        print(f"Hata: {exc}", file=sys.stderr)
        return EXIT_ERROR

    return EXIT_ERROR


__all__ = [
    "EXIT_DIFF_FOUND",
    "EXIT_ERROR",
    "EXIT_OK",
    "main",
]
