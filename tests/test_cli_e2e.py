"""CLI alt komutları ve gerçekçi KOBİ satış/prim senaryosu uçtan uca testleri."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

from tablo_otopsi.cli import EXIT_DIFF_FOUND, EXIT_ERROR, EXIT_OK, main
from tests.fixtures_xlsx import (
    CellSpec,
    DefinedNameSpec,
    ExternalLinkSpec,
    SheetSpec,
    build_xlsx,
)


def _create_kobi_sales_xlsx(path: Path) -> Path:
    """Gizli maliyet sütunu, dış kur bağlantısı, IF zinciri ve 2 manuel istisna üretir."""
    sales_sheet = SheetSpec(
        name="SatisPrim",
        hidden_cols={"C"},
        cells=[
            CellSpec("A1", "Satici"),
            CellSpec("B1", "Ciro"),
            CellSpec("C1", "BirimMaliyet"),
            CellSpec("D1", "IskontoOrani"),
            CellSpec("E1", "NetTutar"),
            CellSpec("F1", "Prim"),
            # Standart satırlar (5 adet -> %71 baskın formül örüntüsü)
            CellSpec("A2", "Ali"),
            CellSpec("B2", 120000),
            CellSpec("C2", 20000),
            CellSpec("D2", 0.15, formula="IF(B2>=100000,0.15,IF(B2>=50000,0.1,0.05))"),
            CellSpec("E2", 102000.0, formula="B2*(1-D2)"),
            CellSpec("F2", 8200.0, formula="(E2-C2)*0.1"),
            CellSpec("A3", "Ayse"),
            CellSpec("B3", 60000),
            CellSpec("C3", 10000),
            CellSpec("D3", 0.1, formula="IF(B3>=100000,0.15,IF(B3>=50000,0.1,0.05))"),
            CellSpec("E3", 54000.0, formula="B3*(1-D3)"),
            CellSpec("F3", 4400.0, formula="(E3-C3)*0.1"),
            CellSpec("A4", "Mehmet"),
            CellSpec("B4", 30000),
            CellSpec("C4", 5000),
            CellSpec("D4", 0.05, formula="IF(B4>=100000,0.15,IF(B4>=50000,0.1,0.05))"),
            CellSpec("E4", 28500.0, formula="B4*(1-D4)"),
            CellSpec("F4", 2350.0, formula="(E4-C4)*0.1"),
            CellSpec("A5", "Zeynep"),
            CellSpec("B5", 80000),
            CellSpec("C5", 15000),
            CellSpec("D5", 0.1, formula="IF(B5>=100000,0.15,IF(B5>=50000,0.1,0.05))"),
            CellSpec("E5", 72000.0, formula="B5*(1-D5)"),
            CellSpec("F5", 5700.0, formula="(E5-C5)*0.1"),
            CellSpec("A6", "Can"),
            CellSpec("B6", 150000),
            CellSpec("C6", 25000),
            CellSpec("D6", 0.15, formula="IF(B6>=100000,0.15,IF(B6>=50000,0.1,0.05))"),
            CellSpec("E6", 127500.0, formula="B6*(1-D6)"),
            CellSpec("F6", 10250.0, formula="(E6-C6)*0.1"),
            # Manuel istisna 1: Elif (kural %10 yerine elle %20)
            CellSpec("A7", "Elif"),
            CellSpec("B7", 50000),
            CellSpec("C7", 8000),
            CellSpec("D7", 0.2),
            CellSpec("E7", 40000.0, formula="B7*(1-D7)"),
            CellSpec("F7", 3200.0, formula="(E7-C7)*0.1"),
            # Manuel istisna 2: Burak (kural %5 yerine elle %12)
            CellSpec("A8", "Burak"),
            CellSpec("B8", 40000),
            CellSpec("C8", 7000),
            CellSpec("D8", 0.12),
            CellSpec("E8", 35200.0, formula="B8*(1-D8)"),
            CellSpec("F8", 2820.0, formula="(E8-C8)*0.1"),
        ],
    )
    fx_sheet = SheetSpec(
        name="KurBaglanti",
        visibility="hidden",
        cells=[
            CellSpec("A1", "USD_TRY"),
            CellSpec("B1", 34.5, formula="[1]Kurlar!B2"),
        ],
    )
    return build_xlsx(
        output_path=path,
        sheets=[sales_sheet, fx_sheet],
        external_links=[ExternalLinkSpec(target="dis_kurlar.xlsx", index=1)],
        defined_names=[DefinedNameSpec(name="PRIM_ORANI", formula="0.1")],
    )


def _create_clean_xlsx(path: Path) -> Path:
    """Hiçbir manuel istisna içermeyen temiz bir satış tablosu üretir."""
    clean_sheet = SheetSpec(
        name="Satis",
        cells=[
            CellSpec("A1", "Adet"),
            CellSpec("B1", "BirimFiyat"),
            CellSpec("C1", "Toplam"),
            CellSpec("A2", 4),
            CellSpec("B2", 25),
            CellSpec("C2", 100, formula="A2*B2"),
            CellSpec("A3", 10),
            CellSpec("B3", 15),
            CellSpec("C3", 150, formula="A3*B3"),
        ],
    )
    return build_xlsx(output_path=path, sheets=[clean_sheet])


def _create_history_csv(path: Path) -> Path:
    """Geçmiş satış kayıtları (2 uyumlu satır, 1 manuel istisna satırı)."""
    content = "\n".join(
        [
            "Satici,Ciro,BirimMaliyet,IskontoOrani,NetTutar,Prim",
            "Deniz,110000,20000,0.15,93500.0,7350.0",
            "Emre,45000,9000,0.05,42750.0,3375.0",
            "Selin,65000,12000,0.2,52000.0,4000.0",
        ]
    )
    path.write_text(content + "\n", encoding="utf-8")
    return path


def test_inspect_json_and_text(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    xlsx_path = _create_kobi_sales_xlsx(tmp_path / "kobi_satis.xlsx")

    rc_json = main(["inspect", str(xlsx_path), "--json"])
    assert rc_json == EXIT_OK
    payload = json.loads(capsys.readouterr().out)

    assert payload["workbook"]["file_format"] == "xlsx"
    summary = payload["audit_report"]["summary"]
    assert summary["hidden_cols_count"] == 1
    assert summary["hidden_sheets"] == 1
    assert summary["external_links_count"] >= 1
    assert summary["manual_override_count"] == 2
    assert len(payload["audit_report"]["do_not_touch"]) > 0

    rc_text = main(["inspect", str(xlsx_path)])
    assert rc_text == EXIT_OK
    text_out = capsys.readouterr().out
    assert "Tablo Otopsi İnceleme Özeti" in text_out
    assert "Bu Hücreye Dokunma" in text_out


def test_replay_with_history_strict_and_clean(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    xlsx_path = _create_kobi_sales_xlsx(tmp_path / "kobi_satis.xlsx")
    history_path = _create_history_csv(tmp_path / "gecmis.csv")

    rc_json = main(
        [
            "replay",
            str(xlsx_path),
            "--history",
            str(history_path),
            "--sheet",
            "SatisPrim",
            "--tolerance",
            "1e-6",
            "--json",
        ]
    )
    assert rc_json == EXIT_OK
    report = json.loads(capsys.readouterr().out)
    assert report["total_checked"] == 30
    assert report["mismatch_count"] == 9
    assert report["reason_counts"]["MANUAL_OVERRIDE"] == 9

    rc_strict = main(
        [
            "replay",
            str(xlsx_path),
            "--history",
            str(history_path),
            "--sheet",
            "SatisPrim",
            "--strict",
        ]
    )
    assert rc_strict == EXIT_DIFF_FOUND
    strict_out = capsys.readouterr().out
    assert "Gölge Çalıştırma Özeti" in strict_out
    assert "--strict" in strict_out

    clean_path = _create_clean_xlsx(tmp_path / "temiz.xlsx")
    rc_clean = main(["replay", str(clean_path), "--strict", "--json"])
    assert rc_clean == EXIT_OK
    clean_report = json.loads(capsys.readouterr().out)
    assert clean_report["mismatch_count"] == 0
    assert clean_report["match_rate"] == 1.0


def test_export_creates_all_artifacts_and_generated_tests_pass(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    xlsx_path = _create_kobi_sales_xlsx(tmp_path / "kobi_satis.xlsx")
    history_path = _create_history_csv(tmp_path / "gecmis.csv")
    out_dir = tmp_path / "otopsi_cikti"

    rc = main(
        [
            "export",
            str(xlsx_path),
            "--out",
            str(out_dir),
            "--sheet",
            "SatisPrim",
            "--history",
            str(history_path),
            "--tolerance",
            "1e-6",
        ]
    )
    assert rc == EXIT_OK
    export_out = capsys.readouterr().out
    assert "Dışa Aktarma Özeti" in export_out

    expected_files = (
        "audit_report.json",
        "do_not_touch.json",
        "shadow_diff.json",
        "behavior_spec.md",
        "generated_logic.py",
        "test_generated_logic.py",
    )
    for filename in expected_files:
        assert (out_dir / filename).is_file(), f"Eksik çıktı dosyası: {filename}"

    audit_data = json.loads((out_dir / "audit_report.json").read_text(encoding="utf-8"))
    assert audit_data["summary"]["manual_override_count"] == 2

    shadow_data = json.loads((out_dir / "shadow_diff.json").read_text(encoding="utf-8"))
    assert shadow_data["reason_counts"]["MANUAL_OVERRIDE"] == 9

    spec_text = (out_dir / "behavior_spec.md").read_text(encoding="utf-8")
    assert "Koşullu Karar Kuralları" in spec_text
    assert "Bu Hücreye Dokunma" in spec_text
    assert "dis_kurlar.xlsx" in spec_text

    # Üretilen test_generated_logic.py dosyasını pytest ile çalıştır ve doğrula.
    pytest_proc = subprocess.run(
        [sys.executable, "-m", "pytest", "-q", str(out_dir / "test_generated_logic.py")],
        capture_output=True,
        text=True,
        check=False,
    )
    assert pytest_proc.returncode == 0, (
        f"Üretilen testler başarısız:\nSTDOUT:\n{pytest_proc.stdout}\nSTDERR:\n{pytest_proc.stderr}"
    )

    # --strict kipinde fark olduğu için export çıkış kodu 3 döndürmeli.
    rc_strict = main(
        [
            "export",
            str(xlsx_path),
            "--out",
            str(tmp_path / "otopsi_strict"),
            "--sheet",
            "SatisPrim",
            "--strict",
        ]
    )
    assert rc_strict == EXIT_DIFF_FOUND


def test_error_exit_codes_and_module_entrypoint(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    missing = tmp_path / "olmayan.xlsx"
    rc_missing = main(["inspect", str(missing)])
    assert rc_missing == EXIT_ERROR
    assert "Hata:" in capsys.readouterr().err

    bad_file = tmp_path / "bozuk.txt"
    bad_file.write_text("merhaba", encoding="utf-8")
    rc_bad = main(["inspect", str(bad_file)])
    assert rc_bad == EXIT_ERROR
    assert "Hata:" in capsys.readouterr().err

    xlsx_path = _create_clean_xlsx(tmp_path / "temiz.xlsx")
    rc_bad_sheet = main(["replay", str(xlsx_path), "--sheet", "YokSayfa"])
    assert rc_bad_sheet == EXIT_ERROR
    assert "Sayfa bulunamadı" in capsys.readouterr().err

    rc_neg_tol = main(["replay", str(xlsx_path), "--tolerance", "-1"])
    assert rc_neg_tol == EXIT_ERROR
    assert "Hata:" in capsys.readouterr().err

    with pytest.raises(SystemExit) as exc_info:
        main(["bilinmeyen-komut"])
    assert exc_info.value.code == EXIT_ERROR

    mod_proc = subprocess.run(
        [sys.executable, "-m", "tablo_otopsi", "inspect", str(xlsx_path), "--json"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert mod_proc.returncode == EXIT_OK
    mod_payload = json.loads(mod_proc.stdout)
    assert mod_payload["workbook"]["total_formulas"] == 2
