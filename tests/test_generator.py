"""Davranış spesifikasyonu, JSON rapor ve uç durum pytest üreticisi testleri."""

from __future__ import annotations

import ast
import json
import subprocess
import sys
from pathlib import Path

from tablo_otopsi.auditor import audit_workbook
from tablo_otopsi.generator import (
    export_autopsy_package,
    generate_behavior_spec,
    generate_edge_case_tests,
)
from tablo_otopsi.loader import load_xlsx
from tablo_otopsi.models import Sheet, Workbook
from tablo_otopsi.shadow import run_shadow_diff
from tablo_otopsi.transpiler import analyze_sheet_logic
from tests.fixtures_xlsx import create_sample_pricing_xlsx


def test_export_package_writes_deterministic_json_and_spec(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat.xlsx")
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)
    plan = analyze_sheet_logic(wb, audit, "Fiyatlandirma")
    shadow = run_shadow_diff(
        wb,
        audit,
        "Fiyatlandirma",
        generated_code=plan.source_code,
    )

    out_dir = tmp_path / "otopsi_paket"
    bundle = export_autopsy_package(
        out_dir,
        wb,
        audit,
        shadow,
        transpilation=plan,
        sheet_name="Fiyatlandirma",
    )

    audit_json_path = out_dir / "audit_report.json"
    dnt_json_path = out_dir / "do_not_touch.json"
    shadow_json_path = out_dir / "shadow_diff.json"
    spec_path = out_dir / "behavior_spec.md"
    logic_path = out_dir / "generated_logic.py"
    tests_path = out_dir / "test_generated_logic.py"

    assert bundle.behavior_spec_path == str(spec_path)
    assert bundle.generated_logic_path == str(logic_path)
    assert bundle.generated_tests_path == str(tests_path)

    for path in (
        audit_json_path,
        dnt_json_path,
        shadow_json_path,
        spec_path,
        logic_path,
        tests_path,
    ):
        assert path.exists()

    # JSON anahtar sıralaması deterministik olmalı
    for json_path in (audit_json_path, dnt_json_path, shadow_json_path):
        raw = json_path.read_text(encoding="utf-8")
        data = json.loads(raw)
        assert raw == json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n"

    dnt_data = json.loads(dnt_json_path.read_text(encoding="utf-8"))
    assert dnt_data["count"] == len(audit.do_not_touch)
    assert len(dnt_data["entries"]) == len(audit.do_not_touch)

    shadow_data = json.loads(shadow_json_path.read_text(encoding="utf-8"))
    assert shadow_data["match_rate"] == 0.5
    assert shadow_data["mismatch_count"] == 4

    # Türkçe davranış spesifikasyonu tüm gerekli bölümleri içermeli
    spec_text = spec_path.read_text(encoding="utf-8")
    for section in (
        "## 2. Sayfa Şeması",
        "## 3. Girdi ve Çıktı Sütunları",
        "## 4. Koşullu Karar Kuralları",
        "## 5. Gizli Bağımlılıklar",
        "## 6. Dış Bağlantılar",
        "## 7. Manuel İstisnalar ve Formül Sapmaları",
        "## 8. Gölge Çalıştırma (Shadow Replay) Özeti",
        "## 9. Bu Hücreye Dokunma Listesi",
        "Fiyatlandirma",
        "kur_kaynak.xlsx",
        "%50.00",
        "E4",
        "E5",
    ):
        assert section in spec_text


def test_generated_logic_and_tests_pass_under_pytest_subprocess(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat_exec.xlsx")
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)
    plan = analyze_sheet_logic(wb, audit, "Fiyatlandirma")
    shadow = run_shadow_diff(
        wb,
        audit,
        "Fiyatlandirma",
        generated_code=plan.source_code,
    )

    out_dir = tmp_path / "calistirilabilir_paket"
    export_autopsy_package(
        out_dir,
        wb,
        audit,
        shadow,
        transpilation=plan,
        sheet_name="Fiyatlandirma",
    )

    tests_source = (out_dir / "test_generated_logic.py").read_text(encoding="utf-8")
    ast.parse(tests_source)

    assert "def test_historical_row_2()" in tests_source
    assert "def test_historical_row_3()" in tests_source
    assert "test_threshold_boundary_" in tests_source
    assert "esik_eksi_1" in tests_source
    assert "esik_arti_1" in tests_source
    assert "def test_edge_case_zero_inputs()" in tests_source
    assert "def test_edge_case_negative_inputs()" in tests_source
    assert "def test_edge_case_empty_inputs()" in tests_source
    assert "def test_manual_override_e4()" in tests_source
    assert "def test_manual_override_e5()" in tests_source

    proc = subprocess.run(
        [sys.executable, "-m", "pytest", "-q", str(out_dir / "test_generated_logic.py")],
        cwd=str(out_dir),
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, (
        f"pytest başarısız:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    )


def test_empty_workbook_spec_and_tests(tmp_path: Path) -> None:
    wb = Workbook(path="bos.xlsx", sheets=[Sheet(name="Bos", index=0)])
    audit = audit_workbook(wb)
    plan = analyze_sheet_logic(wb, audit, "Bos")

    spec = generate_behavior_spec(wb, audit, None, plan, sheet_name="Bos")
    assert "Çalıştırılmadı" in spec
    assert "Bos" in spec

    tests_code = generate_edge_case_tests(wb, audit, None, plan, sheet_name="Bos")
    ast.parse(tests_code)
    assert "test_passthrough_empty_schema" in tests_code
    assert (tmp_path / "nonexistent").exists() is False
