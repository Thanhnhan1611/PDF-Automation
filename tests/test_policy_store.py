from pathlib import Path

import pytest

from pdf_automation.config import PayrollConfig
from pdf_automation.policy_store import PayrollPolicyStore, config_to_dict


def test_policy_store_uses_demo_policy_until_verified_policy_is_active(tmp_path: Path):
    store = PayrollPolicyStore(tmp_path / "payroll.sqlite3")
    current = store.policy_for_month("2026-10")
    assert current["policy_id"] == "demo-policy"
    assert current["status"] == "illustrative"


def test_policy_versions_increment_and_batch_can_resolve_by_effective_month(tmp_path: Path):
    store = PayrollPolicyStore(tmp_path / "payroll.sqlite3")
    config = config_to_dict(PayrollConfig())
    first = store.create_policy(
        name="Chinh sach 2026", effective_from="2026-10", effective_to="2026-12",
        config_data=config, source_notes="Đã đối chiếu tài liệu pháp lý X, phiên bản thử nghiệm.",
        created_by="admin", activate=False,
    )
    second = store.create_policy(
        name="Chinh sach 2026", effective_from="2026-10", effective_to="2026-12",
        config_data=config, source_notes="Đã kiểm tra lại nguồn và xác nhận hiệu lực.",
        created_by="admin", activate=True,
    )
    assert first["policy_id"] == second["policy_id"]
    assert first["version"] == 1
    assert second["version"] == 2
    selected = store.policy_for_month("2026-11")
    assert selected["policy_id"] == second["policy_id"]
    assert selected["version"] == 2
    assert selected["status"] == "active"


def test_active_policy_periods_must_not_overlap(tmp_path: Path):
    store = PayrollPolicyStore(tmp_path / "payroll.sqlite3")
    config = config_to_dict(PayrollConfig())
    store.create_policy(name="A", effective_from="2026-01", effective_to="2026-06",
                        config_data=config, source_notes="Source A verified", created_by="admin", activate=True)
    with pytest.raises(ValueError, match="chồng lấn"):
        store.create_policy(name="B", effective_from="2026-06", effective_to="2026-12",
                            config_data=config, source_notes="Source B verified", created_by="admin", activate=True)


def test_policy_rejects_invalid_tax_configuration(tmp_path: Path):
    store = PayrollPolicyStore(tmp_path / "payroll.sqlite3")
    config = config_to_dict(PayrollConfig())
    config["social_insurance_rate"] = "1.5"
    with pytest.raises(ValueError):
        store.create_policy(name="Bad", effective_from="2026-01", effective_to=None,
                            config_data=config, source_notes="Invalid", created_by="admin", activate=False)


def test_archived_policy_version_remains_resolvable_for_its_effective_month(tmp_path: Path):
    store = PayrollPolicyStore(tmp_path / "policy-history.sqlite3")
    config = config_to_dict(PayrollConfig())
    store.create_policy(name="Versioned", effective_from="2026-01", effective_to="2026-10",
                        config_data=config, source_notes="First version source", created_by="admin", activate=True)
    store.create_policy(name="Versioned", effective_from="2026-11", effective_to=None,
                        config_data=config, source_notes="Second version source", created_by="admin", activate=True)
    october = store.policy_for_month("2026-10")
    november = store.policy_for_month("2026-11")
    assert october["version"] == 1
    assert october["status"] == "archived"
    assert november["version"] == 2
    assert november["status"] == "active"
