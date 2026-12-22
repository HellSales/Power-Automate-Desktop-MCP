import json
from pathlib import Path

import pytest
from pydantic import ValidationError

from pad_mcp.authoring import (
    ACTION_IDS,
    ACTION_SCHEMAS,
    ADAPTERS,
    ActionSpec,
    PHASE5_ACTION_NAMES,
)


def test_phase5_registry_reaches_200():
    assert len(PHASE5_ACTION_NAMES) == 77
    assert len(ADAPTERS) == 200
    assert len(ACTION_IDS) == 200
    assert len(ACTION_SCHEMAS) == 200
    assert set(PHASE5_ACTION_NAMES) <= set(ADAPTERS)


def test_phase5_catalog_native_identity_join():
    root = Path(__file__).resolve().parents[1]
    catalog = json.loads(
        (root / "releases/PowerAutomateMCP/PAD_KnowledgeBase/03_actions/ACTION_CATALOG.json").read_text()
    )
    by_name = {row["display_name"]: row for row in catalog["actions"]}
    for name in PHASE5_ACTION_NAMES:
        row = by_name[name]
        assert ACTION_IDS[name] == row["action_id"]
        assert ADAPTERS[name][1] == row["pad_automation_id"]
        assert not row["pad_automation_id"].startswith("/providers/")


@pytest.mark.parametrize("name", sorted(PHASE5_ACTION_NAMES))
def test_phase5_required_parameters_validate(name):
    required, optional = ACTION_SCHEMAS[name]
    parameters = {}
    for key in required:
        parameters[key] = "1" if key in {"port", "monitor_number", "monitor_width", "monitor_height",
                                           "monitor_bit_count", "monitor_frequency", "max_candidates",
                                           "occurrence", "tolerance", "column_number"} else "synthetic"
    spec = ActionSpec(action=name, parameters=parameters)
    assert spec.action == name
    assert set(spec.parameters) <= required | optional


@pytest.mark.parametrize("name", sorted(PHASE5_ACTION_NAMES))
def test_phase5_unknown_parameter_fails_closed(name):
    required, optional = ACTION_SCHEMAS[name]
    parameters = {key: "synthetic" for key in required}
    parameters["phase5_unknown_control"] = "reject"
    with pytest.raises(ValidationError):
        ActionSpec(action=name, parameters=parameters)


def test_phase5_representative_field_and_output_binding():
    spec = ActionSpec(
        action="Retrieve email messages",
        parameters={
            "imap_server": "imap.synthetic.example",
            "port": "993",
            "user_name": "synthetic",
            "enable_ssl": "on",
            "accept_untrusted_certificates": "off",
            "output_variable": "Messages",
        },
    )
    assert spec.parameters["output_variable"] == "Messages"
    assert "resource_group" in ACTION_SCHEMAS["Get virtual machines"][0]
    assert "references_to_be_loaded" in ACTION_SCHEMAS["Run .NET script"][0]
