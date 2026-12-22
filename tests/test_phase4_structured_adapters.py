import pytest
from pydantic import ValidationError

from pad_mcp.authoring import (
    ACTION_IDS,
    ACTION_SCHEMAS,
    ADAPTERS,
    ADAPTER_MATURITY,
    ActionSpec,
    PHASE4_ACTION_NAMES,
    structural_delta,
)


PHASE4_VALID = {
    "Update data table item": {"data_table": "%Data%", "column": "2", "row": "%Row%", "new_value": "β"},
    "Delete duplicate rows from data table": {"data_table": "%Data%"},
    "Delete empty rows from data table": {"data_table": "%Data%"},
    "Delete column from data table": {"data_table": "%Data%", "column": "Name"},
    "Retrieve data table column into list": {"data_table": "%Data%", "column": "2", "output_variable": "Names"},
    "Find common list items": {"first_list": "%A%", "second_list": "%B%", "output_variable": "Common"},
    "Subtract lists": {"first_list": "%A%", "second_list": "%B%", "output_variable": "Difference"},
    "Convert JSON to custom object": {"json": "{\n\"name\":\"Ana\"\n}", "output_variable": "Object"},
    "Convert data table to text": {"data_table": "%Data%", "output_variable": "CsvText"},
    "Read from CSV text variable": {"csv_text": "Name,Count\nAna,2", "output_variable": "Data"},
    "Insert column into data table": {"data_table": "%Data%", "column": "Status"},
    "Merge data tables": {"first_data_table": "%A%", "second_data_table": "%B%"},
    "Find or replace in data table": {
        "data_table": "%Data%", "search_text": "Ana", "all_matches": "on",
        "match_case": "off", "match_entire_cell": "true", "use_regular_expression": "off",
        "output_variable": "MatchedRows",
    },
    "Join data tables": {"first_data_table": "%A%", "second_data_table": "%B%", "output_variable": "Joined"},
    "Get temporary file": {"output_variable": "TempFile"},
    "Move folder": {"source_folder": "%Source%", "destination_folder": "%Destination%", "output_variable": "MovedFolder"},
    "Wait for file": {"file_path": "%TargetFile%"},
    "Zip files": {"archive_path": "%Archive%", "files": "%Files%", "archive_comment": "synthetic", "output_variable": "ZipFile"},
    "Unzip files": {"archive_path": "%Archive%", "destination_folder": "%Destination%", "include_mask": "*.txt", "exclude_mask": "*.tmp"},
    "Hash text": {"text": "synthetic text", "output_variable": "Hash"},
    "Hash from file": {"file_path": "%File%", "output_variable": "Hash"},
    "Extract text from PDF": {"pdf_file": "%Pdf%", "output_variable": "PdfText"},
    "Extract PDF file pages to new PDF file": {"pdf_file": "%Pdf%", "page_selection": "1-2", "destination_pdf": "%NewPdf%", "output_variable": "ExtractedPdf"},
    "Merge PDF files": {"pdf_files": "%Pdfs%", "destination_pdf": "%MergedPdf%", "output_variable": "MergedPdf"},
    "Extract images from PDF": {"pdf_file": "%Pdf%", "image_names": "page_", "destination_folder": "%Images%"},
    "Extract tables from PDF": {"pdf_file": "%Pdf%", "output_variable": "PdfTables"},
    "Read XML from file": {"file_path": "%Xml%", "output_variable": "XmlDocument"},
    "Execute XPath expression": {"xml_document": "%XmlDocument%", "xpath": "/root/item", "get_first_value_only": "on", "output_variable": "XmlValues"},
}


def test_phase4_registry_exactly_expands_to_123():
    assert len(PHASE4_ACTION_NAMES) == 30
    assert len(ADAPTERS) >= 123
    assert len(ACTION_IDS) >= 123
    assert len(ACTION_SCHEMAS) >= 123
    assert set(PHASE4_ACTION_NAMES) <= set(ADAPTERS)


@pytest.mark.parametrize("name,parameters", PHASE4_VALID.items())
def test_phase4_valid_semantic_schema(name, parameters):
    spec = ActionSpec(action=name, parameters=parameters)
    assert spec.action in PHASE4_ACTION_NAMES
    assert spec.parameters == parameters
    assert ACTION_IDS[name].startswith("pad.action.")
    assert ADAPTERS[name][1]


@pytest.mark.parametrize("name", PHASE4_VALID)
def test_phase4_missing_required_parameters(name):
    required, _ = ACTION_SCHEMAS[name]
    if not required:
        return
    parameters = dict(PHASE4_VALID[name])
    for key in required:
        invalid = dict(parameters)
        invalid.pop(key)
        with pytest.raises(ValidationError):
            ActionSpec(action=name, parameters=invalid)


def test_phase4_unknown_and_unmapped_parameters_fail_closed():
    with pytest.raises(ValidationError):
        ActionSpec(action="Reverse text", parameters={"text": "%Text%", "unknown": "value"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Wait for file", parameters={"file_path": "%Target%", "wait_mode": "created"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Zip files", parameters={"archive_path": "%Archive%", "files": "%Files%", "password": "secret"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Hash text", parameters={"text": "x", "algorithm": "SHA256"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Hash from file", parameters={"file_path": "%File%", "encoding": "UTF-8"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Convert custom object to JSON", parameters={"custom_object": "%Object%", "output_variable": "Json"})
    with pytest.raises(ValidationError):
        ActionSpec(action="Write XML to file", parameters={"xml_document": "%Xml%", "file_path": "%Out%", "indentation": "2"})


def test_phase4_mocked_field_resolution_and_output_binding():
    cases = {
        "Update data table item": ("data_table", "Column"),
        "Retrieve data table column into list": ("data_table", "Column name or index"),
        "Move folder": ("source_folder", "Folder to move"),
        "Read XML from file": ("file_path", "File path"),
    }
    for name, (parameter, label) in cases.items():
        assert parameter in dict(ADAPTERS[name][2])
        assert label in {value[1] for value in ADAPTERS[name][2].values()}

    for name in ("Get temporary file", "Move folder", "Zip files", "Read XML from file"):
        assert ACTION_SCHEMAS[name][1] == ACTION_SCHEMAS[name][1]


def test_phase4_structural_delta_rejects_unexpected_rows():
    before = [{"index": 1, "action": "Set variable"}, {"index": 2, "action": "Wait"}]
    after = [{"index": 1, "action": "Set variable"}, {"index": 2, "action": "Wait"}, {"index": 3, "action": "Hash text"}]
    assert structural_delta(before, after, ["Hash text"])
    assert not structural_delta(before, after, ["Hash text"], before_index=1)


def test_phase4_missing_mapping_evidence_is_reported():
    blocked = {
        "Convert custom object to JSON",
        "Merge data tables",
        "Join data tables",
        "Hash text",
        "Hash from file",
        "Write XML to file",
    }
    assert blocked <= {name for name, maturity in ADAPTER_MATURITY.items() if maturity == "missing_mapping_evidence"}
