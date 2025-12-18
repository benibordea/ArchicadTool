import os
from ARH_Tool.ARCHICAD_TOOL_BUTOANE.src.ARCHICAD_TOOL_toggle import ArchiCADDocTool


def test_parse_projectinfo(tmp_path):
    sample = tmp_path / "sample.xml"
    sample.write_text(open(os.path.join("tests", "fixtures", "sample_projectinfo.xml"), "r", encoding="utf-8").read(), encoding="utf-8")

    obj = ArchiCADDocTool.__new__(ArchiCADDocTool)
    data = obj.parse_projectinfo_xml(str(sample))

    assert data.get("PROJECT_ID") == "AC-123"
    assert data.get("CUSTOM_VAL") == "42"
    assert data.get("PROJECT_NAME") == "Sample Project"
