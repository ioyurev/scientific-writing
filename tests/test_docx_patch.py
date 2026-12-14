"""Classical-school tests for scripts/docx_patch.py (Functional Core + Mutable Shell)."""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx_patch

W = f"{{{docx_patch.W_NS}}}"
CT = f"{{{docx_patch.CT_NS}}}"
REL = f"{{{docx_patch.REL_NS}}}"
FIXED_TS = "2026-04-06T12:00:00Z"


def _sample_ooxml_parts() -> docx_patch.OoxmlParts:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p>"
        "<w:r><w:rPr><w:i/></w:rPr>"
        '<w:t xml:space="preserve">Address: </w:t></w:r>'
        '<w:hyperlink r:id="rId2"><w:r><w:t>Old Link</w:t></w:r></w:hyperlink>'
        "</w:p>"
        "<w:p>"
        "<w:r><w:t>Formula paragraph </w:t></w:r>"
        "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>"
        "</w:p>"
        "<w:p><w:r><w:t>Obsolete duplicate paragraph</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Anchor for insertion</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Duplicate anchor text</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Duplicate anchor text</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{docx_patch.CT_NS}">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.document.main+xml"/>'
        "</Types>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{docx_patch.REL_NS}">'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        'Target="https://example.invalid/old" TargetMode="External"/>'
        "</Relationships>"
    ).encode()
    return docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=ct_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )


def _write_sample_docx(target: Path, parts: docx_patch.OoxmlParts) -> bytes:
    media_bytes = b"\x89PNG\r\n\x1a\nFAKEPNG"
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", parts.content_types_xml)
        zf.writestr("word/document.xml", parts.document_xml)
        zf.writestr("word/_rels/document.xml.rels", parts.rels_xml)
        zf.writestr("word/media/image1.png", media_bytes)
        if parts.comments_xml is not None:
            zf.writestr("word/comments.xml", parts.comments_xml)
    return media_bytes


def test_parse_markup_nested_bold_italic_and_indices() -> None:
    actual = docx_patch.parse_markup("<b>La_{2}O_{3}</b> and <i>S_{r}</i>^{2}")
    expected = (
        docx_patch.RunSegment(text="La", bold=True, italic=False, vert_align=None),
        docx_patch.RunSegment(
            text="2", bold=True, italic=False, vert_align="subscript"
        ),
        docx_patch.RunSegment(text="O", bold=True, italic=False, vert_align=None),
        docx_patch.RunSegment(
            text="3", bold=True, italic=False, vert_align="subscript"
        ),
        docx_patch.RunSegment(text=" and ", bold=False, italic=False, vert_align=None),
        docx_patch.RunSegment(text="S", bold=False, italic=True, vert_align=None),
        docx_patch.RunSegment(
            text="r", bold=False, italic=True, vert_align="subscript"
        ),
        docx_patch.RunSegment(
            text="2", bold=False, italic=False, vert_align="superscript"
        ),
    )
    assert actual == expected


def test_parse_markup_literal_brace_and_unclosed_tag_errors() -> None:
    literal = docx_patch.parse_markup("set } value")
    assert literal == (
        docx_patch.RunSegment(text="set ", bold=False, italic=False, vert_align=None),
        docx_patch.RunSegment(text="}", bold=False, italic=False, vert_align=None),
        docx_patch.RunSegment(text=" value", bold=False, italic=False, vert_align=None),
    )
    with pytest.raises(ValueError, match="Unclosed markup"):
        docx_patch.parse_markup("La_{2")
    with pytest.raises(ValueError, match="Unmatched </b>"):
        docx_patch.parse_markup("text</b>")


def test_parse_manifest_data_validation_and_errors() -> None:
    manifest = docx_patch.parse_manifest_data(
        {
            "comment_author": "Reviewer A",
            "comment_initials": "RA",
            "edits": [
                {
                    "id": "E-1",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: Clean",
                }
            ],
            "assertions": {"forbidden_substrings": ["Old"]},
        }
    )
    assert manifest.comment_author == "Reviewer A"
    assert manifest.comment_initials == "RA"
    assert len(manifest.edits) == 1

    with pytest.raises(TypeError):
        docx_patch.parse_manifest_data(["not-a-dict"])
    with pytest.raises(ValueError, match="cannot be empty"):
        docx_patch.parse_manifest_data({"edits": [{"op": "delete", "match": {}}]})
    with pytest.raises(ValueError, match="requires 'markup'"):
        docx_patch.parse_manifest_data(
            {"edits": [{"op": "replace", "match": {"equals": "x"}}]}
        )
    with pytest.raises(ValueError, match="requires 'comment'"):
        docx_patch.parse_manifest_data(
            {"edits": [{"op": "comment_only", "match": {"equals": "x"}}]}
        )


def test_patch_ooxml_parts_all_ops_and_hyperlink_cleanup() -> None:
    parts = _sample_ooxml_parts()
    manifest = docx_patch.parse_manifest_data(
        {
            "comment_author": "Reviewer A",
            "comment_initials": "RA",
            "edits": [
                {
                    "id": "E-REP",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: La_{2}O_{3} clean",
                    "comment": "Removed link",
                },
                {
                    "id": "E-CMT",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Check formula units",
                },
                {
                    "id": "E-DEL",
                    "op": "delete",
                    "match": {"equals": "Obsolete duplicate paragraph"},
                },
                {
                    "id": "E-INS",
                    "op": "insert_after",
                    "match": {"equals": "Anchor for insertion"},
                    "markup": "Inserted ^{4}S_{3/2} paragraph",
                },
            ],
            "assertions": {
                "forbidden_substrings": ["Old Link", "Obsolete duplicate"],
                "required_substrings": ["clean", "Inserted"],
                "max_removed_hyperlinks": 1,
            },
        }
    )

    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.inserted == 1
    assert outcome.deleted == 1
    assert outcome.comments_before == 0
    assert outcome.comments_added == 2
    assert outcome.after_stats.paragraphs == outcome.before_stats.paragraphs
    assert outcome.after_stats.omath == 1
    assert outcome.after_stats.hyperlinks == 0
    assert outcome.after_stats.comment_starts == 2
    assert outcome.after_stats.vert_aligns == 4
    assert outcome.parts.comments_xml is not None

    rels_root = etree.fromstring(outcome.parts.rels_xml)
    rel_ids = {el.get("Id") for el in rels_root.findall(f"{REL}Relationship")}
    assert "rId2" not in rel_ids

    comm_root = etree.fromstring(outcome.parts.comments_xml)
    comm_ids = [el.get(f"{W}id") for el in comm_root.findall(f"{W}comment")]
    comm_dates = {el.get(f"{W}date") for el in comm_root.findall(f"{W}comment")}
    assert comm_ids == ["0", "1"]
    assert comm_dates == {FIXED_TS}


def test_patch_ooxml_parts_appends_to_existing_comments() -> None:
    parts = _sample_ooxml_parts()
    first_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-1",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "comment": "First note",
                }
            ]
        }
    )
    first_outcome = docx_patch.patch_ooxml_parts(
        parts, first_manifest, timestamp_iso=FIXED_TS
    )

    second_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-2",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Second note",
                }
            ]
        }
    )
    second_outcome = docx_patch.patch_ooxml_parts(
        first_outcome.parts, second_manifest, timestamp_iso=FIXED_TS
    )

    assert second_outcome.comments_before == 1
    assert second_outcome.comments_added == 1
    assert second_outcome.parts.comments_xml is not None

    comm_root = etree.fromstring(second_outcome.parts.comments_xml)
    comm_ids = [el.get(f"{W}id") for el in comm_root.findall(f"{W}comment")]
    assert comm_ids == ["0", "1"]

    ct_root = etree.fromstring(second_outcome.parts.content_types_xml)
    ct_matches = [
        el
        for el in ct_root.findall(f"{CT}Override")
        if el.get("PartName") == "/word/comments.xml"
    ]
    assert len(ct_matches) == 1


def test_patch_ooxml_parts_rejects_protected_ambiguous_and_invariant_errors() -> None:
    parts = _sample_ooxml_parts()

    protected_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PROT",
                    "op": "replace",
                    "match": {"startswith": "Formula paragraph"},
                    "markup": "Overwrite math",
                }
            ]
        }
    )
    with pytest.raises(docx_patch.ProtectedNodeError):
        docx_patch.patch_ooxml_parts(parts, protected_manifest, timestamp_iso=FIXED_TS)

    ambiguous_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-AMB",
                    "op": "delete",
                    "match": {"equals": "Duplicate anchor text"},
                }
            ]
        }
    )
    with pytest.raises(docx_patch.AnchorMatchError):
        docx_patch.patch_ooxml_parts(parts, ambiguous_manifest, timestamp_iso=FIXED_TS)

    bad_assert_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-INV",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: clean",
                }
            ],
            "assertions": {"forbidden_substrings": ["Anchor for insertion"]},
        }
    )
    with pytest.raises(docx_patch.InvariantViolationError):
        docx_patch.patch_ooxml_parts(parts, bad_assert_manifest, timestamp_iso=FIXED_TS)


def test_apply_patch_dry_run_and_commit_preserve_media(tmp_path: Path) -> None:
    docx_file = tmp_path / "sample.docx"
    expected_media = _write_sample_docx(docx_file, _sample_ooxml_parts())
    original_bytes = docx_file.read_bytes()

    manifest = docx_patch.parse_manifest_data(
        {
            "comment_author": "Tester",
            "comment_initials": "TS",
            "edits": [
                {
                    "id": "E-1",
                    "op": "replace",
                    "match": {"equals": "Anchor for insertion"},
                    "markup": "Updated ^{2}H_{11/2}",
                    "comment": "Verified",
                }
            ],
        }
    )

    dry_report = docx_patch.apply_patch(
        docx_file, manifest, dry_run=True, timestamp_iso=FIXED_TS
    )
    assert dry_report.dry_run is True
    assert docx_file.read_bytes() == original_bytes

    cand_file = tmp_path / "cand.docx"
    commit_report = docx_patch.apply_patch(
        docx_file,
        manifest,
        candidate_path=cand_file,
        dry_run=False,
        timestamp_iso=FIXED_TS,
    )
    assert commit_report.dry_run is False
    assert commit_report.comments_added == 1
    assert cand_file.is_file()

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == expected_media
        assert "word/comments.xml" in zf.namelist()


def test_apply_patch_fails_when_word_lock_file_present(tmp_path: Path) -> None:
    docx_file = tmp_path / "sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())
    (tmp_path / "~$sample.docx").write_bytes(b"lock")

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-1",
                    "op": "delete",
                    "match": {"equals": "Obsolete duplicate paragraph"},
                }
            ]
        }
    )
    with pytest.raises(docx_patch.DocxLockError):
        docx_patch.apply_patch(docx_file, manifest, timestamp_iso=FIXED_TS)


def test_cli_main_json_output_and_exit_codes(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    docx_file = tmp_path / "cli_sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())
    manifest_file = tmp_path / "edits.json"
    manifest_file.write_text(
        json.dumps(
            {
                "edits": [
                    {
                        "id": "CLI-1",
                        "op": "comment_only",
                        "match": {"equals": "Anchor for insertion"},
                        "comment": "CLI note",
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    rc_ok = docx_patch.main([str(docx_file), str(manifest_file), "--format", "json"])
    captured_ok = capsys.readouterr()
    assert rc_ok == 0
    assert captured_ok.err == ""
    payload = json.loads(captured_ok.out)
    assert payload["comments_added"] == 1

    bad_manifest = tmp_path / "bad.json"
    bad_manifest.write_text("{invalid", encoding="utf-8")
    assert docx_patch.main([str(docx_file), str(bad_manifest)]) == 2

    missing_docx = tmp_path / "missing.docx"
    assert docx_patch.main([str(missing_docx), str(manifest_file)]) == 3

    miss_anchor_manifest = tmp_path / "miss.json"
    miss_anchor_manifest.write_text(
        json.dumps(
            {
                "edits": [
                    {
                        "id": "CLI-MISS",
                        "op": "delete",
                        "match": {"equals": "Nonexistent text"},
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    assert docx_patch.main([str(docx_file), str(miss_anchor_manifest)]) == 4


def test_sym_matching_and_replace_existing_comments() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>R=1-(max</w:t>"
        '<w:sym w:font="Symbol" w:char="F07C"/>'
        "<w:t>FIR</w:t>"
        '<w:sym w:font="Symbol" w:char="F07C"/>'
        "<w:t>)</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    base_parts = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base_parts.content_types_xml,
        rels_xml=base_parts.rels_xml,
        comments_xml=None,
    )

    first_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SYM",
                    "op": "comment_only",
                    "match": {"startswith": "R=1-(max|FIR|)"},
                    "comment": "Old comment 1",
                },
                {
                    "id": "E-P2",
                    "op": "replace",
                    "match": {"equals": "Second paragraph"},
                    "markup": "Second paragraph v1",
                    "comment": "Old comment 2",
                },
            ]
        }
    )
    first_out = docx_patch.patch_ooxml_parts(
        parts, first_manifest, timestamp_iso=FIXED_TS
    )
    assert first_out.comments_added == 2
    assert first_out.comments_removed == 0

    second_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SYM-UPD",
                    "op": "comment_only",
                    "match": {"startswith": "R=1-(max|FIR|)"},
                    "comment": "New verified comment 1",
                    "replace_existing_comments": True,
                },
                {
                    "id": "E-P2-UPD",
                    "op": "replace",
                    "match": {"equals": "Second paragraph v1"},
                    "markup": "Second paragraph v2",
                    "comment": "New verified comment 2",
                    "replace_existing_comments": True,
                },
            ]
        }
    )
    second_out = docx_patch.patch_ooxml_parts(
        first_out.parts, second_manifest, timestamp_iso=FIXED_TS
    )
    assert second_out.comments_before == 2
    assert second_out.comments_removed == 2
    assert second_out.comments_added == 2
    assert second_out.after_stats.comment_starts == 2
    assert second_out.parts.comments_xml is not None

    comm_text = second_out.parts.comments_xml.decode("utf-8")
    assert "Old comment 1" not in comm_text
    assert "Old comment 2" not in comm_text
    assert "New verified comment 1" in comm_text
    assert "New verified comment 2" in comm_text


def test_replace_substring_preserves_omath_across_split_runs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body><w:p>"
        "<m:oMath><m:r><m:t>dT=1/Sr</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> (5), see [</w:t></w:r>'
        "<w:r><w:t>57</w:t></w:r>"
        '<w:r><w:t xml:space="preserve">]. Formula [</w:t></w:r>'
        "<w:r><w:t>57</w:t></w:r>"
        "<w:r><w:t>]:</w:t></w:r>"
        "</w:p></w:body></w:document>"
    ).encode()
    base_parts = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base_parts.content_types_xml,
        rels_xml=base_parts.rels_xml,
        comments_xml=None,
    )

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SUB",
                    "op": "replace_substring",
                    "match": {"contains": ["Formula [57]:"]},
                    "replacements": [
                        {"old": "[57]", "new": "[38]", "expected_count": 2}
                    ],
                }
            ],
            "assertions": {
                "forbidden_substrings": ["[57]"],
                "required_substrings": ["see [38]. Formula [38]:"],
            },
        }
    )
    out = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.after_stats.omath == 1

    bad_count_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-BAD",
                    "op": "replace_substring",
                    "match": {"contains": ["Formula [57]:"]},
                    "replacements": [
                        {"old": "[57]", "new": "[38]", "expected_count": 1}
                    ],
                }
            ]
        }
    )
    with pytest.raises(docx_patch.AnchorMatchError):
        docx_patch.patch_ooxml_parts(parts, bad_count_manifest, timestamp_iso=FIXED_TS)


def test_match_rule_occurrence_deletes_second_duplicate_only() -> None:
    parts = _sample_ooxml_parts()
    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DUP2",
                    "op": "delete",
                    "match": {
                        "equals": "Duplicate anchor text",
                        "occurrence": 2,
                    },
                }
            ]
        }
    )
    out = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.deleted == 1
    assert out.after_stats.paragraphs == out.before_stats.paragraphs - 1
    assert "Duplicate anchor text" in out.parts.document_xml.decode("utf-8")

    too_high = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DUP3",
                    "op": "delete",
                    "match": {
                        "equals": "Duplicate anchor text",
                        "occurrence": 3,
                    },
                }
            ]
        }
    )
    with pytest.raises(docx_patch.AnchorMatchError):
        docx_patch.patch_ooxml_parts(parts, too_high, timestamp_iso=FIXED_TS)

    with pytest.raises(ValueError, match="positive integer"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-BAD-OCC",
                        "op": "delete",
                        "match": {"equals": "x", "occurrence": 0},
                    }
                ]
            }
        )


def test_parse_manifest_rejects_self_contradictory_forbidden_substrings() -> None:
    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-1",
                        "op": "replace",
                        "match": {"equals": "old"},
                        "markup": "fluorescence intensity ratio",
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["luorescence"],
                    "required_substrings": ["fluorescence intensity ratio"],
                },
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-2",
                        "op": "insert_after",
                        "match": {"equals": "anchor"},
                        "markup": "Placeholder for [48] reference",
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["[48]"],
                },
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-3",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "[57]", "new": "ref [57]"}],
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["[57]"],
                },
            }
        )


def test_has_drawing_filter_skips_drawing_paragraph_on_empty_delete() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p/>"
        "<w:p><w:r><w:t>Keep me</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-EMPTY",
                    "op": "delete",
                    "match": {"equals": "", "has_drawing": False},
                }
            ]
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.deleted == 1
    assert outcome.after_stats.paragraphs == 2
    assert outcome.after_stats.drawings == 1


def test_insert_table_after_with_markup_vmerge_colspan_and_note() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Table 1. Metrics</w:t></w:r></w:p>"
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/></w:sectPr>'
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-TBL",
                    "op": "insert_table_after",
                    "match": {"equals": "Table 1. Metrics"},
                    "comment": "Added native table",
                    "table": {
                        "borders": "academic",
                        "headers": ["Sample", {"markup": "R^{2}", "col_span": 2}],
                        "rows": [
                            [
                                {"markup": "A", "v_merge": "restart"},
                                "BG",
                                {"markup": "1,70 × 10^{-2}", "bold": True},
                            ],
                            [
                                {"markup": "", "v_merge": "continue"},
                                "FS",
                                "1,54 × 10^{-2}",
                            ],
                        ],
                        "note": "Note: <b>FS</b> wins.",
                    },
                }
            ],
            "assertions": {"required_substrings": ["Note: FS wins.", "1,70 × 10"]},
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.after_stats.tables == 1
    assert outcome.comments_added == 1
    assert outcome.after_stats.vert_aligns == 3
    assert outcome.after_stats.paragraphs == 1 + 2 + 6 + 1

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tbl_w = tbl.find(f"{W}tblPr/{W}tblW")
    assert tbl_w is not None
    assert tbl_w.get(f"{W}w") == "9355"
    left_border = tbl.find(f"{W}tblPr/{W}tblBorders/{W}left")
    top_border = tbl.find(f"{W}tblPr/{W}tblBorders/{W}top")
    assert left_border is not None and left_border.get(f"{W}val") == "none"
    assert top_border is not None and top_border.get(f"{W}val") == "single"

    rows = tbl.findall(f"{W}tr")
    assert len(rows) == 3
    row_iter = iter(rows)
    r0 = next(row_iter)
    r1 = next(row_iter)
    r2 = next(row_iter)
    assert r0.find(f"{W}trPr/{W}tblHeader") is not None
    assert r1.find(f"{W}trPr/{W}tblHeader") is None
    r0_cells = iter(r0.findall(f"{W}tc"))
    next(r0_cells)
    span_cell_gs = next(r0_cells).find(f"{W}tcPr/{W}gridSpan")
    assert span_cell_gs is not None and span_cell_gs.get(f"{W}val") == "2"

    vmerge_r1 = next(iter(r1.findall(f"{W}tc"))).find(f"{W}tcPr/{W}vMerge")
    vmerge_r2 = next(iter(r2.findall(f"{W}tc"))).find(f"{W}tcPr/{W}vMerge")
    assert vmerge_r1 is not None and vmerge_r1.get(f"{W}val") == "restart"
    assert vmerge_r2 is not None and vmerge_r2.get(f"{W}val") is None

    body_paras = v_doc.findall(f"{W}body/{W}p")
    assert any(docx_patch._para_text(p) == "Note: FS wins." for p in body_paras)


def test_replace_with_table_requires_opt_in_for_drawing_and_protects_omath() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    table_payload = {"headers": ["Col1", "Col2"], "rows": [["1", "2"]]}

    no_opt_in = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-NO-OPT",
                    "op": "replace_with_table",
                    "match": {"equals": "", "has_drawing": True},
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(docx_patch.ProtectedNodeError):
        docx_patch.patch_ooxml_parts(parts, no_opt_in, timestamp_iso=FIXED_TS)

    omath_target = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MATH",
                    "op": "replace_with_table",
                    "match": {"equals": ""},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(docx_patch.AnchorMatchError):
        docx_patch.patch_ooxml_parts(parts, omath_target, timestamp_iso=FIXED_TS)

    omath_occ2 = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MATH-2",
                    "op": "replace_with_table",
                    "match": {"equals": "", "occurrence": 2},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(docx_patch.ProtectedNodeError):
        docx_patch.patch_ooxml_parts(parts, omath_occ2, timestamp_iso=FIXED_TS)

    allowed = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-OK",
                    "op": "replace_with_table",
                    "match": {"equals": "", "has_drawing": True},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, allowed, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.drawings_removed == 1
    assert outcome.deleted == 1
    assert outcome.after_stats.tables == 1
    assert outcome.after_stats.drawings == 0
    assert outcome.after_stats.omath == 1


def test_parse_manifest_validates_table_specs_and_forbidden_table_text() -> None:
    with pytest.raises(ValueError, match="inconsistent column count"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-COLS",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {"headers": ["A", "B"], "rows": [["1"]]},
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="at least one header or data row"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-EMPTY-TBL",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {"headers": [], "rows": []},
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-FORB-TBL",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {
                            "headers": ["Col"],
                            "rows": [["bad-val"]],
                        },
                    }
                ],
                "assertions": {"forbidden_substrings": ["bad-val"]},
            }
        )


def test_insert_table_after_multiline_headers_col_widths_and_invalid_align() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MULTI-HDR",
                    "op": "insert_table_after",
                    "match": {"equals": "Anchor"},
                    "table": {
                        "col_widths_dxa": [1500, 2500],
                        "headers": [
                            [{"markup": "Group", "col_span": 2}],
                            ["Left", "Right"],
                        ],
                        "rows": [
                            [
                                {"markup": "a", "align": "left"},
                                {"markup": "1,0", "align": "right"},
                            ]
                        ],
                    },
                }
            ]
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.after_stats.paragraphs == 1 + 1 + 2 + 2

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tbl_w = tbl.find(f"{W}tblPr/{W}tblW")
    assert tbl_w is not None and tbl_w.get(f"{W}w") == "4000"
    rows = tbl.findall(f"{W}tr")
    assert len(rows) == 3
    row_iter = iter(rows)
    r0 = next(row_iter)
    r1 = next(row_iter)
    r2 = next(row_iter)
    assert r0.find(f"{W}trPr/{W}tblHeader") is not None
    assert r1.find(f"{W}trPr/{W}tblHeader") is not None
    dc_iter = iter(r2.findall(f"{W}tc"))
    dc0 = next(dc_iter)
    dc1 = next(dc_iter)
    assert dc0.find(f"{W}p/{W}pPr/{W}jc").get(f"{W}val") == "left"
    assert dc1.find(f"{W}p/{W}pPr/{W}jc").get(f"{W}val") == "right"

    with pytest.raises(ValueError, match="invalid cell align"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-BAD-ALIGN",
                        "op": "insert_table_after",
                        "match": {"equals": "Anchor"},
                        "table": {
                            "headers": ["A"],
                            "rows": [[{"markup": "x", "align": "justify"}]],
                        },
                    }
                ]
            }
        )


def test_replace_substring_ignores_proof_err_markers() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body><w:p>"
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> method </w:t></w:r>'
        '<w:proofErr w:type="spellStart"/>'
        "<w:r><w:t>Trust</w:t></w:r>"
        '<w:proofErr w:type="spellEnd"/>'
        '<w:r><w:t xml:space="preserve"> Region</w:t></w:r>'
        "</w:p></w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PROOF",
                    "op": "replace_substring",
                    "match": {"contains": ["Trust Region"]},
                    "replacements": [
                        {
                            "old": "method Trust Region",
                            "new": "algorithm TRF",
                            "expected_count": 1,
                        }
                    ],
                }
            ],
            "assertions": {"required_substrings": ["algorithm TRF"]},
        }
    )
    out = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.after_stats.omath == 1


def test_allow_protected_delete_and_comment_removal_without_new_comment() -> None:
    parts = _sample_ooxml_parts()
    add_cmt = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-C1",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Remove this formula",
                },
                {
                    "id": "E-C2",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "comment": "Strip me only",
                },
            ]
        }
    )
    with_cmts = docx_patch.patch_ooxml_parts(parts, add_cmt, timestamp_iso=FIXED_TS)

    blocked_del = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-BLOCK",
                    "op": "delete",
                    "match": {"startswith": "Formula paragraph"},
                }
            ]
        }
    )
    with pytest.raises(docx_patch.ProtectedNodeError):
        docx_patch.patch_ooxml_parts(
            with_cmts.parts, blocked_del, timestamp_iso=FIXED_TS
        )

    allowed_del = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-OK",
                    "op": "delete",
                    "match": {"startswith": "Formula paragraph"},
                    "allow_protected_delete": True,
                    "replace_existing_comments": True,
                },
                {
                    "id": "E-STRIP-CMT",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "replace_existing_comments": True,
                },
            ]
        }
    )
    out = docx_patch.patch_ooxml_parts(
        with_cmts.parts, allowed_del, timestamp_iso=FIXED_TS
    )
    assert out.deleted == 1
    assert out.omath_removed == 1
    assert out.after_stats.omath == 0
    assert out.comments_removed == 2
    assert out.comments_added == 0
    assert out.after_stats.comment_starts == 0


def _make_fake_png(width: int, height: int) -> bytes:
    ihdr_len = (13).to_bytes(4, "big")
    w_bytes = width.to_bytes(4, "big")
    h_bytes = height.to_bytes(4, "big")
    return docx_patch.PNG_SIGNATURE + ihdr_len + b"IHDR" + w_bytes + h_bytes + b"\x08\x02\x00\x00\x00"


def test_replace_media_updates_bytes_and_aspect_ratio(tmp_path: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}" '
        f'xmlns:a="{docx_patch.A_NS}" xmlns:wp="{docx_patch.WP_NS}" '
        f'xmlns:pic="{docx_patch.PIC_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic>"
        '<pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{docx_patch.REL_NS}">'
        f'<Relationship Id="rId5" Type="{docx_patch.IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "with_fig.docx"
    _write_sample_docx(docx_file, parts)

    new_png = tmp_path / "fig3_new.png"
    new_png_bytes = _make_fake_png(width=2000, height=1000)
    new_png.write_bytes(new_png_bytes)

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-IMG",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "fig3_new.png",
                }
            ]
        }
    )
    report = docx_patch.apply_patch(
        docx_file,
        manifest,
        dry_run=False,
        timestamp_iso=FIXED_TS,
        manifest_dir=tmp_path,
    )
    assert report.media_replaced == 1
    assert report.after_stats.drawings == 1

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == new_png_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{docx_patch.WP}extent")
        a_ext = v_doc.find(f".//{docx_patch.PIC}spPr/{docx_patch.A}xfrm/{docx_patch.A}ext")
        assert wp_ext is not None and wp_ext.get("cy") == "2000000"
        assert a_ext is not None and a_ext.get("cy") == "2000000"


def test_cli_inspect_mode_reports_structure_and_segments(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    docx_file = tmp_path / "inspect_sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())

    rc_json = docx_patch.main([str(docx_file), "--inspect", "--format", "json"])
    cap_json = capsys.readouterr()
    assert rc_json == 0
    payload = json.loads(cap_json.out)
    assert payload["stats"]["omath"] == 1
    assert payload["media"] == ["word/media/image1.png"]
    formula_para = next(
        p for p in payload["paragraphs"] if "oMath" in p["protected_tags"]
    )
    assert formula_para["segments"] == ["Formula paragraph "]

    rc_md = docx_patch.main([str(docx_file), "--inspect", "--format", "markdown"])
    cap_md = capsys.readouterr()
    assert rc_md == 0
    assert "# DOCX INSPECT REPORT" in cap_md.out
    assert "[PROT=oMath]" in cap_md.out


def _make_dual_svg_docx(target: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}" '
        f'xmlns:a="{docx_patch.A_NS}" xmlns:wp="{docx_patch.WP_NS}" '
        f'xmlns:pic="{docx_patch.PIC_NS}" xmlns:asvg="{docx_patch.ASVG_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>"
        '<a:blip r:embed="rId5"><a:extLst>'
        f'<a:ext uri="{docx_patch.SVG_BLIP_EXT_URI}">'
        '<asvg:svgBlip r:embed="rId6"/></a:ext>'
        "</a:extLst></a:blip></pic:blipFill>"
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{docx_patch.REL_NS}">'
        f'<Relationship Id="rId5" Type="{docx_patch.IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        f'<Relationship Id="rId6" Type="{docx_patch.IMAGE_REL_TYPE}" '
        'Target="media/image2.svg"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", base.content_types_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/_rels/document.xml.rels", rels_xml)
        zf.writestr("word/media/image1.png", _make_fake_png(100, 100))
        zf.writestr("word/media/image2.svg", b"<svg>old</svg>")


def test_replace_media_strips_stale_svg_blip_on_png_only_replacement(
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "dual_strip.docx"
    _make_dual_svg_docx(docx_file)
    new_png = tmp_path / "new.png"
    new_png_bytes = _make_fake_png(1600, 800)
    new_png.write_bytes(new_png_bytes)

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PNG",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "new.png",
                }
            ]
        }
    )
    report = docx_patch.apply_patch(
        docx_file,
        manifest,
        dry_run=False,
        timestamp_iso=FIXED_TS,
        manifest_dir=tmp_path,
    )
    assert report.media_replaced == 1
    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.read("word/media/image1.png") == new_png_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        assert v_doc.find(f".//{docx_patch.ASVG}svgBlip") is None


def test_replace_media_updates_both_png_and_svg_blip_when_svg_path_given(
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "dual_both.docx"
    _make_dual_svg_docx(docx_file)
    new_png = tmp_path / "new.png"
    new_svg = tmp_path / "new.svg"
    new_png_bytes = _make_fake_png(2000, 1000)
    new_svg_bytes = b"<svg>updated-vector</svg>"
    new_png.write_bytes(new_png_bytes)
    new_svg.write_bytes(new_svg_bytes)

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-BOTH",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "new.png",
                    "svg_path": "new.svg",
                }
            ]
        }
    )
    report = docx_patch.apply_patch(
        docx_file,
        manifest,
        dry_run=False,
        timestamp_iso=FIXED_TS,
        manifest_dir=tmp_path,
    )
    assert report.media_replaced == 1
    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == new_png_bytes
        assert zf.read("word/media/image2.svg") == new_svg_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        svg_el = v_doc.find(f".//{docx_patch.ASVG}svgBlip")
        assert svg_el is not None and svg_el.get(f"{docx_patch.R}embed") == "rId6"


def test_deterministic_base_rpr_style_overrides_and_substring_rpr_flags() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p>"
        "<w:r><w:rPr><w:i/></w:rPr><w:t>G</w:t></w:r>"
        "<w:r><w:t> is the excess Gibbs energy of the ternary melt.</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        "<w:r><w:t>data</w:t></w:r>"
        '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[1–3]</w:t></w:r>'
        "</w:p>"
        '<w:p><w:pPr><w:pStyle w:val="ad"/></w:pPr>'
        "<w:r><w:rPr><w:b/></w:rPr><w:t>Рис. 1. Зависимость энергии.</w:t></w:r>"
        "</w:p>"
        '<w:p><w:pPr><w:pStyle w:val="af4"/></w:pPr>'
        "<w:r><w:t>Author biography paragraph</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{docx_patch.W_NS}">'
        "<w:docDefaults>"
        '<w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/>'
        '<w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        "<w:pPrDefault><w:pPr/></w:pPrDefault>"
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/>'
        '<w:rPr><w:sz w:val="28"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="ad"><w:name w:val="caption"/>'
        "<w:rPr><w:b/></w:rPr></w:style>"
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )

    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "body_font_size_pt": 12.0,
                "body_line_dxa": 360,
                "style_overrides": {
                    "ad": {
                        "align": "both",
                        "first_line_dxa": 0,
                        "clear_run_bold": True,
                    }
                },
            },
            "edits": [
                {
                    "id": "E-DOM",
                    "op": "replace",
                    "match": {"startswith": "G is the excess"},
                    "markup": "Replaced body paragraph without accidental italic.",
                },
                {
                    "id": "E-CIT",
                    "op": "replace_substring",
                    "match": {"startswith": "data[1–3]"},
                    "replacements": [
                        {
                            "old": "[1–3]",
                            "new": " [1–3]",
                            "expected_count": 1,
                            "clear_vert_align": True,
                        }
                    ],
                },
                {
                    "id": "E-CAP",
                    "op": "replace_substring",
                    "match": {"startswith": "Рис. 1."},
                    "p_format": {"first_line_dxa": 0, "clear_run_bold": True},
                    "replacements": [
                        {
                            "old": "Рис. 1.",
                            "new": "Рис. 1.",
                            "expected_count": 1,
                            "set_bold": True,
                        }
                    ],
                },
                {
                    "id": "E-BIO",
                    "op": "format_only",
                    "match": {"equals": "Author biography paragraph"},
                    "p_format": {
                        "style": "none",
                        "align": "both",
                        "first_line_dxa": 709,
                    },
                },
            ],
            "assertions": {
                "required_substrings": ["data [1–3]"],
            },
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    inspected = docx_patch.inspect_ooxml(
        outcome.parts, target="test.docx", size_bytes=100
    )
    assert len(inspected.superscript_citations) == 0
    assert inspected.inline_citations_count == 1
    assert "font=Times New Roman sz=24" in inspected.doc_defaults_rpr

    paras = list(inspected.paragraphs)
    p_dom = next(p for p in paras if p.text.startswith("Replaced body"))
    assert all("flags=-" in rsig for rsig in p_dom.rpr_sigs)

    p_cap = next(p for p in paras if p.text.startswith("Рис. 1."))
    assert len(p_cap.rpr_sigs) == 2
    assert any("flags=B" in rsig for rsig in p_cap.rpr_sigs)
    assert any("flags=-" in rsig for rsig in p_cap.rpr_sigs)

    p_bio = next(p for p in paras if p.text == "Author biography paragraph")
    assert p_bio.style is None
    assert "first=709" in p_bio.ppr_sig


def test_parse_markup_highlight_tags_and_errors() -> None:
    parsed = docx_patch.parse_markup("Keep <hl:cyan><b>[CHECK]</b></hl> clear")
    assert parsed == (
        docx_patch.RunSegment(
            text="Keep ", bold=False, italic=False, vert_align=None, highlight=None
        ),
        docx_patch.RunSegment(
            text="[CHECK]", bold=True, italic=False, vert_align=None, highlight="cyan"
        ),
        docx_patch.RunSegment(
            text=" clear", bold=False, italic=False, vert_align=None, highlight=None
        ),
    )
    with pytest.raises(ValueError, match="Unsupported highlight color"):
        docx_patch.parse_markup("<hl:neon>x</hl>")
    with pytest.raises(ValueError, match="Unmatched </hl>"):
        docx_patch.parse_markup("text</hl>")
    with pytest.raises(ValueError, match="Unclosed markup"):
        docx_patch.parse_markup("<hl:cyan>open")


def test_style_inheritance_custom_style_and_override_cleanup() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/><w:ind w:firstLine="709"/></w:pPr>'
        '<w:r><w:rPr><w:color w:val="00B0F0"/><w:sz w:val="28"/>'
        '<w:highlight w:val="yellow"/></w:rPr><w:t>1. INTRO</w:t></w:r>'
        "</w:p>"
        "<w:p>"
        '<w:pPr><w:rPr><w:color w:val="0F1115"/><w:highlight w:val="yellow"/>'
        '<w:sz w:val="28"/></w:rPr></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>'
        '<w:color w:val="0F1115"/><w:highlight w:val="white"/></w:rPr>'
        "<w:t>D</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
        '<w:sz w:val="28"/><w:color w:val="0F1115"/></w:rPr>'
        "<w:t> unchanged body</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
        "<w:r><w:t>Ref item</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:color w:val="C00000"/><w:highlight w:val="yellow"/></w:rPr>'
        "<w:t>Funding placeholder</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{docx_patch.W_NS}">'
        "<w:docDefaults>"
        '<w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        "<w:pPrDefault><w:pPr/></w:pPrDefault>"
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="10"><w:name w:val="heading 1"/>'
        '<w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )

    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "body_font_size_pt": 12.0,
                "clear_direct_color": True,
                "clear_direct_highlight": True,
                "use_style_inheritance": True,
                "style_overrides": {
                    "10": {
                        "align": "left",
                        "first_line_dxa": 0,
                        "space_before_dxa": 240,
                        "space_after_dxa": 120,
                        "set_bold": True,
                        "keep_next": True,
                        "font_size_pt": 12.0,
                    },
                    "JACReference": {
                        "display_name": "JAC Reference",
                        "based_on": "a",
                        "align": "both",
                        "left_dxa": 482,
                        "hanging_dxa": 482,
                        "space_after_dxa": 80,
                        "line_dxa": 360,
                    },
                },
            },
            "edits": [
                {
                    "id": "E-H1",
                    "op": "replace",
                    "match": {"equals": "1. INTRO"},
                    "markup": "1. Introduction",
                    "p_format": {"style": "10", "clear_direct_ppr": True},
                },
                {
                    "id": "E-REF",
                    "op": "replace",
                    "match": {"equals": "Ref item"},
                    "markup": "[1] Author, Title, J. 1 (2026) 1–5.",
                    "p_format": {
                        "style": "JACReference",
                        "clear_direct_ppr": True,
                        "clear_num_pr": True,
                    },
                },
                {
                    "id": "E-FUND",
                    "op": "replace",
                    "match": {"equals": "Funding placeholder"},
                    "markup": "Supported by <hl:cyan>[CONFIRM FEWZ]</hl>.",
                },
            ],
        }
    )

    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    h1_style = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "10"
    )
    assert h1_style.find(f"{W}rPr/{W}color") is None
    assert h1_style.find(f"{W}rPr/{W}b") is not None
    assert h1_style.find(f"{W}pPr/{W}keepNext") is not None

    ref_style = next(
        st
        for st in v_styles.findall(f"{W}style")
        if st.get(f"{W}styleId") == "JACReference"
    )
    assert ref_style.find(f"{W}name").get(f"{W}val") == "JAC Reference"
    assert ref_style.find(f"{W}basedOn").get(f"{W}val") == "a"
    assert ref_style.find(f"{W}qFormat") is not None

    v_doc = etree.fromstring(outcome.parts.document_xml)
    assert v_doc.find(f".//{W}color") is None
    assert v_doc.find(f".//{W}numPr") is None

    hl_nodes = list(v_doc.iter(f"{W}highlight"))
    assert len(hl_nodes) == 1
    assert next(iter(hl_nodes)).get(f"{W}val") == "cyan"

    body_paras = v_doc.findall(f"{W}body/{W}p")
    p_iter = iter(body_paras)
    p_h1 = next(p_iter)
    p_unchanged = next(p_iter)
    p_ref = next(p_iter)
    assert p_h1.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "10"
    assert p_h1.find(f"{W}pPr/{W}jc") is None
    assert p_h1.find(f"{W}pPr/{W}ind") is None
    assert p_ref.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "JACReference"

    assert p_unchanged.find(f"{W}pPr/{W}rPr") is None
    sym_run_iter = iter(p_unchanged.findall(f"{W}r"))
    r_sym = next(sym_run_iter)
    r_plain = next(sym_run_iter)
    assert r_sym.find(f"{W}rPr/{W}rFonts").get(f"{W}ascii") == "Symbol"
    assert r_plain.find(f"{W}rPr") is None


def _make_fake_tiff(width: int, height: int) -> bytes:
    header = b"II" + (42).to_bytes(2, "little") + (8).to_bytes(4, "little")
    num_entries = (2).to_bytes(2, "little")
    e_width = (
        (256).to_bytes(2, "little")
        + (4).to_bytes(2, "little")
        + (1).to_bytes(4, "little")
        + width.to_bytes(4, "little")
    )
    e_height = (
        (257).to_bytes(2, "little")
        + (4).to_bytes(2, "little")
        + (1).to_bytes(4, "little")
        + height.to_bytes(4, "little")
    )
    return header + num_entries + e_width + e_height + b"\x00\x00\x00\x00"


def test_replace_media_tiff_aspect_width_and_cleanup_flags(tmp_path: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}" '
        f'xmlns:a="{docx_patch.A_NS}" xmlns:wp="{docx_patch.WP_NS}" '
        f'xmlns:pic="{docx_patch.PIC_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        '<wp:docPr id="5" name="Pic 5" descr="C:\\private\\old.tif"/>'
        "<a:graphic><a:graphicData><pic:pic>"
        '<pic:nvPicPr><pic:cNvPr id="0" name="P5" descr="C:\\private\\old.tif"/>'
        "<pic:cNvPicPr/></pic:nvPicPr>"
        '<pic:blipFill><a:blip r:embed="rId5"/>'
        '<a:srcRect t="9919"/><a:stretch/></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{docx_patch.REL_NS}">'
        f'<Relationship Id="rId5" Type="{docx_patch.IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "tiff_replace.docx"
    _write_sample_docx(docx_file, parts)

    new_tiff = tmp_path / "fig6_new.tiff"
    new_tiff_bytes = _make_fake_tiff(width=1400, height=700)
    new_tiff.write_bytes(new_tiff_bytes)

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-TIFF",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "fig6_new.tiff",
                    "target_width_cm": 10.0,
                    "clear_src_rect": True,
                    "clear_pic_descr": True,
                }
            ]
        }
    )
    report = docx_patch.apply_patch(
        docx_file,
        manifest,
        dry_run=False,
        timestamp_iso=FIXED_TS,
        manifest_dir=tmp_path,
    )
    assert report.media_replaced == 1
    assert report.after_stats.drawings == 1

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{docx_patch.WP}extent")
        a_ext = v_doc.find(
            f".//{docx_patch.PIC}spPr/{docx_patch.A}xfrm/{docx_patch.A}ext"
        )
        assert wp_ext is not None
        assert wp_ext.get("cx") == "3600000"
        assert wp_ext.get("cy") == "1800000"
        assert a_ext is not None
        assert a_ext.get("cx") == "3600000"
        assert a_ext.get("cy") == "1800000"
        assert v_doc.find(f".//{docx_patch.A}srcRect") is None
        doc_pr = v_doc.find(f".//{docx_patch.WP}docPr")
        c_nv_pr = v_doc.find(f".//{docx_patch.PIC}cNvPr")
        assert doc_pr is not None and "descr" not in doc_pr.attrib
        assert c_nv_pr is not None and "descr" not in c_nv_pr.attrib


def test_replace_media_object_to_drawing_migration(tmp_path: Path) -> None:
    v_ns = "urn:schemas-microsoft-com:vml"
    o_ns = "urn:schemas-microsoft-com:office:office"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}" '
        f'xmlns:v="{v_ns}" xmlns:o="{o_ns}">'
        "<w:body><w:p><w:r><w:object>"
        '<v:shape id="_x0000_i1025" style="width:200pt;height:100pt">'
        '<v:imagedata r:id="rId21" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Origin50.Graph" r:id="rId22"/>'
        "</w:object></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{docx_patch.REL_NS}">'
        f'<Relationship Id="rId21" Type="{docx_patch.IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        '<Relationship Id="rId22" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" '
        'Target="embeddings/ole1.bin"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "ole_replace.docx"
    _write_sample_docx(docx_file, parts)

    new_tiff = tmp_path / "fig13.tiff"
    new_tiff_bytes = _make_fake_tiff(width=1000, height=500)
    new_tiff.write_bytes(new_tiff_bytes)

    manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-OBJ",
                    "op": "replace_media",
                    "match": {"equals": ""},
                    "media_path": "fig13.tiff",
                    "target_width_cm": 12.0,
                    "allow_object_to_drawing": True,
                }
            ]
        }
    )
    report = docx_patch.apply_patch(
        docx_file,
        manifest,
        dry_run=False,
        timestamp_iso=FIXED_TS,
        manifest_dir=tmp_path,
    )
    assert report.drawings_added == 1
    assert report.ole_objects_removed == 1
    assert report.after_stats.drawings == 1
    assert report.after_stats.ole_objects == 0

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        v_rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        rel_ids = {el.get("Id") for el in v_rels.findall(f"{REL}Relationship")}
        assert "rId21" not in rel_ids
        assert "rId22" not in rel_ids
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{docx_patch.WP}extent")
        assert wp_ext is not None
        assert wp_ext.get("cx") == "4320000"
        assert wp_ext.get("cy") == "2160000"


def test_clear_caps_keep_lines_and_strip_non_math_rfonts() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        '<w:p><w:pPr><w:pStyle w:val="afff2"/></w:pPr>'
        "<w:r><w:t>Title La2O3</w:t></w:r></w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        "<w:t>Unicode ΔE text</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="F7F7F7"/></w:rPr>'
        "<w:t> and more</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        '<w:sym w:font="Symbol" w:char="F07C"/></w:r>'
        "</w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        "<w:t>Old symbol para</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{docx_patch.W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="afff2"><w:name w:val="Title"/>'
        "<w:rPr><w:caps/></w:rPr></w:style>"
        '<w:style w:type="character" w:styleId="afff3"><w:name w:val="Title Char"/>'
        "<w:rPr><w:caps/></w:rPr></w:style>"
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "clear_direct_shading": True,
                "use_style_inheritance": True,
                "strip_non_math_rfonts": True,
                "style_overrides": {
                    "afff2": {"clear_caps": True, "keep_lines": True, "keep_next": True},
                    "afff3": {"clear_caps": True},
                },
            },
            "edits": [
                {
                    "id": "E-REP-SYM",
                    "op": "replace",
                    "match": {"equals": "Old symbol para"},
                    "markup": "Clean replaced para",
                }
            ],
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    assert v_styles.find(f".//{W}caps") is None
    st_afff3 = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "afff3"
    )
    assert st_afff3.find(f"{W}pPr") is None
    st_afff2 = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "afff2"
    )
    assert st_afff2.find(f"{W}pPr/{W}keepLines") is not None

    v_doc = etree.fromstring(outcome.parts.document_xml)
    paras = v_doc.findall(f"{W}body/{W}p")
    p_iter = iter(paras)
    next(p_iter)
    p_mixed = next(p_iter)
    p_rep = next(p_iter)
    r_iter = iter(p_mixed.findall(f"{W}r"))
    r_unicode = next(r_iter)
    r_cambria = next(r_iter)
    r_sym_el = next(r_iter)
    assert r_unicode.find(f"{W}rPr") is None
    assert r_cambria.find(f"{W}rPr") is None
    assert r_sym_el.find(f"{W}rPr/{W}rFonts").get(f"{W}ascii") == "Symbol"
    assert p_rep.find(f".//{W}rFonts") is None
    assert v_doc.find(f".//{W}shd") is None


def test_rename_styles_updates_display_name_and_clear_tabs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        '<w:p><w:pPr><w:pStyle w:val="JACOld"/>'
        '<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr>'
        "<w:r><w:t>Eq</w:t><w:tab/><w:t>(1)</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{docx_patch.W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="JACOld">'
        '<w:name w:val="JAC Old"/><w:basedOn w:val="a"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="JACChild">'
        '<w:name w:val="JAC Child"/><w:basedOn w:val="JACOld"/></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "rename_styles": {"JACOld": "CleanStyle"},
                "style_overrides": {
                    "CleanStyle": {"display_name": "Clean Style", "align": "center"}
                },
            },
            "edits": [
                {
                    "id": "E-EQ",
                    "op": "replace_substring",
                    "match": {"startswith": "Eq"},
                    "replacements": [{"old": "(1)", "new": "", "expected_count": 1}],
                    "p_format": {"style": "CleanStyle", "clear_tabs": True},
                }
            ],
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    sids = {st.get(f"{W}styleId") for st in v_styles.findall(f"{W}style")}
    assert "JACOld" not in sids
    assert "CleanStyle" in sids
    clean_st = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "CleanStyle"
    )
    assert clean_st.find(f"{W}name").get(f"{W}val") == "Clean Style"
    child_st = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "JACChild"
    )
    assert child_st.find(f"{W}basedOn").get(f"{W}val") == "CleanStyle"

    v_doc = etree.fromstring(outcome.parts.document_xml)
    p_el = v_doc.find(f"{W}body/{W}p")
    assert p_el is not None
    assert p_el.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "CleanStyle"
    assert p_el.find(f".//{W}tab") is None
    assert p_el.find(f"{W}pPr/{W}tabs") is None


def test_equation_tab_stops_and_markup_tabs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p>"
        f'<w:pPr><w:pStyle w:val="Equation"/></w:pPr>'
        "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        "<w:r><w:tab/><w:tab/><w:t>(5),</w:t></w:r>"
        "</w:p>"
        "<w:p><w:r><w:t>FIR = 8.32 (2)</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{docx_patch.W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Equation">'
        '<w:name w:val="Equation"/></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "style_overrides": {
                    "Equation": {
                        "align": "left",
                        "first_line_dxa": 0,
                        "tab_stops": [
                            {"val": "center", "pos_dxa": 4819},
                            {"val": "right", "pos_dxa": 9638},
                        ],
                    }
                }
            },
            "edits": [
                {
                    "id": "E-EQ5",
                    "op": "format_only",
                    "match": {"equals": "(5),"},
                    "p_format": {"style": "Equation", "clear_direct_ppr": True},
                    "center_tab_equation": True,
                },
                {
                    "id": "E-EQ2",
                    "op": "replace",
                    "match": {"equals": "FIR = 8.32 (2)"},
                    "markup": "\tFIR = 8.32 exp(−898 / <i>T</i>)\t(2)",
                    "p_format": {"style": "Equation", "clear_direct_ppr": True},
                },
            ],
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    eq_st = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "Equation"
    )
    tabs = eq_st.findall(f"{W}pPr/{W}tabs/{W}tab")
    assert len(tabs) == 2
    t_iter = iter(tabs)
    t_center = next(t_iter)
    t_right = next(t_iter)
    assert t_center.get(f"{W}val") == "center" and t_center.get(f"{W}pos") == "4819"
    assert t_right.get(f"{W}val") == "right" and t_right.get(f"{W}pos") == "9638"

    v_doc = etree.fromstring(outcome.parts.document_xml)
    p_iter = iter(v_doc.findall(f"{W}body/{W}p"))
    p_eq5 = next(p_iter)
    p_eq2 = next(p_iter)
    assert len(p_eq5.findall(f".//{W}tab")) == 2
    assert p_eq5.find(f".//{docx_patch.M}oMath") is not None
    assert "".join(t.text or "" for t in p_eq5.findall(f".//{W}t")) == "(5),"
    assert len(p_eq2.findall(f".//{W}tab")) == 2
    assert p_eq2.find(f".//{W}i") is not None


def test_remove_empty_paragraphs_and_keep_tables_together() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{docx_patch.W_NS}" '
        f'xmlns:m="{docx_patch.M_NS}" xmlns:r="{docx_patch.R_NS}">'
        "<w:body>"
        "<w:p/>"
        "<w:p><w:r><w:t>   \t  </w:t></w:r></w:p>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p><w:r><w:t>Caption</w:t></w:r></w:p>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>R2</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = docx_patch.OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = docx_patch.parse_manifest_data(
        {
            "style_normalization": {
                "remove_empty_paragraphs": True,
                "keep_tables_together": True,
            },
            "edits": [],
        }
    )
    outcome = docx_patch.patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.deleted == 2
    assert outcome.after_stats.drawings == 1
    assert outcome.after_stats.paragraphs == outcome.before_stats.paragraphs - 2

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tr_iter = iter(tbl.findall(f"{W}tr"))
    tr0 = next(tr_iter)
    tr1 = next(tr_iter)
    assert tr0.find(f"{W}trPr/{W}cantSplit") is not None
    assert tr1.find(f"{W}trPr/{W}cantSplit") is not None
    assert tr0.find(f".//{W}pPr/{W}keepNext") is not None
    assert tr1.find(f".//{W}pPr/{W}keepNext") is None
