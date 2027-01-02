"""Runs the first example in the repository README, exactly as printed there.

The README says what that example does to a real contract. This holds it to those numbers.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

from docx_scalpel import docx_diff_reject_revisions, open_session


@pytest.fixture(scope="module")
def readme(test_files_dir: Path) -> str:
    # test_files_dir skips outside a repository clone, such as in an unpacked sdist.
    return (test_files_dir.parent / "README.md").read_text(encoding="utf-8")


@pytest.fixture(scope="module")
def charter(test_files_dir: Path) -> bytes:
    return (test_files_dir / "NVCA-Model-COI.docx").read_bytes()


@pytest.fixture(scope="module")
def redline(readme: str, charter: bytes, tmp_path_factory: pytest.TempPathFactory) -> Path:
    """The file the README's first Python block writes when contract.docx is the NVCA charter."""
    example = re.search(r"```python\n(.*?)```", readme, re.S)
    assert example, "the README has no Python example"
    folder = tmp_path_factory.mktemp("readme")
    (folder / "contract.docx").write_bytes(charter)
    with pytest.MonkeyPatch.context() as patch:
        patch.chdir(folder)
        exec(compile(example[1], "README.md", "exec"), {})
    return folder / "redline.docx"


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as package:
        return {name: package.read(name) for name in package.namelist()}


def test_it_writes_one_deletion_one_insertion_and_one_comment(redline: Path) -> None:
    parts = _parts(redline)
    body = parts["word/document.xml"].decode("utf-8")

    def tracked(tag: str, text: str) -> list[tuple[str, str]]:
        found = re.findall(rf"<w:{tag} [^>]*w:author=\"([^\"]*)\".*?</w:{tag}>", body, re.S)
        words = re.findall(rf"<w:{tag} .*?<w:{text}[^>]*>([^<]*)</w:{text}>.*?</w:{tag}>", body, re.S)
        return list(zip(found, words, strict=True))

    assert tracked("del", "delText") == [("Contract agent", "State of Delaware")]
    assert tracked("ins", "t") == [("Contract agent", "State of Nevada")]
    assert parts["word/comments.xml"].count(b"<w:comment ") == 1


def test_the_rest_of_the_file_is_untouched_as_the_readme_counts_it(readme: str, redline: Path) -> None:
    before, after = _parts(redline.with_name("contract.docx")), _parts(redline)
    same = [name for name in before if after.get(name) == before[name]]
    # "the document body, the setting that turns tracking on, and the two that register the comment"
    assert before.keys() - set(same) == {
        "word/document.xml", "word/settings.xml", "[Content_Types].xml", "word/_rels/document.xml.rels"}

    claim = re.search(r"Of the (\d+) files inside the `\.docx`, (\d+) come back\s+byte for byte", readme)
    assert claim, "the README no longer states how much of the file is untouched"
    assert (len(before), len(same)) == (int(claim[1]), int(claim[2]))


def test_rejecting_the_edit_gives_back_the_original_text(charter: bytes, redline: Path) -> None:
    with open_session(charter) as original, \
            open_session(docx_diff_reject_revisions(redline.read_bytes())) as rejected:
        clause = original.find_by_text("registered office")
        restored = rejected.find_by_text("registered office")
        assert clause and restored
        assert restored.text_preview == clause.text_preview
        assert rejected.find_by_text("State of Nevada") is None
