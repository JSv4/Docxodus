"""Which paragraph a split keeps content that takes no room in the offsets in (issue #1958).

Tracked deleted text takes no room in a paragraph's offsets, so the offset just after
``Keep this`` names both sides of a deleted `` tail``. ``deleted_text_side`` picks one;
omitted, the split moves the deletion into the new paragraph, as before.
"""

from __future__ import annotations

from docx_scalpel import DeletedTextSide, DocxSession, TrackedChangeMode, open_session


def _paragraph(session: DocxSession) -> str:
    for anchor in session.project().anchor_index.values():
        if anchor.scope == "body" and anchor.kind in ("p", "h", "li"):
            return anchor.id
    raise AssertionError("fixture has no body paragraph anchors")


def _keep_this_with_deleted_tail(session: DocxSession) -> str:
    anchor = _paragraph(session)
    assert session.replace_text(anchor, "Keep this tail").success
    anchor = _paragraph(session)
    session.set_tracked_changes(TrackedChangeMode.RENDER_INLINE)
    assert session.replace_text_at_span(anchor, 9, 5, "").success
    return _paragraph(session)


def test_default_split_moves_the_deletion_into_the_new_paragraph(tour_plan_bytes: bytes) -> None:
    with open_session(tour_plan_bytes) as session:
        anchor = _keep_this_with_deleted_tail(session)
        assert session.split_paragraph(anchor, 9).success
        assert "<w:del " not in session.raw.get_xml(anchor)


def test_after_keeps_the_deletion_in_the_first_paragraph(tour_plan_bytes: bytes) -> None:
    with open_session(tour_plan_bytes) as session:
        anchor = _keep_this_with_deleted_tail(session)
        assert session.split_paragraph(anchor, 9, deleted_text_side=DeletedTextSide.AFTER).success
        assert "<w:del " in session.raw.get_xml(anchor)
