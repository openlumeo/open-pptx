"""Lumeo Office for PowerPoint (lumeo-pptx): let agents edit existing .pptx files safely.

    import lumeo_pptx
    doc = lumeo_pptx.open("deck.pptx")
    doc.outline(budget=2000)
    receipt = doc.commit(ops, expect=doc.revision)
    assert doc.verify()["passed"]
    doc.save()

Every failure raises :class:`Refusal` with ``kind``, ``where_``, ``why``,
``retryable`` and ``options``. ``FORMATS`` lists the formats this build edits.
"""

from ._native import FORMATS, Document, __version__, create, open
from ._refusal import Refusal

FORMATS = tuple(FORMATS)

__all__ = ["Document", "FORMATS", "Refusal", "create", "open", "__version__"]
