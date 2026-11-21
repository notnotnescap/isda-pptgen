from pptx import Presentation

from isda_pptgen.builder import insert_scripture_slide


def _scripture_text(pres):
    slide = pres.slides[-1]
    for shape in slide.shapes:
        if shape.name == "scripture":
            return shape.text_frame.text
    raise AssertionError("no 'scripture' shape found in duplicated slide")


def test_insert_scripture_slide_single_verse_omits_number():
    pres = Presentation("assets/template.pptx")
    insert_scripture_slide(pres, "John 3:16", (("16", "For God so loved the world."),))
    assert _scripture_text(pres) == "For God so loved the world."


def test_insert_scripture_slide_multiple_verses_include_numbers():
    pres = Presentation("assets/template.pptx")
    insert_scripture_slide(
        pres,
        "Psalm 23",
        (("1", "The LORD is my shepherd."), ("2", "He maketh me to lie down.")),
    )
    assert _scripture_text(pres) == (
        "1 The LORD is my shepherd. 2 He maketh me to lie down."
    )
