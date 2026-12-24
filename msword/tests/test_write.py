"""Tests for msword.write and msword.figures (no network; graphviz optional)."""

import shutil
import subprocess
import sys
from dataclasses import replace

import pytest
from docx import Document

from msword import FilingFormat, FilingFormatError, INPI_2019, write_docx

JOINING = replace(INPI_2019, join_wrapped_lines=True)

MD = """Front matter that is not part of the filing.

Description

# Technique antérieure et problème technique

Some **bold** and *slanted* text with `code`.

- first item

| a | b |
|---|---|
| 1 | 2 |

# Plain heading

Titre :

A title

Revendications

1. A claim.

Abrégé

An abstract.
"""


def _texts(path):
    return [p.text for p in Document(str(path)).paragraphs]


def _fig(path, color="red", mode="RGB"):
    from PIL import Image

    Image.new(mode, (40, 20), color).save(path)
    return path


def test_tags_sections_tables_and_clean_properties(tmp_path):
    out = tmp_path / "f.docx"
    report = write_docx(MD, out)
    assert (report.path, report.tables, report.figures) == (out, 1, 0)
    texts = _texts(out)
    assert "Front matter" not in " ".join(texts)  # before the first tag: dropped
    tags = [t for t in texts if t in INPI_2019.tags]
    assert tags == list(INPI_2019.tags)  # each alone on its line, in order
    assert "Technique antérieure" in texts  # section heading mapped to the office's tag
    assert "Plain heading" in texts
    assert "Some bold and slanted text with code." in texts
    assert "– first item" in texts and "[Table 1]" in texts
    doc = Document(str(out))
    assert [c.text for c in doc.tables[0].rows[1].cells] == ["1", "2"]
    heading = next(p for p in doc.paragraphs if p.text == "Plain heading")
    assert heading.runs[0].bold
    props = doc.core_properties
    assert props.author == "" and props.last_modified_by == "" and props.comments == ""


def test_markdown_can_be_read_from_a_path(tmp_path):
    src = tmp_path / "d.md"
    src.write_text(MD, encoding="utf-8")
    assert write_docx(src, tmp_path / "f.docx").tables == 1


@pytest.mark.parametrize(
    "md, fragment",
    [
        (MD.replace("Titre :", "Title"), "is missing"),
        (MD.replace("Description\n", "Descriptions\n", 1), "is missing"),
        (
            "Description\nAbrégé\nTitre :\nRevendications\n",
            "out of order",
        ),
    ],
)
def test_bad_tags_fail_before_writing(tmp_path, md, fragment):
    out = tmp_path / "f.docx"
    with pytest.raises(FilingFormatError, match=fragment):
        write_docx(md, out)
    assert not out.exists()


def test_figures_follow_their_tags_in_number_order(tmp_path):
    figs = tmp_path / "figs"
    figs.mkdir()
    _fig(figs / "fig10.png")
    _fig(figs / "fig2.png")
    out = tmp_path / "f.docx"
    report = write_docx(MD, out, figures=figs)
    assert report.figures == 2
    texts = _texts(out)
    assert [t for t in texts if t.startswith("[Fig")] == ["[Fig 2]", "[Fig 10]"]
    assert len(Document(str(out)).inline_shapes) == 2
    explicit = write_docx(MD, tmp_path / "g.docx", figures=[figs / "fig10.png"])
    assert explicit.figures == 1


def test_figure_without_a_number_is_an_error(tmp_path):
    p = _fig(tmp_path / "figure.png")
    with pytest.raises(FilingFormatError, match="no number"):
        write_docx(MD, tmp_path / "f.docx", figures=[p])


def test_another_office_is_one_more_value(tmp_path):
    fmt = FilingFormat(
        tags=("Abstract", "Claims"), section_tags={}, figure_tag="(Figure {n})",
        font="Times New Roman",
    )
    out = tmp_path / "f.docx"
    write_docx("Abstract\n\nx\n\nClaims\n\n1. y", out, filing_format=fmt)
    assert _texts(out)[:1] == ["Abstract"]
    assert replace(INPI_2019, size_pt=12).size_pt == 12


def test_flatten_makes_opaque_one_bit_png(tmp_path):
    from PIL import Image

    from msword.figures import flatten

    p = _fig(tmp_path / "fig1.png", color=(200, 30, 30, 0), mode="RGBA")  # transparent
    flatten(p)
    im = Image.open(p)
    assert im.mode == "1" and im.format == "PNG"
    assert im.convert("L").getextrema() == (255, 255)  # transparent -> opaque white


def test_dot_needs_graphviz_and_then_works(tmp_path, monkeypatch):
    from msword import figures

    monkeypatch.setattr(figures.shutil, "which", lambda name: None)
    with pytest.raises(RuntimeError, match="graphviz"):
        figures.dot("a -> b", tmp_path / "x.png")
    monkeypatch.undo()
    if not shutil.which("dot"):
        pytest.skip("graphviz not installed")
    out = figures.dot("a -> b", tmp_path / "x.png")
    from PIL import Image

    assert Image.open(out).mode == "1"


def test_str_path_nfd_nbsp_fences_and_figure_errors(tmp_path):
    import unicodedata

    src = tmp_path / "d.md"
    src.write_text(unicodedata.normalize("NFD", MD).replace("Titre :", "Titre\u00a0:"), encoding="utf-8")
    assert write_docx(str(src), tmp_path / "f.docx").tables == 1  # a str path, NFD, no-break space
    with pytest.raises(FilingFormatError, match="fences"):
        write_docx(MD.replace("An abstract.", "```\ncode\n```"), tmp_path / "g.docx")
    with pytest.raises(FilingFormatError, match="no such folder"):
        write_docx(MD, tmp_path / "g.docx", figures=tmp_path / "nope")
    a, b = _fig(tmp_path / "fig1.png"), _fig(tmp_path / "fig1b.png")
    with pytest.raises(FilingFormatError, match="duplicate"):
        write_docx(MD, tmp_path / "g.docx", figures=[a, b])
    assert not (tmp_path / "g.docx").exists()


def test_heading_tag_is_refused_with_a_useful_message(tmp_path):
    with pytest.raises(FilingFormatError, match="not a heading"):
        write_docx(MD.replace("\nRevendications\n", "\n# Revendications\n"), tmp_path / "f.docx")


def test_nfd_and_no_break_space_tags_are_written_as_the_office_spells_them(tmp_path):
    import unicodedata

    md = unicodedata.normalize("NFD", MD).replace("Titre :", "Titre :")
    out = tmp_path / "f.docx"
    write_docx(md, out)
    texts = _texts(out)
    assert [t for t in texts if t in INPI_2019.tags] == list(INPI_2019.tags)
    assert "Technique antérieure" in texts  # NFD heading still mapped
    assert all(t == unicodedata.normalize("NFC", t) for t in texts)


def test_a_wrapped_paragraph_stays_one_paragraph(tmp_path):
    md = MD.replace("An abstract.", "An abstract that the author\nwrapped at eighty columns.")
    md = md.replace("- first item", "- first item\n  continued")
    out = tmp_path / "f.docx"
    write_docx(md, out, filing_format=JOINING)
    texts = _texts(out)
    assert "An abstract that the author wrapped at eighty columns." in texts
    assert INPI_2019.bullet + "first item continued" in texts
    assert "Titre :" in texts and "A title" in texts  # a tag never joins the next line
    claims = write_docx(MD.replace("1. A claim.", "1. A claim.\n2. Another claim,\n   wrapped."), tmp_path / "c.docx", filing_format=JOINING)
    assert {"1. A claim.", "2. Another claim, wrapped."} <= set(_texts(claims.path))


def test_a_dash_row_right_under_the_rule_is_kept(tmp_path):
    md = MD.replace("| 1 | 2 |", "| - | - |\n| 1 | 2 |")
    out = tmp_path / "f.docx"
    write_docx(md, out)
    rows = [[c.text for c in r.cells] for r in Document(str(out)).tables[0].rows]
    assert rows == [["a", "b"], ["-", "-"], ["1", "2"]]


def test_table_rows_that_look_like_rules_and_escaped_pipes(tmp_path):
    md = MD.replace("| 1 | 2 |", "| 1 | 2 |\n| - | - |\n|   |   |\n| a \\| b | 2 |")
    out = tmp_path / "f.docx"
    write_docx(md, out)
    table = Document(str(out)).tables[0]
    rows = [[c.text for c in r.cells] for r in table.rows]
    assert rows == [["a", "b"], ["1", "2"], ["-", "-"], ["", ""], ["a | b", "2"]]


def test_a_figure_fits_the_a4_text_area(tmp_path):
    from PIL import Image

    tall = tmp_path / "fig1.png"
    Image.new("RGB", (200, 800), "white").save(tall, dpi=(200, 200))
    out = tmp_path / "f.docx"
    write_docx(MD, out, figures=[tall])
    doc = Document(str(out))
    sec = doc.sections[0]
    assert round(sec.page_width.cm, 1) == 21.0 and round(sec.page_height.cm, 1) == 29.7
    shape = doc.inline_shapes[0]
    text_h = sec.page_height - sec.top_margin - sec.bottom_margin
    assert shape.height <= text_h and shape.width <= sec.page_width - 2 * sec.left_margin
    assert abs(shape.height / shape.width - 4) < 0.01  # proportions kept


def test_a_control_character_is_refused_with_its_line(tmp_path):
    with pytest.raises(FilingFormatError, match="line"):
        write_docx(MD.replace("An abstract.", "An\x0babstract."), tmp_path / "f.docx")
    assert not (tmp_path / "f.docx").exists()


def test_flatten_keeps_16_bit_grey_and_exif_rotation(tmp_path):
    from PIL import Image

    from msword.figures import flatten

    grey = tmp_path / "g.png"
    Image.new("I;16", (10, 10), 20000).save(grey)  # about 30% grey: dark, so black
    flatten(grey)
    assert Image.open(grey).convert("L").getextrema() == (0, 0)
    photo = tmp_path / "p.jpg"
    im = Image.new("RGB", (100, 50), "white")
    exif = im.getexif()
    exif[0x0112] = 6  # rotate 90° on display
    im.save(photo, exif=exif)
    flatten(photo)
    assert Image.open(photo).size == (50, 100)


@pytest.mark.parametrize(
    "block, expected",
    [
        ("1. Procédé comprenant :\na) une première étape ;\nb) une seconde étape.",
        ["1. Procédé comprenant :", "a) une première étape ;", "b) une seconde étape."]),
        ("[Fig 1] représente A.\n[Fig 2] représente B.", ["[Fig 1] représente A.", "[Fig 2] représente B."]),
        ("[0001] Un.\n[0002] Deux.", ["[0001] Un.", "[0002] Deux."]),
        ("Un capteur :\n– un premier ;\n• un second.", ["Un capteur :", "– un premier ;", "• un second."]),
        ("**Exemple 1**\nOn mélange.", ["Exemple 1", "On mélange."]),
        ("Ligne une  \nLigne deux", ["Ligne une", "Ligne deux"]),
        ("Ligne une\\\nLigne deux", ["Ligne une", "Ligne deux"]),
    ],
)
def test_lines_that_start_an_item_stay_their_own_paragraph(tmp_path, block, expected):
    out = tmp_path / "f.docx"
    write_docx(MD.replace("An abstract.", block), out, filing_format=JOINING)
    texts = _texts(out)
    i = texts.index("Abrégé")
    assert texts[i + 1 :] == expected


def test_bullets_nested_and_followed_by_an_unindented_line(tmp_path):
    block = "- un élément,\n  continué\n  - un sous-élément\n- un second élément,\ncaractérisé en ce que X."
    out = tmp_path / "f.docx"
    write_docx(MD.replace("An abstract.", block), out, filing_format=JOINING)
    texts = _texts(out)
    b = INPI_2019.bullet
    assert texts[texts.index("Abrégé") + 1 :] == [
        b + "un élément, continué", b + "un sous-élément", b + "un second élément,", "caractérisé en ce que X."
    ]


def test_a_figure_tag_is_kept_with_its_figure(tmp_path):
    out = tmp_path / "f.docx"
    write_docx(MD, out, figures=[_fig(tmp_path / "fig1.png")])
    paras = Document(str(out)).paragraphs
    tag = next(p for p in paras if p.text == "[Fig 1]")
    assert tag.paragraph_format.keep_with_next


def test_flatten_scales_32_bit_grey_like_16_bit(tmp_path):
    from PIL import Image

    from msword.figures import flatten

    p = tmp_path / "g.tiff"
    Image.new("I", (10, 10), 20000).save(p)
    flatten(p)
    assert Image.open(p).convert("L").getextrema() == (0, 0)  # dark grey: black, as for I;16


@pytest.mark.parametrize(
    "block, expected",
    [
        ("1. Procédé comprenant :\n   a) une première étape ;\n   b) une seconde étape.",
         ["1. Procédé comprenant :", "a) une première étape ;", "b) une seconde étape."]),
        ("  1. Une revendication.\n  2. Une autre.", ["1. Une revendication.", "2. Une autre."]),
        ("Des vis, des écrous\netc. qui sont fixés.", ["Des vis, des écrous etc. qui sont fixés."]),
        ("Procédé :\nA) étape un ;\nB) étape deux.", ["Procédé :", "A) étape un ;", "B) étape deux."]),
        ("I. Domaine\nII. Art antérieur", ["I. Domaine", "II. Art antérieur"]),
        ("(1) x = 2 ;\n(2) y = 3.", ["(1) x = 2 ;", "(2) y = 3."]),
        ("1° étape un ;\n2° étape deux.", ["1° étape un ;", "2° étape deux."]),
        ("— un ;\n— deux.", ["— un ;", "— deux."]),
        ("- le procédé décrit\n  ici. Il marche.", [INPI_2019.bullet + "le procédé décrit ici. Il marche."]),
        ('le bras\n(2) est relié au pivot (3).', ['le bras (2) est relié au pivot (3).']),
        ('Un composé de formule\n(I) dans laquelle R est un alkyle.', ['Un composé de formule (I) dans laquelle R est un alkyle.']),
        ("un angle de\n90° par rapport à l'axe.", ["un angle de 90° par rapport à l'axe."]),
        ("Selon l'équation\n(1) on obtient x.", ["Selon l'équation (1) on obtient x."]),
        ('La pièce\n(A) est fixée.', ['La pièce (A) est fixée.']),
        ('Un élément\n— dit primaire — est fixé.', ['Un élément — dit primaire — est fixé.']),
        ('Procédé :\n(1) chauffer\n(2) refroidir', ['Procédé :', '(1) chauffer', '(2) refroidir']),
        ('1° chauffer\n2° refroidir', ['1° chauffer', '2° refroidir']),
        ('— chauffer\n— refroidir', ['— chauffer', '— refroidir']),
        ('Les étapes *suivantes :*\n(1) chauffer ;\n(2) refroidir.', ['Les étapes suivantes :', '(1) chauffer ;', '(2) refroidir.']),
        ('Procédé :\n1°) chauffer ;\n2°) refroidir.', ['Procédé :', '1°) chauffer ;', '2°) refroidir.']),
        ('Comment faire ?\n(1) chauffer', ['Comment faire ?', '(1) chauffer']),
        ('(1) on chauffe le\n90° environ.', ['(1) on chauffe le 90° environ.']),
        ("1° un bras incliné à\n45° par rapport à l'axe ;\n2° un pivot.", ["1° un bras incliné à 45° par rapport à l'axe ;", '2° un pivot.']),
        ('Le procédé comprend\n(1) chauffer\n(2) refroidir', ['Le procédé comprend (1) chauffer', '(2) refroidir']),
        ('Les étapes (suivantes :)\n(1) chauffer', ['Les étapes (suivantes :)', '(1) chauffer']),
        ('(A) un bras de 3 cm\n(B) un pivot de 7 cm', ['(A) un bras de 3 cm', '(B) un pivot de 7 cm']),
        ('Le bras\n(1) est monté sur le châssis\n(4) et entraîné par le moteur\n(2) via la courroie\n(5).', ['Le bras (1) est monté sur le châssis (4) et entraîné par le moteur (2) via la courroie (5).']),
        ('On fait réagir le composé de formule\n(I) avec le réactif\n(5) pour obtenir le composé\n(B) recherché.', ['On fait réagir le composé de formule (I) avec le réactif (5) pour obtenir le composé (B) recherché.']),
        ('le bras est incliné de\n1° puis de\n5° puis de\n2° environ.', ['le bras est incliné de 1° puis de 5° puis de 2° environ.']),
        ('pousse le levier\n(3) contre le ressort ;\n(4), lequel rappelle.', ['pousse le levier (3) contre le ressort ; (4), lequel rappelle.']),
        ('Le procédé comprend\n(1) chauffer le bras à\n45° environ\n(2) refroidir', ['Le procédé comprend (1) chauffer le bras à 45° environ', '(2) refroidir']),
        ('Le dispositif comprend\n— un bras relié au\n(3) socle\n— un pivot', ['Le dispositif comprend — un bras relié au (3) socle', '— un pivot']),
        ("1° un bras incliné à\n45° par rapport à l'horizontale\n2° un pivot", ["1° un bras incliné à 45° par rapport à l'horizontale", '2° un pivot']),
        ('(1) un bras relié au\n(3) socle\n(2) un pivot', ['(1) un bras relié au (3) socle', '(2) un pivot']),
        ('— un bras de 3 cm\n— un pivot', ['— un bras de 3 cm', '— un pivot']),
    ],
)
def test_indented_items_split_and_abbreviations_join(tmp_path, block, expected):
    out = tmp_path / "f.docx"
    write_docx(MD.replace("An abstract.", block), out, filing_format=JOINING)
    texts = _texts(out)
    assert texts[texts.index("Abrégé") + 1 :] == expected


def test_trailing_spaces_on_a_tag_or_heading_are_harmless(tmp_path):
    md = MD.replace("Abrégé\n", "Abrégé  \n").replace("# Plain heading", "# Plain heading  ")
    out = tmp_path / "f.docx"
    write_docx(md, out)
    assert "Abrégé" in _texts(out) and "" not in _texts(out)


def test_by_default_each_line_is_its_own_paragraph(tmp_path):
    block = "Figure 1 : vue en coupe ;\nFigure 2 : vue de dessus.\nUne ligne\nrepliée."
    out = tmp_path / "f.docx"
    write_docx(MD.replace("An abstract.", block), out)
    texts = _texts(out)
    assert texts[texts.index("Abrégé") + 1 :] == [
        "Figure 1 : vue en coupe ;", "Figure 2 : vue de dessus.", "Une ligne", "repliée."
    ]


def test_flatten_reads_a_float_image_in_0_1(tmp_path):
    from PIL import Image

    from msword.figures import flatten

    p = tmp_path / "f.tiff"
    Image.new("F", (10, 10), 0.9).save(p)
    flatten(p)
    assert Image.open(p).convert("L").getextrema() == (255, 255)  # light grey: white


def test_lettered_and_dashed_items_with_numbers_in_their_text_write_in_both_modes(tmp_path):
    for join in (False, True):
        fmt = replace(INPI_2019, join_wrapped_lines=join)
        huge = "1" * 5000
        for md in ("(A) un bras de 3 cm\n(B) un pivot", "— 2 bras\n— un pivot", f"({huge}) a\n({huge}) b"):
            write_docx(MD.replace("An abstract.", md), tmp_path / "f.docx", filing_format=fmt)  # no error


def test_a_figure_folder_is_read_whatever_the_case_and_never_silently_empty(tmp_path):
    from msword.write import _numbered_figures

    with pytest.raises(FilingFormatError, match="fig\\*.png"):
        _numbered_figures(tmp_path, INPI_2019)
    (tmp_path / "Fig2.PNG").write_bytes(b"x")
    (tmp_path / "fig1.png").write_bytes(b"x")
    assert [n for n, _ in _numbered_figures(tmp_path, INPI_2019)] == [1, 2]


def test_the_default_format_cannot_be_changed_and_stays_copyable():
    import copy
    import dataclasses
    import pickle

    with pytest.raises(TypeError, match="replace"):
        INPI_2019.section_tags["a"] = "b"
    assert hash(INPI_2019) == hash(FilingFormat())
    assert pickle.loads(pickle.dumps(INPI_2019)) == copy.deepcopy(INPI_2019) == INPI_2019
    assert dataclasses.asdict(INPI_2019)["section_tags"] == INPI_2019.section_tags
    other = dataclasses.replace(INPI_2019, section_tags={"a": "b"})
    assert other.section_tags == {"a": "b"}


def test_importing_msword_needs_neither_dol_nor_the_tests():
    code = (
        "import sys, msword; "
        "assert not {'dol', 'msword.base', 'msword.tests.util'} & set(sys.modules); "
        "from msword import LocalDocxStore, test_data_dir; assert msword.base"
    )
    subprocess.run([sys.executable, "-c", code], check=True)
