"""Teste pentru citirea secțiunilor și ordinea de cântare.

Rulare:  python -m unittest test_vers2go
"""

import os
import tempfile
import tkinter as tk
import unittest
import zipfile
from xml.dom import minidom

from vers2go import (LABEL_SPACE_IN, Mark, Vers2GoApp, build_plan, compute_font_size, corner_overlaps,
                     generate_presentation, parse_header, slide_layout, toggle_repeat)


def song(*blocks):
    """Versurile din blocuri separate prin câte un rând gol."""
    return "\n\n".join(blocks)


def codes(lyrics, order=""):
    """Codurile slide-urilor (fără titlu), de ex. „S1 R S2 R”."""
    return " ".join(s.code for s in build_plan(lyrics, "", order).slides)


class HeaderTests(unittest.TestCase):
    def test_labels(self):
        self.assertEqual(parse_header("S1"), ("S", 1, ""))
        self.assertEqual(parse_header("Strofa 2"), ("S", 2, ""))
        self.assertEqual(parse_header("strofă 3:"), ("S", 3, ""))
        self.assertEqual(parse_header("R"), ("R", None, ""))
        self.assertEqual(parse_header("Refren 2"), ("R", 2, ""))
        self.assertEqual(parse_header("[Punte]"), ("B", None, ""))
        self.assertEqual(parse_header("Bridge:"), ("B", None, ""))
        self.assertEqual(parse_header("Final"), ("C", None, ""))
        self.assertEqual(parse_header("Pre-refren"), ("P", None, ""))
        self.assertEqual(parse_header("R: Primul vers"), ("R", None, "Primul vers"))

    def test_lyric_lines_are_not_labels(self):
        self.assertIsNone(parse_header("Punte de lumină peste ape"))
        self.assertIsNone(parse_header("Refrenul vieții mele"))
        self.assertIsNone(parse_header("Slavă Ție, Doamne"))

    def test_numbered_verse_only_at_block_start(self):
        self.assertEqual(parse_header("2. Cântăm", at_block_start=True), ("S", 2, "Cântăm"))
        self.assertIsNone(parse_header("2. Cântăm"))


class OrderTests(unittest.TestCase):
    def test_unlabeled_stanzas_like_before(self):
        self.assertEqual(codes(song("unu", "doi", "trei")), "S1 S2 S3")

    def test_old_chorus_marker(self):
        lyrics = song("unu\nunu bis", "R: cor\ncor bis", "doi\ndoi bis")
        self.assertEqual(codes(lyrics), "S1 R S2 R")
        self.assertEqual(build_plan(lyrics).slides[1].text, "cor\ncor bis")

    def test_chorus_after_verses_and_bridge(self):
        lyrics = song("S1\nunu", "R\ncor", "S2\ndoi", "B\npeste ape", "C\namin")
        self.assertEqual(codes(lyrics), "S1 R S2 R B R C")

    def test_written_out_chorus_is_detected(self):
        # refrenul lipit de mai multe ori, fără etichete: nu se dublează
        self.assertEqual(codes(song("unu", "cor", "doi", "cor")), "S1 S2 S3 S2")
        self.assertEqual(codes(song("unu", "R\ncor", "doi", "R")), "S1 R S2 R")

    def test_two_choruses(self):
        lyrics = song("S1\nunu", "R1\ncor unu", "S2\ndoi", "R2\ncor doi", "S3\ntrei")
        # după S2 e scris R2, deci de acolo încolo se cântă R2
        self.assertEqual(codes(lyrics), "S1 R1 S2 R2 S3 R2")

    def test_pre_chorus(self):
        lyrics = song("S1\nunu", "P\nurcăm", "R\ncor", "S2\ndoi")
        self.assertEqual(codes(lyrics), "S1 P R S2 R")

    def test_explicit_order(self):
        lyrics = song("S1\nunu", "R\ncor", "S2\ndoi", "B\npeste ape")
        self.assertEqual(codes(lyrics, "S1 R S2 R B Rx2"), "S1 R S2 R B R R")
        self.assertEqual(codes(lyrics, "Strofa 1, Refren, Punte, R1"), "S1 R B R")

    def test_explicit_order_errors(self):
        plan = build_plan(song("S1\nunu", "R\ncor"), "", "S1 R S4 X S")
        self.assertEqual(len(plan.errors), 3)
        self.assertEqual(" ".join(s.code for s in plan.slides), "S1 R")

    def test_reference_before_definition(self):
        self.assertEqual(codes(song("R", "S1\nunu", "R\ncor")), "R S1 R")

    def test_title_slide(self):
        plan = build_plan("unu", "Titlu")
        self.assertEqual(plan.slides[0].text, "Titlu")
        self.assertEqual(plan.slides[0].label, "")


class PptxTests(unittest.TestCase):
    def test_generated_file_is_well_formed(self):
        lyrics = song("S1\nunu & <doi>", "R\ncor", "S2\ndoi")
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "test.pptx")
            for show_labels in (False, True):
                n = generate_presentation(lyrics, "Titlu", path, "", show_labels)
                self.assertEqual(n, 5)
                with zipfile.ZipFile(path) as zf:
                    for name in zf.namelist():
                        if name.endswith((".xml", ".rels")):
                            minidom.parseString(zf.read(name))
                    slide = zf.read("ppt/slides/slide2.xml").decode()
                    self.assertEqual("Strofa 1" in slide, show_labels)

    def test_amen_only_on_last_slide(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "test.pptx")
            n = generate_presentation(song("S1\nunu", "R\ncor", "S2\ndoi"), "Titlu", path)
            with zipfile.ZipFile(path) as zf:
                found = ["Amin" in zf.read(f"ppt/slides/slide{i}.xml").decode()
                         for i in range(1, n + 1)]
        self.assertEqual(found, [False] * (n - 1) + [True])

    def test_amen_can_be_turned_off(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "test.pptx")
            generate_presentation("unu", "", path, show_amen=False)
            with zipfile.ZipFile(path) as zf:
                self.assertNotIn("Amin", zf.read("ppt/slides/slide1.xml").decode())

    def test_bad_order_raises(self):
        with self.assertRaises(ValueError):
            generate_presentation("unu", "", os.devnull, "S9")


class AmenTests(unittest.TestCase):
    def test_repeated_section_is_marked_once(self):
        slides = build_plan(song("S1\nunu", "R\ncor"), "", "R S1 R").slides
        self.assertEqual([s.amen for s in slides], [False, False, True])

    def test_title_alone_is_not_marked(self):
        self.assertFalse(build_plan("", "Titlu").slides[0].amen)

    def test_short_text_keeps_full_size(self):
        slide = build_plan("unu\ndoi").slides[-1]
        self.assertEqual(slide_layout(slide), (compute_font_size(slide.text), 0.0))

    def test_full_slide_makes_room(self):
        slide = build_plan("\n".join(["Un vers destul de lung pentru slide"] * 8)).slides[-1]
        self.assertTrue(corner_overlaps(slide.text, compute_font_size(slide.text)))
        font_pt, band_in = slide_layout(slide)
        self.assertEqual(band_in, LABEL_SPACE_IN)
        self.assertFalse(corner_overlaps(slide.text, font_pt))

    def test_full_slide_keeps_full_size_when_off(self):
        slide = build_plan("\n".join(["Un vers destul de lung pentru slide"] * 8)).slides[-1]
        self.assertEqual(slide_layout(slide, show_amen=False),
                         (compute_font_size(slide.text), 0.0))


class MarkTests(unittest.TestCase):
    LYRICS = song("S1\nunu", "R\ncor\ncor bis", "S2\ndoi")

    def test_only_the_chosen_occurrence_is_marked(self):
        slides = build_plan(self.LYRICS, "Titlu", "", {("R", 2): Mark("P")}).slides
        self.assertEqual([s.note for s in slides], ["", "", "", "", "P"])

    def test_repeat_whole_slide(self):
        marks = {("R", 1): Mark(repeat=True)}
        slides = build_plan(self.LYRICS, "", "", marks).slides
        self.assertEqual(slides[1].text, "/: cor\ncor bis :/")
        self.assertEqual(slides[3].text, "cor\ncor bis")

    def test_repeat_is_not_doubled(self):
        slides = build_plan("/: unu\ndoi :/", marks={("S1", 1): Mark(repeat=True)}).slides
        self.assertEqual(slides[0].text, "/: unu\ndoi :/")

    def test_toggle_repeat_adds_and_removes(self):
        self.assertEqual(toggle_repeat("unu\ndoi\n"), "/: unu\ndoi :/\n")
        self.assertEqual(toggle_repeat("/: unu\ndoi :/\n"), "unu\ndoi\n")

    def test_toggle_repeat_keeps_labels_and_sections_apart(self):
        before = "S1\nunu\n\nR: cor\ncor bis"
        after = "S1\n/: unu :/\n\nR: /: cor\ncor bis :/"
        self.assertEqual(toggle_repeat(before), after)
        self.assertEqual(toggle_repeat(after), before)
        self.assertEqual(codes(after), "S1 R")

    def test_full_slide_makes_room_for_note(self):
        lyrics = "\n".join(["Un vers destul de lung pentru slide"] * 8)
        slide = build_plan(lyrics, marks={("S1", 1): Mark("FP")}).slides[0]
        self.assertEqual(slide_layout(slide, show_amen=False)[1], LABEL_SPACE_IN)

    def test_note_moves_left_when_amen_is_shown(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "test.pptx")
            for show_amen in (True, False):
                generate_presentation("unu", "", path, show_amen=show_amen,
                                      marks={("S1", 1): Mark("FP")})
                with zipfile.ZipFile(path) as zf:
                    xml = zf.read("ppt/slides/slide1.xml").decode()
                minidom.parseString(xml)
                self.assertIn("<a:t>FP</a:t>", xml)
                self.assertEqual('algn="l"' in xml, show_amen)


class SlideMenuTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"fără ecran: {exc}")
        self.addCleanup(self.root.destroy)
        self.root.withdraw()
        self.app = Vers2GoApp(self.root)

    def choose(self, item):
        """Alege o opțiune din meniul primului slide și întoarce slide-ul."""
        self.app.slide_menu(self.app.plan.slides[0]).invoke(item)
        return self.app.plan.slides[0]

    def test_every_option_and_clearing(self):
        plain = self.app.plan.slides[0].text
        self.assertEqual(self.choose(1).note, "P")
        self.assertEqual(self.choose(0).note, "")
        self.assertEqual(self.choose(2).note, "FP")
        self.assertEqual(self.choose(0).note, "")
        self.assertEqual(self.choose(4).text, f"/: {plain} :/")
        self.assertEqual(self.choose(4).text, plain)


if __name__ == "__main__":
    unittest.main()
