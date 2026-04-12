"""Tests for autodoc.units.converter module."""
import pytest
from autodoc.units.converter import (
    cm_to_pt, pt_to_cm, cm_to_emu, pt_to_emu,
    emu_to_cm, emu_to_pt, pt_to_twips, twips_to_pt,
    inches_to_cm, cm_to_inches, eighths_pt,
)


class TestCmToPt:
    def test_one_inch_in_cm(self):
        # 2.54 cm = 1 inch = 72 pt
        assert cm_to_pt(2.54) == pytest.approx(72.0, rel=1e-6)

    def test_zero(self):
        assert cm_to_pt(0) == 0.0


class TestCmToEmu:
    def test_one_cm(self):
        assert cm_to_emu(1) == 360000

    def test_zero(self):
        assert cm_to_emu(0) == 0


class TestPtToTwips:
    def test_one_pt(self):
        assert pt_to_twips(1) == 20

    def test_half_pt(self):
        assert pt_to_twips(0.5) == 10


class TestEighthsPt:
    def test_one_pt(self):
        assert eighths_pt(1) == 8

    def test_half_pt(self):
        assert eighths_pt(0.5) == 4


class TestRoundTrip:
    def test_cm_pt_roundtrip(self):
        original = 5.0
        result = pt_to_cm(cm_to_pt(original))
        assert result == pytest.approx(original, rel=1e-6)

    def test_emu_cm_roundtrip(self):
        original = 3.5
        result = emu_to_cm(cm_to_emu(original))
        assert result == pytest.approx(original, rel=1e-3)

    def test_twips_pt_roundtrip(self):
        original = 12.0
        result = twips_to_pt(pt_to_twips(original))
        assert result == pytest.approx(original, rel=1e-6)


class TestInchConversions:
    def test_inches_to_cm(self):
        assert inches_to_cm(1.0) == pytest.approx(2.54, rel=1e-6)

    def test_cm_to_inches(self):
        assert cm_to_inches(2.54) == pytest.approx(1.0, rel=1e-6)


class TestPtToEmu:
    def test_one_pt(self):
        assert pt_to_emu(1) == 12700
