# -*- coding: utf-8 -*-
"""Manual duplicate-results interface for Rigaku XRF."""

from senaite.instruments.instruments.duplicates import DuplicateImportInterface
from senaite.instruments.instruments.duplicates import XRFDuplicateMatching
from senaite.instruments.instruments.xrf.rigaku.rigaku import RigakuXRFParser


class RigakuXRFDuplicatesParser(XRFDuplicateMatching, RigakuXRFParser):
    pass


class importer(DuplicateImportInterface):
    title = "Rigaku XRF Duplicates"

    @staticmethod
    def get_parser(infile, form):
        return RigakuXRFDuplicatesParser(infile)
