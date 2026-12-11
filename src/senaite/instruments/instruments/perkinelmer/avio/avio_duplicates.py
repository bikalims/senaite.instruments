# -*- coding: utf-8 -*-
"""Manual duplicate-results interface for Avio ICP via Syngistix."""

from senaite.instruments.instruments.duplicates import DuplicateImportInterface
from senaite.instruments.instruments.duplicates import ICPDuplicateMatching
from senaite.instruments.instruments.perkinelmer.avio.avio import AvioParser


class AvioDuplicatesParser(ICPDuplicateMatching, AvioParser):
    def add_result(self, parsed, analyses, instrument_keyword, value,
                   sample_id, row_nr):
        value = self.convert_result(instrument_keyword, value)
        self.add_replicate(parsed, analyses, instrument_keyword, value,
                           sample_id, row_nr)


class importer(DuplicateImportInterface):
    title = "Perkin Elmer Avio ICP via Syngistix Duplicates"

    @staticmethod
    def get_parser(infile, form):
        return AvioDuplicatesParser(infile)
