# -*- coding: utf-8 -*-
"""Manual duplicate-results interface for PG DV5000 ICP."""

from senaite.instruments.instruments.duplicates import DuplicateImportInterface
from senaite.instruments.instruments.duplicates import ICPDuplicateMatching
from senaite.instruments.instruments.pg.dv5000icp.dv5000 import DV5000ICPParser


class DV5000DuplicatesParser(ICPDuplicateMatching, DV5000ICPParser):
    pass


class importer(DuplicateImportInterface):
    title = "PG DV5000 ICP Duplicates"

    @staticmethod
    def get_parser(infile, form):
        worksheet = form.get("worksheet", "Result")
        return DV5000DuplicatesParser(infile, worksheet=worksheet)
