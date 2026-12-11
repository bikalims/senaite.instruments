# -*- coding: utf-8 -*-
"""Manual duplicate-results interface for Malvern Panalytical Axios XRF."""

from senaite.instruments.instruments.duplicates import DuplicateImportInterface
from senaite.instruments.instruments.duplicates import XRFDuplicateMatching
from senaite.instruments.instruments.xrf.axios.axios import AxiosXRFParser


class AxiosXRFDuplicatesParser(XRFDuplicateMatching, AxiosXRFParser):
    pass


class importer(DuplicateImportInterface):
    title = "Malvern Panalytical Axios XRF Duplicates"

    @staticmethod
    def get_parser(infile, form):
        worksheet = form.get("worksheet", 0)
        return AxiosXRFDuplicatesParser(infile, worksheet=worksheet)
