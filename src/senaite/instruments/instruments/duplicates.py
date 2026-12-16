# -*- coding: utf-8 -*-
"""Import instrument replicates into Final Product analyses."""

import json
import traceback
from decimal import Decimal
from decimal import InvalidOperation
from os.path import abspath

import transaction
from zope.interface import implements

from senaite.core.exportimport.instruments import IInstrumentImportInterface
from senaite.core.exportimport.instruments.importer import AnalysisResultsImporter
from senaite.instruments import senaiteMessageFactory as _
from senaite.instruments.u3o8 import get_import_sample_states


REPLICATES = ("ResultA", "ResultB")
FINAL_KEYWORDS = {
    "U3O8": "U3O8_Solids_final_perc",
    "LOI": "LOI_final",
    "SiO2": "SiO2_final",
    "Al": "Al_final",
}


class DuplicateResultsMatching(object):
    def add_replicate(self, parsed, analyses, instrument_keyword, value,
                      sample_id, row_nr):
        try:
            valid = Decimal(value).is_finite()
        except InvalidOperation:
            valid = False
        if not valid:
            self.warn(
                msg="Invalid result '%s' for '%s'" % (value, sample_id),
                numline=row_nr)
            return

        keyword = FINAL_KEYWORDS.get(instrument_keyword, instrument_keyword)
        matches = [analysis for analysis in analyses
                   if self.analysis_keyword(analysis) == keyword
                   and self.replicate in self.interim_keywords(analysis)]
        if len(matches) == 1:
            parsed[keyword] = {self.replicate: value}
            return
        self.warn(
            msg="No unique analysis '%s' with interim '%s' for '%s'" %
                (keyword, self.replicate, sample_id), numline=row_nr)


class XRFDuplicateMatching(DuplicateResultsMatching):
    def get_analyses(self, sample_id):
        sample = self.get_ar(sample_id)
        return sample.getAnalyses() if sample else []

    def add_result(self, parsed, analyses, instrument_keyword, value, row,
                   columns, sample_id, row_nr):
        self.add_replicate(parsed, analyses, instrument_keyword, value,
                           sample_id, row_nr)


class ICPDuplicateMatching(DuplicateResultsMatching):
    def parse_result_row(self, sample_id, row_nr, values):
        # Duplicate imports target sample analyses. The standard ICP parsers
        # also look for worksheet QC groups when the sample ID is unknown.
        return self.parse_ar_row(sample_id, row_nr, values)

    def add_result(self, parsed, analyses, instrument_keyword, value,
                   sample_id, row_nr):
        self.add_replicate(parsed, analyses, instrument_keyword, value,
                           sample_id, row_nr)


class DuplicateResultsImporter(AnalysisResultsImporter):
    def process_analysis(self, sid, analysis, values):
        replicate = self.parser.replicate
        interims = self.get_interim_fields(analysis)
        fields = {field["keyword"]: field for field in interims if field}
        label = "{} / {}".format(sid, analysis.getKeyword())
        if (not analysis.getCalculationFormula()
                or not all(key in fields for key in REPLICATES)):
            self.warn(_("{} requires an averaging calculation and both "
                        "replicate fields").format(label))
            return False

        field = fields[replicate]
        if field.get("value") not in (None, "") and not self.override_non_empty:
            self.warn(_("{} already has a value for {}").format(label, replicate))
            return False

        updated = dict(field, value=values[replicate])
        fields[replicate] = updated
        analysis.setInterimFields(
            [updated if item is field else item for item in interims])
        self.log("{} {} imported as {}".format(label, replicate,
                                               updated["value"]))
        complete = all(fields[key].get("value") not in (None, "")
                       for key in REPLICATES)
        if complete and analysis.calculateResult(override=True):
            self.save_submit_analysis(analysis)
        analysis.reindexObject()
        return True


class DuplicateImportInterface(object):
    implements(IInstrumentImportInterface)
    __file__ = abspath(__file__)  # noqa

    def __init__(self, context):
        self.context = context

    @classmethod
    def Import(cls, context, request):
        form = request.form
        response = dict(errors=[], log=[], warns=[])
        infile = form.get("instrument_results_file")
        replicate = form.get("replicate")
        if not hasattr(infile, "filename"):
            response["errors"].append(_("No file selected"))
        if replicate not in REPLICATES:
            response["errors"].append(_("Select Result A or Result B"))
        if response["errors"]:
            return json.dumps(response)

        parser = cls.get_parser(infile, form)
        parser.replicate = replicate
        states = get_import_sample_states(form.get("artoapply"))
        results_importer = DuplicateResultsImporter(
            parser=parser, context=context, allowed_sample_states=states,
            override=[form.get("results_override") == "override", False],
            instrument_uid=form.get("instrument"))
        savepoint = transaction.savepoint()
        try:
            results_importer.process()
        except Exception:
            savepoint.rollback()
            response["errors"].append(traceback.format_exc())
        else:
            response.update(errors=results_importer.errors,
                            log=results_importer.logs,
                            warns=results_importer.warns)
        return json.dumps(response)
