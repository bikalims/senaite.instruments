# -*- coding: utf-8 -*-
"""Resolve generic U3O8 results against the analyses on each sample."""

import json

from bika.lims import api
from Products.Five.browser import BrowserView
from senaite.core.exportimport.instruments import getExim
from senaite.core.exportimport.instruments.importer import ALLOWED_ANALYSIS_STATES
from senaite.core.exportimport.instruments.importer import ALLOWED_SAMPLE_STATES
from senaite.core.exportimport.instruments.importer import AnalysisResultsImporter
from zExceptions import BadRequest
from zExceptions import NotFound


def get_import_sample_states(selection=None):
    """Return the states supported by the four manual import interfaces."""
    if selection == "received":
        return ["sample_received"]
    return list(ALLOWED_SAMPLE_STATES) + ["attachment_due"]


def resolve_catalog_entry(brain):
    """Resolve the live object, ignoring entries for removed objects."""
    try:
        return api.get_object(brain)
    except (AttributeError, KeyError, NotFound):
        return None


def is_importable_sample(sample, allowed_states):
    return (api.get_portal_type(sample) == "AnalysisRequest"
            and api.get_review_status(sample) in allowed_states
            and not sample.getDatePublished())


def instrument_is_configured(service, instrument_uid):
    return (instrument_uid == service.getRawInstrument()
            or instrument_uid in (service.getRawInstruments() or ()))


def get_options(parser, instrument_uid, sample_states, analysis_states):
    """List distinct eligible services on samples named in the upload."""
    if not instrument_uid:
        return []
    options = {}
    for sample_id in sorted(parser.u3o8_sample_ids):
        sample = parser.get_ar(sample_id)
        if sample is None or not is_importable_sample(sample, sample_states):
            continue
        for analysis in sample.getAnalyses(review_state=analysis_states):
            keyword = parser.analysis_keyword(analysis)
            if keyword in options or "U3O8" not in keyword.upper():
                continue
            analysis = resolve_catalog_entry(analysis)
            if (analysis is None
                    or api.get_review_status(analysis) not in analysis_states):
                continue
            service = analysis.getAnalysisService()
            if (service is not None and api.is_active(service)
                    and instrument_is_configured(service, instrument_uid)):
                options[keyword] = dict(value=keyword,
                                        title=api.get_title(service))
    return sorted(options.values(),
                  key=lambda option: (option["title"].lower(), option["value"]))


class U3O8Matching(object):
    u3o8_keyword = None
    ambiguous_u3o8 = False
    u3o8_sample_states = None
    u3o8_analysis_states = None
    u3o8_sample_ids = None
    u3o8_preview = False
    u3o8_instrument_uid = None

    def record_u3o8_sample(self, sample_id):
        if self.u3o8_sample_ids is not None:
            self.u3o8_sample_ids.add(sample_id)
        return self.u3o8_preview

    def match_u3o8(self, analyses, sample_id, row_nr):
        matches = [analysis for analysis in analyses
                   if "U3O8" in self.analysis_keyword(analysis).upper()]
        if matches and self.u3o8_sample_states is not None:
            matches = [analysis for analysis in matches
                       if self.is_u3o8_match_importable(analysis)]
            if not matches:
                self.warn(
                    msg="No U3O8 analysis can receive results for '${sample_id}'",
                    mapping={"sample_id": sample_id}, numline=row_nr)
                return None
        if self.u3o8_instrument_uid and matches:
            eligible = []
            unrestricted = []
            for analysis in matches:
                if api.get_portal_type(analysis) != "Analysis":
                    unrestricted.append(analysis)
                    continue
                obj = resolve_catalog_entry(analysis)
                service = obj.getAnalysisService() if obj is not None else None
                if service is None or not api.is_active(service):
                    continue
                if instrument_is_configured(service, self.u3o8_instrument_uid):
                    eligible.append(analysis)
                elif not (service.getRawInstrument()
                          or service.getRawInstruments()):
                    unrestricted.append(analysis)
            matches = eligible or unrestricted
            if not matches:
                self.warn(
                    msg=("No U3O8 analysis matches the instrument for "
                         "'${sample_id}'"),
                    mapping={"sample_id": sample_id}, numline=row_nr)
                return None
        if len(matches) <= 1:
            return matches

        self.ambiguous_u3o8 = True
        selected = [analysis for analysis in matches
                    if self.analysis_keyword(analysis) == self.u3o8_keyword]
        if len(selected) == 1:
            return selected

        if self.u3o8_keyword:
            self.warn(
                msg="Selected U3O8 analysis '${keyword}' does not uniquely "
                    "match sample or QC ID '${sample_id}'",
                mapping={"keyword": self.u3o8_keyword, "sample_id": sample_id},
                numline=row_nr)
        else:
            self.warn(
                msg="Duplicate U3O8 Analyses found, please capture manually",
                numline=row_nr)
        return None

    def is_u3o8_match_importable(self, analysis):
        if api.get_portal_type(analysis) != "Analysis":
            return True
        if api.get_review_status(analysis) not in self.u3o8_analysis_states:
            return False
        analysis = resolve_catalog_entry(analysis)
        if analysis is None:
            return False
        return (api.get_review_status(analysis) in self.u3o8_analysis_states
                and is_importable_sample(api.get_parent(analysis),
                                         self.u3o8_sample_states))


class U3O8ResultsImporter(AnalysisResultsImporter):
    """Require a choice when the upload has ambiguity and eligible services."""

    def parse_results(self):
        self.parser.u3o8_sample_states = self.allowed_sample_states
        self.parser.u3o8_analysis_states = self.allowed_analysis_states
        self.parser.u3o8_instrument_uid = self.instrument_uid
        self.parser.u3o8_sample_ids = set()
        parsed = super(U3O8ResultsImporter, self).parse_results()
        keyword = self.parser.u3o8_keyword
        if not self.errors and (keyword or self.parser.ambiguous_u3o8):
            options = get_options(self.parser, self.instrument_uid,
                                  self.allowed_sample_states,
                                  self.allowed_analysis_states)
            if keyword and not any(option["value"] == keyword
                                   for option in options):
                self.errors.append(
                    "Invalid U3O8 analysis for this file and instrument.")
                return {}
            elif not keyword and options:
                self.errors.append("Select a U3O8 analysis before importing.")
                return {}
        return parsed


class U3O8Options(BrowserView):
    """Preview the available choices for an uploaded results file."""

    def __call__(self):
        form = self.request.form
        instrument_uid = form.get("instrument")
        interface = form.get("exim")
        instrument = (api.get_object_by_uid(instrument_uid, None)
                      if instrument_uid else None)
        if (instrument is None
                or api.get_portal_type(instrument) != "Instrument"
                or interface not in (instrument.getImportDataInterface() or ())):
            raise BadRequest("Invalid instrument or import interface")
        importer = getExim(interface)
        if not hasattr(importer, "u3o8_parser"):
            raise BadRequest("Unsupported import interface")
        self.request.response.setHeader("Content-Type", "application/json")
        self.request.response.setHeader("Cache-Control", "no-store")
        if not hasattr(form.get("instrument_results_file"), "filename"):
            return json.dumps([])

        parser = importer.u3o8_parser(self.request)
        parser.u3o8_preview = True
        parser.u3o8_sample_ids = set()
        if parser.parse() != 1:
            raise BadRequest("Unable to read sample IDs from the results file")
        sample_states = get_import_sample_states(form.get("artoapply"))
        return json.dumps(get_options(parser, instrument_uid, sample_states,
                                      ALLOWED_ANALYSIS_STATES))
