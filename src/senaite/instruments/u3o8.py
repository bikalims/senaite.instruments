# -*- coding: utf-8 -*-
"""Resolve generic U3O8 results against the analyses on each sample."""

import json

from bika.lims import api
from bika.lims.catalog import SETUP_CATALOG
from Products.Five.browser import BrowserView
from senaite.core.catalog import ANALYSIS_CATALOG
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


def is_used_on_importable_sample(service):
    service_uid = api.get_uid(service)
    sample_states = get_import_sample_states()
    query = dict(portal_type="Analysis", getServiceUID=service_uid,
                 review_state=ALLOWED_ANALYSIS_STATES)
    for brain in api.search(query, ANALYSIS_CATALOG):
        analysis = resolve_catalog_entry(brain)
        if (analysis is None or api.get_portal_type(analysis) != "Analysis"
                or analysis.getServiceUID() != service_uid
                or api.get_review_status(analysis) not in ALLOWED_ANALYSIS_STATES):
            continue
        if is_importable_sample(api.get_parent(analysis), sample_states):
            return True
    return False


def get_options(instrument_uid):
    """List U3O8 services available for import with the selected instrument."""
    if not instrument_uid:
        return []
    options = []
    query = dict(portal_type="AnalysisService", is_active=True)
    for brain in api.search(query, SETUP_CATALOG):
        if "U3O8" not in brain.getKeyword.upper():
            continue
        service = resolve_catalog_entry(brain)
        if (service is None or api.get_portal_type(service) != "AnalysisService"
                or not api.is_active(service)):
            continue
        keyword = service.getKeyword()
        if "U3O8" not in keyword.upper():
            continue
        default_instrument = service.getRawInstrument()
        instruments = service.getRawInstruments() or ()
        if ((default_instrument or instruments)
                and instrument_uid != default_instrument
                and instrument_uid not in instruments):
            continue
        if is_used_on_importable_sample(service):
            options.append(dict(value=keyword, title=api.get_title(service)))
    return sorted(options, key=lambda option: option["title"].lower())


class U3O8Matching(object):
    u3o8_keyword = None
    ambiguous_u3o8 = False
    u3o8_sample_states = None
    u3o8_analysis_states = None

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
        parsed = super(U3O8ResultsImporter, self).parse_results()
        if self.parser.ambiguous_u3o8 and not self.parser.u3o8_keyword:
            if get_options(self.instrument_uid):
                self.errors.append("Select a U3O8 analysis before importing.")
                return {}
        return parsed


def prepare_import(request, parser, errors):
    keyword = request.form.get("u3o8_keyword")
    if keyword:
        options = get_options(request.form.get("instrument"))
        if keyword not in [option["value"] for option in options]:
            errors.append("Invalid U3O8 analysis for the selected instrument.")
        else:
            parser.u3o8_keyword = keyword
    return not errors


class U3O8Options(BrowserView):
    """Return the available choices for the selected instrument."""

    def __call__(self):
        form = self.request.form
        instrument_uid = form.get("instrument")
        interface = form.get("exim")
        instrument = api.get_object_by_uid(instrument_uid, None)
        if (instrument is None
                or api.get_portal_type(instrument) != "Instrument"
                or interface not in (instrument.getImportDataInterface() or ())):
            raise BadRequest("Invalid instrument or import interface")
        importer = getExim(interface)
        if not hasattr(importer, "u3o8_parser"):
            raise BadRequest("Unsupported import interface")
        self.request.response.setHeader("Content-Type", "application/json")
        self.request.response.setHeader("Cache-Control", "no-store")
        return json.dumps(get_options(instrument_uid))
