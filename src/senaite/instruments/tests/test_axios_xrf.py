# -*- coding: utf-8 -*-

import cStringIO
import json
from datetime import datetime
from os.path import abspath
from os.path import dirname
from os.path import join

from plone.app.testing import FunctionalTesting
from plone.app.testing import PloneSandboxLayer
from plone.app.testing import TEST_USER_ID
from plone.app.testing import TEST_USER_NAME
from plone.app.testing import login
from plone.app.testing import setRoles
from zope.publisher.browser import FileUpload
from zope.publisher.browser import TestRequest

from bika.lims import api
from bika.lims.utils import changeWorkflowState
from senaite.core.browser.form.adapters.data_import import EditForm
from senaite.core.exportimport.instruments import getExim
from senaite.core.tests.layers import BASE_LAYER_FIXTURE
from senaite.core.workflow import ANALYSIS_WORKFLOW
from senaite.core.workflow import SAMPLE_WORKFLOW
from senaite.instruments.instruments.xrf.axios.axios import AxiosXRFParser
from senaite.instruments.instruments.xrf.axios.axios import importer
from senaite.instruments.tests import TestFile
from senaite.instruments.tests.base import BaseTestCase
from senaite.instruments.u3o8 import U3O8Options


TITLE = "Malvern Panalytical Axios XRF"
IFACE = "senaite.instruments.instruments.xrf.axios.axios.importer"
DUPLICATES_IFACE = (
    "senaite.instruments.instruments.xrf.axios.axios_duplicates.importer")
FILE = join(abspath(dirname(__file__)), "files", "instruments", "xrf",
            "axios", "axios.xlsx")


class AxiosImportLayer(PloneSandboxLayer):
    defaultBases = (BASE_LAYER_FIXTURE,)

    def setUpZope(self, app, configurationContext):
        import senaite.instruments
        self.loadZCML(package=senaite.instruments)


class TestAxiosXRF(BaseTestCase):
    layer = FunctionalTesting(
        bases=(AxiosImportLayer(),), name="AxiosImport:Functional")

    def setUp(self):
        super(TestAxiosXRF, self).setUp()
        setRoles(self.portal, TEST_USER_ID, ["Member", "LabManager"])
        login(self.portal, TEST_USER_NAME)
        self.client = self.add_client(title="Happy Hills", ClientID="HH")
        # BaseTestCase.add_contact uses the legacy edit API, which does not
        # accept the Dexterity Contact's Surname field.
        self.contact = api.create(
            self.client, "Contact", Firstname="Rita", Surname="Mohale")
        self.category = self.add_analysiscategory(title="XRF")
        self.sampletype = self.add_sampletype(title="Rock")
        self.instrument = self.add_instrument(
            title=TITLE,
            InstrumentType=self.add_instrumenttype(title="Axios XRF"),
            Manufacturer=self.add_manufacturer(title="Malvern Panalytical"),
            Supplier=self.add_supplier(title="Instruments Inc"),
            ImportDataInterface=[IFACE])

    def test_results_start_after_result_type(self):
        header = ["Seq.", "Sample name (1)", "Meas. user", "Meas. date/time",
                  "Initial", "Final", "Loss On", "Sum", "Result type",
                  "L.O.I.", "U3O8*", "SiO2*"]
        upload = FileUpload(TestFile(cStringIO.StringIO(""), "results.csv"))
        parser = AxiosXRFParser(upload)
        _, columns, results = parser.find_header([header])
        self.assertEqual(columns["sum"], 7)
        self.assertEqual(results, [(9, "LOI"), (10, "U3O8"), (11, "SiO2")])

    def test_result_header_matches_analysis_keyword(self):
        service = self.add_analysisservice(
            title="Uranium", Keyword="U3O8", PointOfCapture="lab",
            Category=self.category,
            InterimFields=[
                dict(keyword="SumOfConc", title="Sum of concentration",
                     hidden=False),
            ])
        ar = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID()])
        ar.setId("AMIS0087")
        api.do_transition_for(ar, "receive")

        data = open(FILE, "rb").read()
        upload = FileUpload(TestFile(cStringIO.StringIO(data), FILE))
        request = TestRequest(form=dict(
            submitted=True, artoapply="received_tobeverified",
            results_override="override", instrument_results_file=upload,
            instrument=api.get_uid(self.instrument)))
        importer.Import(self.portal, request)

        analysis = ar.getAnalyses(full_objects=True, getKeyword="U3O8")[0]
        self.assertEqual(analysis.getResult(), "242.431")
        interims = dict((item["keyword"], item.get("value"))
                        for item in analysis.getInterimFields())
        self.assertEqual(interims["SumOfConc"], "86.186")

    def test_u3o8_header_matches_keyword_containing_u3o8(self):
        service = self.add_analysisservice(
            title="Uranium solution", Keyword="U3O8_sol",
            PointOfCapture="lab", Category=self.category)
        ar = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID()])
        ar.setId("AMIS0087")
        api.do_transition_for(ar, "receive")

        response = self.import_file()

        self.assertEqual(response["errors"], [])
        analysis = ar.getAnalyses(
            full_objects=True, getKeyword="U3O8_sol")[0]
        self.assertEqual(analysis.getResult(), "242.431")

    def test_u3o8_header_does_not_import_when_multiple_analyses_match(self):
        services = [
            self.add_analysisservice(
                title="Uranium solids", Keyword="U3O8_solids",
                PointOfCapture="lab", Category=self.category),
            self.add_analysisservice(
                title="Uranium slurry", Keyword="U3O8_slurry",
                PointOfCapture="lab", Category=self.category),
        ]
        ar = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID() for service in services])
        ar.setId("AMIS0087")
        api.do_transition_for(ar, "receive")

        response = self.import_file()

        analyses = ar.getAnalyses(full_objects=True)
        self.assertTrue(all(not analysis.getResult() for analysis in analyses))
        self.assertTrue(any(
            "Duplicate U3O8 Analyses found, please capture manually" in warning
            for warning in response["warns"]))

    def test_choices_are_scoped_to_uploaded_samples_and_instrument(self):
        import_view = self.portal.restrictedTraverse("@@import")
        self.assertIn("senaite-u3o8-import.js", import_view())
        instrument_uid = api.get_uid(self.instrument)
        solids = self.add_analysisservice(
            title="U3O8 solids (%)", Keyword="U3O8_solids",
            PointOfCapture="lab", Category=self.category,
            Instrument=instrument_uid, Instruments=[instrument_uid])
        solution = self.add_analysisservice(
            title="U3O8 solution (ppm)", Keyword="U3O8_solution",
            PointOfCapture="lab", Category=self.category,
            Instruments=[instrument_uid])
        resin = self.add_analysisservice(
            title="U3O8 on resin (g/L)", Keyword="U3O8_resin",
            PointOfCapture="lab", Category=self.category)
        other_instrument = self.add_instrument(title="Another XRF")
        other = self.add_analysisservice(
            title="U3O8 on another instrument", Keyword="U3O8_other",
            PointOfCapture="lab", Category=self.category,
            Instruments=[api.get_uid(other_instrument)])
        unused = self.add_analysisservice(
            title="U3O8 solids (ppm)", Keyword="U3O8_unused",
            PointOfCapture="lab", Category=self.category,
            Instruments=[instrument_uid])
        def options(**fields):
            request = self.make_import_request(**fields)
            return U3O8Options(self.portal, request)()

        self.assertEqual(json.loads(options()), [])
        ar = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID() for service in (solids, solution, resin, other)])
        unrelated = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [unused.UID()])
        api.do_transition_for(unrelated, "receive")

        ar.setId("AMIS0087")
        api.do_transition_for(ar, "receive")

        self.assertEqual(json.loads(options()), [
            dict(value="U3O8_solids", title="U3O8 solids (%)"),
            dict(value="U3O8_solution", title="U3O8 solution (ppm)"),
        ])
        data = "Sample name,U3O8\nAMIS0087,1\nAMIS0087,2\n{},3\n".format(
            unrelated.getId())
        upload = FileUpload(TestFile(cStringIO.StringIO(data), "multi.csv"))
        self.assertEqual(json.loads(options(instrument_results_file=upload)), [
            dict(value="U3O8_solids", title="U3O8 solids (%)"),
            dict(value="U3O8_unused", title="U3O8 solids (ppm)"),
            dict(value="U3O8_solution", title="U3O8 solution (ppm)"),
        ])
        self.assertEqual(json.loads(options(instrument_results_file=None)), [])
        self.assertTrue(self.import_file()["errors"])
        self.assertTrue(self.import_file(u3o8_keyword="U3O8_other")["errors"])
        self.assertTrue(self.import_file(u3o8_keyword=unused.getKeyword())["errors"])
        analyses = {analysis.getKeyword(): analysis
                    for analysis in ar.getAnalyses(full_objects=True)}
        self.assertTrue(all(not analysis.getResult()
                            for analysis in analyses.values()))
        self.assertEqual(
            self.import_file(u3o8_keyword="U3O8_solution")["errors"], [])
        self.assertEqual(analyses["U3O8_solution"].getResult(), "242.431")
        self.assertFalse(analyses["U3O8_solids"].getResult())
        self.assertFalse(analyses["U3O8_resin"].getResult())
        self.assertFalse(analyses["U3O8_other"].getResult())

        solids_analysis = analyses["U3O8_solids"]
        api.do_transition_for(solids_analysis, "reject")
        self.assertEqual(api.get_review_status(solids_analysis), "rejected")
        self.assertEqual(json.loads(options()), [
            dict(value="U3O8_solution", title="U3O8 solution (ppm)"),
        ])
        api.do_transition_for(solution, "deactivate")
        self.assertEqual(json.loads(options()), [])
        api.do_transition_for(solution, "activate")
        changeWorkflowState(ar, SAMPLE_WORKFLOW, "to_be_verified")
        self.assertTrue(json.loads(options()))
        for state in ("verified", "cancelled"):
            changeWorkflowState(ar, SAMPLE_WORKFLOW, state)
            self.assertEqual(json.loads(options()), [])
        changeWorkflowState(ar, SAMPLE_WORKFLOW, "published", action="publish")
        self.assertEqual(json.loads(options()), [])
        changeWorkflowState(ar, SAMPLE_WORKFLOW, "disposed")
        self.assertEqual(json.loads(options()), [])

    def test_ambiguity_ignores_samples_and_analyses_outside_import_states(self):
        instrument_uid = api.get_uid(self.instrument)
        services = [
            self.add_analysisservice(
                title=keyword, Keyword=keyword, Category=self.category,
                PointOfCapture="lab", Instruments=[instrument_uid])
            for keyword in ("U3O8_solids", "U3O8_solution")
        ]
        samples = {}
        for sample_id, state in (
                ("RECEIVED", "sample_received"),
                ("PENDING", "to_be_verified"),
                ("VERIFIED", "verified"),
                ("CANCELLED", "cancelled")):
            sample = self.add_analysisrequest(
                self.client,
                dict(Client=self.client.UID(), Contact=self.contact.UID(),
                     DateSampled=datetime.now().date().isoformat(),
                     SampleType=self.sampletype.UID()),
                [service.UID() for service in services])
            sample.setId(sample_id)
            api.do_transition_for(sample, "receive")
            if state != "sample_received":
                changeWorkflowState(sample, SAMPLE_WORKFLOW, state)
            samples[sample_id] = sample

        received = samples["RECEIVED"]
        retracted = received.getAnalyses(
            full_objects=True, getKeyword="U3O8_solids")[0]
        changeWorkflowState(retracted, ANALYSIS_WORKFLOW, "retracted")
        data = ("Sample name,U3O8\nRECEIVED,1.25\nPENDING,2\n"
                "VERIFIED,3\nCANCELLED,4\n")
        upload = FileUpload(TestFile(cStringIO.StringIO(data), "results.csv"))
        response = self.import_file(
            instrument_results_file=upload, artoapply="received")

        self.assertEqual(response["errors"], [])
        analysis = received.getAnalyses(
            full_objects=True, getKeyword="U3O8_solution")[0]
        self.assertEqual(analysis.getResult(), "1.25")
        self.assertFalse(retracted.getResult())
        for sample_id in ("PENDING", "VERIFIED", "CANCELLED"):
            self.assertTrue(all(not analysis.getResult() for analysis in
                                samples[sample_id].getAnalyses(full_objects=True)))

    def test_duplicates_interface_imports_replicates_into_final_analyses(self):
        self.instrument.setImportDataInterface([IFACE, DUPLICATES_IFACE])
        duplicates = getExim(DUPLICATES_IFACE)
        self.assertEqual(duplicates.title, TITLE + " Duplicates")
        form = EditForm(self.portal, self.request)
        interfaces = form.get_import_interfaces_info_for(self.instrument)
        self.assertEqual([entry["id"] for entry in interfaces],
                         [IFACE, DUPLICATES_IFACE])
        template = form.get_import_template(duplicates)
        self.assertIn('value="ResultA"', template)
        self.assertIn('value="ResultB"', template)
        self.assertNotIn("data-u3o8-routing", template)

        calculation = self.add_calculation(
            title="Replicate average", Formula="([ResultA] + [ResultB]) / 2",
            InterimFields=[
                dict(keyword="ResultA", title="Result A", hidden=False),
                dict(keyword="ResultB", title="Result B", hidden=False),
            ])
        final_keywords = ("U3O8_Solids_final_perc", "LOI_final", "Fe2O3")
        services = [
            self.add_analysisservice(
                title=keyword, Keyword=keyword, PointOfCapture="lab",
                Category=self.category,
                Calculation=calculation if keyword in final_keywords else None)
            for keyword in final_keywords + ("U3O8", "LOI")
        ]
        sample = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID() for service in services])
        api.do_transition_for(sample, "receive")
        analyses = {analysis.getKeyword(): analysis
                    for analysis in sample.getAnalyses(full_objects=True)}

        def upload(replicate, row, override="nooverride"):
            data = "Sample name,U3O8,LOI,Fe2O3\n{},{}\n".format(
                sample.getId(), row)
            file_upload = FileUpload(
                TestFile(cStringIO.StringIO(data), "replicates.csv"))
            request = self.make_import_request(
                exim=DUPLICATES_IFACE, replicate=replicate,
                instrument_results_file=file_upload, results_override=override)
            return json.loads(duplicates.Import(self.portal, request))

        def interim_values(analysis):
            return {field["keyword"]: field.get("value")
                    for field in analysis.getInterimFields()}

        self.assertTrue(upload(None, "1,1,1")["errors"])
        self.assertEqual(upload("ResultA", "10,0,20")["errors"], [])
        self.assertEqual(upload("ResultA", "99,99,99")["errors"], [])
        for keyword, value in zip(final_keywords, ("10", "0", "20")):
            analysis = analyses[keyword]
            self.assertEqual(interim_values(analysis)["ResultA"], value)
            self.assertFalse(interim_values(analysis)["ResultB"])
            self.assertFalse(analysis.getResult())

        self.assertEqual(upload("ResultB", "14,4,26")["errors"], [])
        for keyword, expected in zip(final_keywords, (12, 2, 23)):
            self.assertEqual(float(analyses[keyword].getResult()), expected)
        self.assertEqual(upload("ResultA", "12,2,22", "override")["errors"], [])
        self.assertEqual(interim_values(analyses["LOI_final"])["ResultB"], "4")
        self.assertEqual(float(analyses["LOI_final"].getResult()), 3)
        self.assertFalse(analyses["LOI"].getResult())
        self.assertFalse(analyses["U3O8"].getResult())

    def make_import_request(self, **fields):
        data = open(FILE, "rb").read()
        upload = FileUpload(TestFile(cStringIO.StringIO(data), FILE))
        form = dict(
            submitted=True, artoapply="received_tobeverified",
            results_override="override", instrument_results_file=upload,
            instrument=api.get_uid(self.instrument), exim=IFACE)
        form.update(fields)
        return TestRequest(environ={"REQUEST_METHOD": "POST"}, form=form)

    def import_file(self, **fields):
        request = self.make_import_request(**fields)
        return json.loads(importer.Import(self.portal, request))
