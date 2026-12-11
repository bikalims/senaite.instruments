# -*- coding: utf-8 -*-

import cStringIO
import json
from datetime import datetime

from openpyxl import Workbook
from plone.app.testing import FunctionalTesting
from plone.app.testing import PloneSandboxLayer
from plone.app.testing import TEST_USER_ID
from plone.app.testing import TEST_USER_NAME
from plone.app.testing import login
from plone.app.testing import setRoles
from zope.publisher.browser import FileUpload
from zope.publisher.browser import TestRequest

from bika.lims import api
from senaite.core.browser.form.adapters.data_import import EditForm
from senaite.core.tests.layers import BASE_LAYER_FIXTURE
from senaite.instruments.instruments.perkinelmer.avio.avio import WORKSHEET
from senaite.instruments.tests import TestFile
from senaite.instruments.tests.base import BaseTestCase


class ICPDuplicatesLayer(PloneSandboxLayer):
    defaultBases = (BASE_LAYER_FIXTURE,)

    def setUpZope(self, app, configurationContext):
        import senaite.instruments
        self.loadZCML(package=senaite.instruments)


class TestICPDuplicates(BaseTestCase):
    layer = FunctionalTesting(
        bases=(ICPDuplicatesLayer(),), name="ICPDuplicates:Functional")

    def setUp(self):
        super(TestICPDuplicates, self).setUp()
        setRoles(self.portal, TEST_USER_ID, ["Member", "LabManager"])
        login(self.portal, TEST_USER_NAME)
        client = self.add_client(title="Happy Hills", ClientID="HH")
        contact = api.create(
            client, "Contact", Firstname="Rita", Surname="Mohale")
        category = self.add_analysiscategory(title="ICP")
        sample_type = self.add_sampletype(title="Final Product")
        calculation = self.add_calculation(
            title="Replicate average", Formula="([ResultA] + [ResultB]) / 2",
            InterimFields=[
                dict(keyword="ResultA", title="Result A", hidden=False),
                dict(keyword="ResultB", title="Result B", hidden=False),
            ])
        self.final_keywords = ("U3O8_Solids_final_perc", "LOI_final", "Ca315887")
        services = [
            self.add_analysisservice(
                title=keyword, Keyword=keyword, PointOfCapture="lab",
                Category=category,
                Calculation=calculation if keyword in self.final_keywords else None)
            for keyword in self.final_keywords + ("U3O8", "LOI")
        ]
        self.sample = self.add_analysisrequest(
            client, dict(Client=client.UID(), Contact=contact.UID(),
                         DateSampled=datetime.now().date().isoformat(),
                         SampleType=sample_type.UID()),
            [service.UID() for service in services])
        api.do_transition_for(self.sample, "receive")
        self.analyses = {analysis.getKeyword(): analysis
                         for analysis in self.sample.getAnalyses(full_objects=True)}

    def test_avio_reads_sample_concentrations_and_converts_units(self):
        def workbook(values):
            book = Workbook()
            book.active.title = "Corrected Intensities"
            sheet = book.create_sheet(WORKSHEET)
            sheet.append(
                ["", "Sample Id"] + [""] * 5 +
                ["U3O8 (mg/L)", "LOI (mg/L)", "Ca 315.887 (mg/L)"])
            sheet.append(["", self.sample.getId()] + [""] * 5 + values)
            return book

        self.check_uploads("perkinelmer.avio.avio", workbook, (6000, 4000, 3))

    def test_pg_reads_mean_rows_from_result_sheet(self):
        def workbook(values):
            book = Workbook()
            sheet = book.active
            sheet.title = "Result"
            sheet.append(["", "U3O8", "LOI", "Ca315.887"])
            sheet.append(["", "ppm", "ppm", "ppm"])
            sheet.append([self.sample.getId() + " 1/2/2026 09:10:11"])
            sheet.append([1, 99, 99, 99])
            sheet.append(["Mean"] + values)
            return book

        self.check_uploads("pg.dv5000icp.dv5000", workbook, (6, 4, 3))

    def check_uploads(self, module, workbook, expected):
        iface = "senaite.instruments.instruments." + module
        duplicate_iface = iface + "_duplicates.importer"
        instrument = self.add_instrument(
            title="ICP instrument",
            ImportDataInterface=[iface + ".importer", duplicate_iface])
        form = EditForm(self.portal, self.request)
        interfaces = form.get_import_interfaces_info_for(instrument)
        self.assertEqual([entry["id"] for entry in interfaces],
                         [iface + ".importer", duplicate_iface])
        duplicates = interfaces[1]["exim"]
        template = form.get_import_template(duplicates)
        self.assertIn('value="ResultA"', template)
        self.assertIn('value="ResultB"', template)

        def upload(replicate, values):
            data = cStringIO.StringIO()
            workbook(values).save(data)
            data.seek(0)
            file_upload = FileUpload(TestFile(data, "replicates.xlsx"))
            request = TestRequest(form=dict(
                instrument_results_file=file_upload, replicate=replicate,
                instrument=api.get_uid(instrument), exim=duplicate_iface))
            response = json.loads(duplicates.Import(self.portal, request))
            self.assertEqual(response["errors"], [])
            return response

        response = upload("ResultA", [4, 2, "Over range"])
        self.assertTrue(any("Invalid result" in warn for warn in response["warns"]))
        for analysis in self.analyses.values():
            self.assertFalse(analysis.getResult())
        upload("ResultA", [4, 2, 2])
        upload("ResultB", [8, 6, 4])
        for keyword, result in zip(self.final_keywords, expected):
            self.assertEqual(float(self.analyses[keyword].getResult()), result)
        for keyword in ("U3O8", "LOI"):
            self.assertFalse(self.analyses[keyword].getResult())
