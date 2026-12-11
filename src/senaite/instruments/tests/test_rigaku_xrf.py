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
from senaite.core.browser.form.adapters.data_import import EditForm
from senaite.core.exportimport.instruments import getExim
from senaite.core.tests.layers import BASE_LAYER_FIXTURE
from senaite.instruments.instruments.xrf.rigaku.rigaku import importer
from senaite.instruments.tests import TestFile
from senaite.instruments.tests.base import BaseTestCase


TITLE = "Rigaku XRF"
IFACE = "senaite.instruments.instruments.xrf.rigaku.rigaku.importer"
DUPLICATES_IFACE = (
    "senaite.instruments.instruments.xrf.rigaku.rigaku_duplicates.importer")
FILE = join(abspath(dirname(__file__)), "files", "instruments", "xrf",
            "rigaku", "Rigaku XRF CSV - RIGAKU.csv")


class RigakuImportLayer(PloneSandboxLayer):
    defaultBases = (BASE_LAYER_FIXTURE,)

    def setUpZope(self, app, configurationContext):
        import senaite.instruments
        self.loadZCML(package=senaite.instruments)


class TestRigakuXRF(BaseTestCase):
    layer = FunctionalTesting(
        bases=(RigakuImportLayer(),), name="RigakuImport:Functional")

    def setUp(self):
        super(TestRigakuXRF, self).setUp()
        setRoles(self.portal, TEST_USER_ID, ["Member", "LabManager"])
        login(self.portal, TEST_USER_NAME)
        self.client = self.add_client(title="Happy Hills", ClientID="HH")
        self.contact = api.create(
            self.client, "Contact", Firstname="Rita", Surname="Mohale")
        self.category = self.add_analysiscategory(title="XRF")
        self.sampletype = self.add_sampletype(title="Rock")
        self.instrument = self.add_instrument(
            title=TITLE,
            InstrumentType=self.add_instrumenttype(title="Rigaku XRF"),
            Manufacturer=self.add_manufacturer(title="Rigaku"),
            Supplier=self.add_supplier(title="Instruments Inc"),
            ImportDataInterface=IFACE)

    def test_imports_only_column_e_analysis_from_first_block(self):
        services = [
            self.add_analysisservice(
                title="Uranium", Keyword="U3O8", PointOfCapture="lab",
                Category=self.category),
            self.add_analysisservice(
                title="Cellulose", Keyword="C6H10O5", PointOfCapture="lab",
                Category=self.category),
            self.add_analysisservice(
                title="Uranium intensity", Keyword="U-LA",
                PointOfCapture="lab", Category=self.category),
        ]
        ar = self.add_analysisrequest(
            self.client,
            dict(Client=self.client.UID(), Contact=self.contact.UID(),
                 DateSampled=datetime.now().date().isoformat(),
                 SampleType=self.sampletype.UID()),
            [service.UID() for service in services])
        ar.setId("E1 TAIL 08.08 7H")
        api.do_transition_for(ar, "receive")

        response = self.import_file()

        self.assertEqual(response["errors"], [])
        analyses = dict((analysis.getKeyword(), analysis)
                        for analysis in ar.getAnalyses(full_objects=True))
        self.assertEqual(analyses["U3O8"].getResult(), "320.006")
        self.assertFalse(analyses["C6H10O5"].getResult())
        self.assertFalse(analyses["U-LA"].getResult())

    def test_duplicates_interface_imports_only_the_first_block(self):
        self.instrument.setImportDataInterface([IFACE, DUPLICATES_IFACE])
        duplicates = getExim(DUPLICATES_IFACE)
        self.assertEqual(duplicates.title, "Rigaku XRF Duplicates")
        form = EditForm(self.portal, self.request)
        interfaces = form.get_import_interfaces_info_for(self.instrument)
        self.assertEqual([entry["id"] for entry in interfaces],
                         [IFACE, DUPLICATES_IFACE])
        template = form.get_import_template(duplicates)
        self.assertIn('value="ResultA"', template)
        self.assertIn('value="ResultB"', template)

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

        def upload(header, replicate, value):
            data = (",,,,{header},Fe2O3\n,,,,%,%\n"
                    ",{sample},,,{value},99\n\n"
                    ",,,,Fe2O3\n,,,,%\n,{sample},,,99\n").format(
                        header=header, sample=sample.getId(), value=value)
            file_upload = FileUpload(
                TestFile(cStringIO.StringIO(data), "replicates.csv"))
            request = TestRequest(form=dict(
                instrument_results_file=file_upload, replicate=replicate,
                instrument=api.get_uid(self.instrument), exim=DUPLICATES_IFACE))
            response = json.loads(duplicates.Import(self.portal, request))
            self.assertEqual(response["errors"], [])

        for header, keyword in zip(("U3O8", "LOI"), final_keywords):
            analysis = analyses[keyword]
            upload(header, "ResultB", "4")
            self.assertFalse(analysis.getResult())
            upload(header, "ResultA", "8")
            interims = {field["keyword"]: field.get("value")
                        for field in analysis.getInterimFields()}
            self.assertEqual(interims, {"ResultA": "8", "ResultB": "4"})
            self.assertEqual(float(analysis.getResult()), 6)

        for keyword in ("U3O8", "LOI", "Fe2O3"):
            self.assertFalse(analyses[keyword].getResult())
        self.assertFalse(any(field.get("value") for field in
                             analyses["Fe2O3"].getInterimFields()))

    def import_file(self):
        data = open(FILE, "rb").read()
        upload = FileUpload(TestFile(cStringIO.StringIO(data), FILE))
        request = TestRequest(form=dict(
            submitted=True, artoapply="received_tobeverified",
            results_override="override", instrument_results_file=upload,
            instrument=api.get_uid(self.instrument)))
        return json.loads(importer.Import(self.portal, request))
