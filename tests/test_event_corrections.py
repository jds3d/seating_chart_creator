# -*- coding: utf-8 -*-
"""Event-named corrections workbooks, a fresh file for a new event, and backups."""

import datetime
import os
import shutil
import tempfile
import unittest
from unittest import mock

from openpyxl import Workbook, load_workbook

import corrections


ELTON = 'TVNJC_12_5_26_Elton_John_Tribute_and_Wawa_Hoagies-2026-11-27-160902-collection_summary.xlsx'
ELTON_PREFIXED = (
    'FOR SEATING 11-22-TVNJC_12_5_26_Elton_John_Tribute_and_Wawa_Hoagies-'
    '2026-11-21-141814-collection_summary.xlsx'
)
ELTON_FILE = 'Corrections - TVNJC_12_5_26_Elton_John_Tribute_and_Wawa_Hoagies.xlsx'


def _write_legacy(path, payer='Old Payer', person='Old Guest'):
    workbook = Workbook()
    workbook.active.title = 'Read me'
    sheet = workbook.create_sheet('Missing attendees')
    sheet.append(['Payer', 'Person', 'Choice'])
    sheet.append([payer, person, 'Turkey'])
    workbook.save(path)
    workbook.close()


class EventCorrectionsTests(unittest.TestCase):
    def setUp(self):
        self.work = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.work, True)

    def test_same_event_maps_to_one_file(self):
        expected = os.path.join(self.work, ELTON_FILE)
        self.assertEqual(corrections.event_corrections_path(self.work, ELTON), expected)
        self.assertEqual(
            corrections.event_corrections_path(self.work, os.path.join('/downloads', ELTON_PREFIXED)),
            expected,
        )
        self.assertEqual(corrections.event_corrections_name(ELTON), ELTON_FILE)
        self.assertEqual(corrections.event_corrections_name(ELTON_PREFIXED), ELTON_FILE)

    def test_non_tvnjc_export_uses_the_stem(self):
        path = corrections.event_corrections_path(
            self.work, 'Some Club Banquet-2026-11-27-160902-collection_summary.xlsx')
        self.assertEqual(os.path.basename(path), 'Corrections - Some Club Banquet.xlsx')

    def test_collection_summary_without_a_timestamp_is_stripped(self):
        path = corrections.event_corrections_path(self.work, 'picked-collection_summary.xlsx')
        self.assertEqual(os.path.basename(path), 'Corrections - picked.xlsx')

    def test_legacy_file_is_not_reused_for_a_new_event(self):
        legacy = os.path.join(self.work, corrections.CORRECTIONS_WORKBOOK)
        _write_legacy(legacy)
        event_path = corrections.event_corrections_path(self.work, ELTON)
        self.assertFalse(os.path.isfile(event_path))
        loaded = corrections.load_corrections(event_path)
        self.assertEqual(loaded['missing'], [])
        # The legacy workbook is left alone and is not the event file.
        self.assertTrue(os.path.isfile(legacy))
        self.assertNotEqual(os.path.abspath(event_path), os.path.abspath(legacy))
        self.assertEqual(
            corrections.load_corrections(legacy)['missing'][0]['Payer'], 'Old Payer')

        # A first save creates the event file and does not touch or back up the legacy file.
        empty = {key: [] for key in corrections._SHEETS}
        state = {key: {} for key in corrections._SHEETS}
        corrections.save_corrections(event_path, state, empty)
        self.assertTrue(os.path.isfile(event_path))
        self.assertEqual(corrections.load_corrections(legacy)['missing'][0]['Person'], 'Old Guest')
        self.assertFalse(os.path.isdir(os.path.join(self.work, corrections.CORRECTIONS_BACKUPS_FOLDER)))
        saved = load_workbook(event_path)
        try:
            self.assertIn('Read me', saved.sheetnames)
            self.assertEqual(saved['Missing attendees']['A1'].value, 'Payer')
            self.assertIsNone(saved['Missing attendees']['A2'].value)
        finally:
            saved.close()

    def test_backup_on_save(self):
        event_path = corrections.event_corrections_path(self.work, ELTON)
        empty = {key: [] for key in corrections._SHEETS}
        state = {key: {} for key in corrections._SHEETS}
        previous = {
            'names': [{'As written': 'Drbra Carosells', 'Correct name': 'Debra Carosella'}],
            **{key: [] for key in corrections._SHEETS if key != 'names'},
        }
        corrections.save_corrections(event_path, state, previous)
        first = corrections.load_corrections(event_path)
        self.assertEqual(first['names'][0]['Correct name'], 'Debra Carosella')

        frozen = datetime.datetime(2026, 11, 28, 15, 30)

        class FrozenDateTime(datetime.datetime):
            @classmethod
            def now(cls, tz=None):
                return frozen

        later = {
            'names': [{'As written': 'Drbra Carosells', 'Correct name': 'Debra Carosella'}],
            **{key: [] for key in corrections._SHEETS if key != 'names'},
        }
        later_state = {key: {} for key in corrections._SHEETS}
        with mock.patch('corrections.datetime.datetime', FrozenDateTime):
            corrections.save_corrections(event_path, later_state, later)

        backup_dir = os.path.join(self.work, corrections.CORRECTIONS_BACKUPS_FOLDER)
        expected_backup = os.path.join(
            backup_dir,
            'Corrections - TVNJC_12_5_26_Elton_John_Tribute_and_Wawa_Hoagies backup 2026-11-28 1530.xlsx',
        )
        self.assertTrue(os.path.isfile(expected_backup))
        backed = corrections.load_corrections(expected_backup)
        self.assertEqual(
            [(row['As written'], row['Correct name']) for row in backed['names']],
            [('Drbra Carosells', 'Debra Carosella')],
        )

    def test_loader_ignores_revised_column_and_revision_log(self):
        path = os.path.join(self.work, ELTON_FILE)
        workbook = Workbook()
        workbook.active.title = 'Read me'
        names = workbook.create_sheet('Names')
        names.append(['As written', 'Correct name', 'Revised'])
        names.append(['Drbra Carosells', 'Debra Carosella', '2026-11-28 07:42'])
        log = workbook.create_sheet('Revision log')
        log.append(['When', 'Change'])
        log.append(['2026-11-28 07:42', 'Renamed Drbra Carosells'])
        workbook.save(path)
        workbook.close()

        loaded = corrections.load_corrections(path)
        self.assertEqual(
            [(row['As written'], row['Correct name']) for row in loaded['names']],
            [('Drbra Carosells', 'Debra Carosella')],
        )
        self.assertNotIn('Revised', loaded['names'][0])

        empty_state = {key: {} for key in corrections._SHEETS}
        corrections.save_corrections(path, empty_state, loaded)
        saved = load_workbook(path)
        try:
            self.assertIn('Revision log', saved.sheetnames)
            self.assertEqual(saved['Revision log']['B2'].value, 'Renamed Drbra Carosells')
            self.assertEqual(saved['Names']['C1'].value, 'Revised')
            self.assertEqual(saved['Names']['C2'].value, '2026-11-28 07:42')
        finally:
            saved.close()


if __name__ == '__main__':
    unittest.main()
