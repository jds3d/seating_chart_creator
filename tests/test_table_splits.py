# -*- coding: utf-8 -*-
"""Table splits sheet (one big group seated at two tables) and merging two orders for the same couple."""

import importlib.util
import os
import random
import shutil
import tempfile
import unittest
from contextlib import redirect_stdout
from io import StringIO

from openpyxl import Workbook

import synthetic

import corrections
import utils

# One party of four: Alma and Boris Archer, Cyrus and Dahlia Bell, tied together by a seatmate request.
MEMBERS = [
    ('Alma', 'Archer', 'alma@example.com', 'available', [('Alma Archer', 'Beef'), ('Boris Archer', 'Fish')], 'Cyrus Bell'),
    ('Cyrus', 'Bell', 'cyrus@example.com', 'available', [('Cyrus Bell', 'Beef'), ('Dahlia Bell', 'Chicken')], ''),
    ('Edgar', 'Cohen', 'edgar@example.com', 'available', [('Edgar Cohen', 'Fish')], ''),
    ('Madeline', 'Stone', 'madeline@example.com', 'pending', [('Maddy Stone', 'Fish'), ('Peter Stone', 'Beef')], ''),
    ('Madeline', 'Stone', 'madeline@example.com', 'available', [('Madeline Stone', 'Fish'), ('Pete Stone', 'Beef')], ''),
]


def _load_creator():
    path = os.path.join(synthetic.ROOT, 'Seating Chart Creator.py')
    spec = importlib.util.spec_from_file_location('seating_creator_splits', path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class TableSplitTests(unittest.TestCase):
    def setUp(self):
        self.work = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.work, True)
        self.export = synthetic.write_export(
            os.path.join(self.work, 'TVNJC_Split-collection_summary.xlsx'), member_rows=MEMBERS, guest_rows=[])
        self.requests = os.path.join(self.work, 'Requests.xlsx')
        workbook = Workbook()
        workbook.active.title = 'Requests'
        workbook.active.append(['Name', 'Sit with'])
        workbook.create_sheet('Antirequests').append(['Name', 'Do not sit with'])
        workbook.save(self.requests)
        self.creator = _load_creator()

    def corrections_file(self, **sheets):
        path = os.path.join(self.work, 'Corrections.xlsx')
        workbook = Workbook()
        workbook.active.title = 'Read me'
        for key, rows in sheets.items():
            title, headers = corrections._SHEETS[key]
            sheet = workbook.create_sheet(title)
            sheet.append(headers)
            for row in rows:
                sheet.append(list(row))
        workbook.save(path)
        return path

    def run_corrections(self, **sheets):
        with redirect_stdout(StringIO()):
            book = utils.readGuestList(self.export, self.requests)
        loaded = corrections.load_corrections(self.corrections_file(**sheets))
        state = corrections.build_state(book, loaded)
        corrections.refresh_open_seatmates(book, state)
        corrections.apply_all(book, state)
        book.finish()
        return book, state

    def seat(self, book):
        random.seed(3)
        with redirect_stdout(StringIO()):
            return self.creator.generateSeatingChart(book.guests, book.anti, confirm_large_group=lambda *a: True)

    def test_without_a_split_the_party_sits_together(self):
        book, _state = self.run_corrections()
        tables = self.seat(book)
        table = next(table for table in tables if 'Alma Archer' in table)
        self.assertTrue({'Alma Archer', 'Boris Archer', 'Cyrus Bell', 'Dahlia Bell'} <= table)

    def test_split_seats_the_two_halves_at_separate_tables(self):
        book, state = self.run_corrections(splits=[
            ('Archer-Bell party', 'Alma Archer; Dahlia Bell', 'Boris Archer; Cyrus Bell')])
        self.assertEqual(corrections.validate(book, state), [])
        self.assertEqual(book.guests['Alma Archer'], {'Alma Archer', 'Dahlia Bell'})
        self.assertEqual(book.guests['Cyrus Bell'], {'Boris Archer', 'Cyrus Bell'})
        tables = self.seat(book)
        seated = [name for table in tables for name in table]
        self.assertEqual(sorted(seated), sorted(book.guests))
        for left, right in (('Alma Archer', 'Dahlia Bell'), ('Boris Archer', 'Cyrus Bell')):
            self.assertTrue(any({left, right} <= table for table in tables))
        for left in ('Alma Archer', 'Dahlia Bell'):
            for right in ('Boris Archer', 'Cyrus Bell'):
                self.assertFalse(any({left, right} <= table for table in tables), (left, right))

    def test_split_keeps_halves_apart_when_tables_could_be_combined(self):
        # Table size 8 would happily merge two small tables, so only the antirequests stop it.
        book, _state = self.run_corrections(splits=[
            ('Archer-Bell', 'Alma Archer; Dahlia Bell', 'Boris Archer; Cyrus Bell')])
        self.assertIn('Boris Archer', book.anti['Alma Archer'])
        self.assertIn('Alma Archer', book.anti['Boris Archer'])
        self.assertIn('Cyrus Bell', book.anti['Dahlia Bell'])
        tables = self.seat(book)
        self.assertEqual(len(tables), 2)

    def test_split_with_unknown_name_is_reported(self):
        book, state = self.run_corrections(splits=[('Bad', 'Alma Archer', 'Nobody Here')])
        errors = corrections.validate(book, state)
        self.assertIn('"Nobody Here" in table split "Bad" is not on the guest list.', errors)

    def test_split_needs_both_sides(self):
        book, state = self.run_corrections(splits=[('Half', 'Alma Archer', '')])
        self.assertIn('Table split "Half" needs people in both Table A and Table B.', corrections.validate(book, state))

    def test_split_rows_survive_a_save(self):
        with redirect_stdout(StringIO()):
            book = utils.readGuestList(self.export, self.requests)
        loaded = corrections.load_corrections(self.corrections_file(
            splits=[('Archer-Bell', 'Alma Archer; Dahlia Bell', 'Boris Archer; Cyrus Bell')]))
        state = corrections.build_state(book, loaded)
        path = os.path.join(self.work, 'Saved.xlsx')
        corrections.save_corrections(path, state, loaded)
        saved = corrections.load_corrections(path)
        self.assertEqual([(row['Group'], row['Table A'], row['Table B']) for row in saved['splits']],
                         [('Archer-Bell', 'Alma Archer; Dahlia Bell', 'Boris Archer; Cyrus Bell')])

    def test_names_sheet_merges_two_orders_for_the_same_couple(self):
        book, _state = self.run_corrections(names=[
            ('Maddy Stone', 'Madeline Stone'), ('Peter Stone', 'Pete Stone')])
        self.assertIn('Madeline Stone', book.guests)
        self.assertIn('Pete Stone', book.guests)
        self.assertNotIn('Maddy Stone', book.guests)
        self.assertNotIn('Peter Stone', book.guests)
        self.assertEqual(book.extra['Madeline Stone'], 'Fish')
        self.assertEqual(book.extra['Pete Stone'], 'Beef')
        self.assertEqual(len(book.guests), 9 - 2)


if __name__ == '__main__':
    unittest.main()
