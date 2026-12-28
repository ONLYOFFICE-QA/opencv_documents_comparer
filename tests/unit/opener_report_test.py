# -*- coding: utf-8 -*-
"""
Opener report: the real OpenerReport writes the results and builds the errors report with a fake Telegram.
"""
import csv
import os
import sys
from os.path import join

import pytest

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '../../')))
from tests.tools import opener_report  # noqa: E402

RESULTS = 'C:/db/results/10.0.5.40_(dir_docx-odt)_(os_windows)_(mode_Default)'
EXCEPTIONS = {
    'number': {'link': '', 'description': '85737', 'files': ['known.docx'], 'directions': ['docx-odt'], 'mode': ['Default']},
    'text': {'link': '', 'description': 'macroses', 'files': ['text.docx'], 'directions': ['docx-odt'], 'mode': ['Default']},
}


@pytest.fixture
def report(tmp_path, monkeypatch):
    sent = []
    monkeypatch.setattr(opener_report, 'Telegram', lambda: type('Tg', (), {
        'send_media_group': lambda self, paths, caption: sent.append(caption.split('Status: ')[1].strip('`'))
    })())
    report = opener_report.OpenerReport(join(str(tmp_path), 'opener', '10.0.5.40_opener_full_report.csv'))
    report.exceptions = EXCEPTIONS
    report.sent = sent
    return report


def file_names(path: str) -> list:
    with open(path, encoding='utf-8', newline='') as file:
        return [row['File_name'] for row in csv.DictReader(file, delimiter='\t') if row['File_name']]


@pytest.mark.parametrize('results, errors, status', [
    ({'a.odt': 0, 'b.odt': 0}, [], 'All tests passed'),
    ({'a.odt': 0, 'known.odt': 'ERROR'}, ['known.docx'], 'All tests passed'),
    ({'a.odt': 0, 'b.odt': 'ERROR'}, ['b.docx'], 'Some files have errors'),
    ({'a.odt': 0, 'b.odt': 'ERROR', 'known.odt': 'ERROR'}, ['b.docx', 'known.docx'], 'Some files have errors'),
    ({'a.odt': 0, 'b.odt': 'ERROR', 'text.odt': 'ERROR'}, ['b.docx', 'text.docx'], 'Some files have errors'),
    ({'a.odt': 0, 'отчёт.odt': 'ERROR'}, ['отчёт.docx'], 'Some files have errors'),
], ids=['passed', 'known_bug', 'error', 'error_and_known_bug', 'error_and_text_bug', 'cyrillic_last_row'])
def test_status_and_errors_report(report, results, errors, status):
    for name, exit_code in results.items():
        report.write(f'{RESULTS}/{name}', exit_code)

    report.handler(tg_msg='Opening test completed')

    assert report.sent == [status]
    assert file_names(report.errors_path) == errors


def test_reading_does_not_change_the_report(report):
    for name in ('a.odt', 'б.odt', 'отчёт.odt'):
        report.write(f'{RESULTS}/{name}', 0)

    for _ in range(3):
        assert len(report.tested_files()) == 3

    assert file_names(report.path) == ['a.docx', 'б.docx', 'отчёт.docx']


def test_folder_without_direction(report):
    report.write('D:/some/folder/a.docx', 'ERROR')

    report.handler(tg_msg='Opening test completed')

    assert report.sent == ['Some files have errors']
    assert file_names(report.errors_path) == ['a.docx']
