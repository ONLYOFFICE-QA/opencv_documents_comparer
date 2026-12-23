# -*- coding: utf-8 -*-
"""
Conversion reports: the real conversion_test / make_files tasks run with a fake x2ttester, S3 and Telegram;
checks that Telegram gets the reports before the cleanup, that the reports stay in reports/<ver>/conversion/<os>,
that only the run's tmp reports folder is deleted, and that no conversion is lost from the reports.
"""
import csv
import os
import sys
import time
import zipfile
from datetime import datetime, timedelta
from itertools import count
from os.path import basename, dirname, exists, isdir, join, splitext
from types import SimpleNamespace
from xml.etree import ElementTree

import pytest

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '../../')))
import tasks  # noqa: E402
from host_tools import HostInfo  # noqa: E402
from frameworks.StaticData import StaticData  # noqa: E402
from frameworks.editors.onlyoffice import X2t  # noqa: E402
from frameworks.editors.onlyoffice.x2ttester.x2ttester import X2tTester  # noqa: E402
from tests.conversion_tests.x2ttester_conversion import x2ttester_report  # noqa: E402
from tests.conversion_tests.x2ttester_conversion.results_handler import ResultsHandler  # noqa: E402
from tests.conversion_tests.x2ttester_conversion.x2ttester_test_config import X2ttesterTestConfig  # noqa: E402

VERSION = '10.0.5.40'
HEADER = 'Input file\tOutput file\tDirection\tTime\tInput size\tOutput size\tExit code\tLog\n'
TIME = 'Time: 1.0\n'  # the last line of a finished x2ttester report


def rows(*conversions) -> str:
    """
    :param conversions: 'file direction exit_code' strings.
    :return: Rows of an x2ttester report.
    """
    result = ''
    for time_, (name, direction, code) in enumerate(map(str.split, conversions), start=1):
        result += f"{name}\tout\t{direction}\t{time_}\t10\t{5 if code == '0' else 0}\t{code}\t<xml/>\n"
    return result


ERRORS = rows('a.docx docx-pdf 89', 'b.docx docx-pdf 0') + TIME


class Stand:
    def __init__(self, root: str):
        self.root = root
        self.reports = join(root, 'reports')
        self.tmp_reports = join(self.reports, 'tmp_reports')
        self.final = join(self.reports, '10.0.5', 'conversion', HostInfo().os)
        self.reports_text = []  # content of the next x2ttester reports, None - no report; ERRORS when it is over
        self.tg_fail = False
        self.sent = []  # one {file name: content read at send time} per media group
        self.messages = []
        self.raw = []  # raw reports written by the fake x2ttester
        self.checked_files = []  # files list of every x2ttester run

    def final_files(self) -> list:
        return sorted(os.listdir(self.final)) if isdir(self.final) else []

    def tmp_entries(self) -> list:
        return sorted(os.listdir(self.tmp_reports)) if isdir(self.tmp_reports) else []

    def read_final(self, name: str) -> bytes:
        with open(join(self.final, name), 'rb') as file:
            return file.read()

    def read_rows(self, name: str) -> list:
        with open(join(self.final, name), encoding='utf-8', newline='') as file:
            return list(csv.DictReader(file, delimiter='\t'))

    def processed(self) -> list:
        name, = [name for name in self.final_files() if '_full.' not in name]
        return self.read_rows(name)

    # Telegram
    def send_media_group(self, paths: list, caption: str = None):
        if self.tg_fail:
            raise ConnectionError('telegram is down')
        group = {}
        for path in paths:
            with open(path, 'rb') as file:
                group[basename(path)] = file.read()
        self.sent.append(group)

    def send_message(self, message: str):
        self.messages.append(message)


class Clock:
    """Gives every report its own HH_MM_SS name: the test runs both passes of make_files within a second."""

    def __init__(self):
        self.moment = datetime(2026, 12, 14, 12, 0, 0)

    def now(self):
        self.moment += timedelta(seconds=1)
        return self.moment


def _reset_report_singleton():
    for cell in x2ttester_report.X2ttesterReport.__closure__ or ():
        if isinstance(cell.cell_contents, dict):
            cell.cell_contents.clear()


@pytest.fixture
def stand(tmp_path, monkeypatch):
    stand = Stand(str(tmp_path))
    for path in (stand.reports, join(stand.root, 'core'), join(stand.root, 'tmp')):
        os.makedirs(path)

    numbers = count()

    def fake_conversion(x2ttester, input_format=None, output_format=None, listxml_path=None):
        report_path = x2ttester.xml.config.report_path
        assert isdir(dirname(report_path)), f"x2ttester got a report path in a missing folder: {report_path}"
        stand.checked_files.append([node.text for node in ElementTree.parse(listxml_path).iter('file_name')]
                                   if listxml_path else None)
        text = stand.reports_text.pop(0) if stand.reports_text else ERRORS
        if text is None:
            return
        path = f"{splitext(report_path)[0]}_{next(numbers)}.csv"  # x2ttester adds a timestamp to the name
        time.sleep(0.01)  # File.last_modified picks the newest report by ctime
        with open(path, 'w', encoding='utf-8') as file:
            file.write(HEADER + text if text else '')  # a killed x2ttester leaves an empty file
        stand.raw.append(path)

    monkeypatch.setattr(StaticData, 'reports_dir', classmethod(lambda cls: stand.reports))
    monkeypatch.setattr(StaticData, 'core_dir', classmethod(lambda cls: join(stand.root, 'core')))
    monkeypatch.setattr(X2ttesterTestConfig, '_get_tmp_dir', staticmethod(lambda: join(stand.root, 'tmp')))
    monkeypatch.setattr(X2t, 'version', staticmethod(lambda core_dir: VERSION))
    monkeypatch.setattr(X2tTester, 'conversion', fake_conversion)
    monkeypatch.setattr(X2tTester, 'check_x2ttester_exists', lambda self: None)
    monkeypatch.setattr(ResultsHandler, 'run', lambda self, *args, **kwargs: None)
    monkeypatch.setattr(tasks, 'download_core', lambda c, version=None: None)
    monkeypatch.setattr(tasks, 'S3Downloader', lambda *args, **kwargs: SimpleNamespace(download_all=lambda **kw: None))
    monkeypatch.setattr(tasks, 'Telegram', lambda: stand)
    monkeypatch.setattr(x2ttester_report, 'Telegram', lambda: stand)
    monkeypatch.setattr(x2ttester_report, 'datetime', Clock())
    _reset_report_singleton()
    yield stand
    _reset_report_singleton()


def test_errors_only_reports_sent_kept_and_tmp_cleaned(stand):
    tasks.conversion_test.body(None, telegram=True, errors_only=True)

    assert stand.tmp_entries() == [], 'the run tmp reports folder must be deleted'
    assert len(stand.sent) == 1
    sent = stand.sent[0]
    assert sorted(sent) == [f'{VERSION}_errors_only.csv', f'{VERSION}_full.csv']

    processed, full = stand.final_files()
    assert full == f"{splitext(processed)[0]}_full.csv"
    assert sent[f'{VERSION}_errors_only.csv'] == stand.read_final(processed)
    assert sent[f'{VERSION}_full.csv'] == stand.read_final(full), 'the raw report sent to Telegram must stay in reports'
    assert b'<xml/>' in stand.read_final(full) and b'a.docx' in stand.read_final(full)


def test_full_mode_reports_sent_kept_and_tmp_cleaned(stand):
    tasks.conversion_test.body(None, telegram=True, errors_only=False)

    assert stand.tmp_entries() == []
    sent = stand.sent[0]
    assert sorted(sent) == [f'{VERSION}_errors_only.csv', f'{VERSION}_full.zip']

    processed, full_csv, full_zip = stand.final_files()
    name = splitext(processed)[0]
    assert (full_csv, full_zip) == (f"{name}_full.csv", f"{name}_full.zip")
    assert sent[f'{VERSION}_errors_only.csv'] == stand.read_final(processed)
    assert sent[f'{VERSION}_full.zip'] == stand.read_final(full_zip)
    with zipfile.ZipFile(join(stand.final, full_zip)) as archive:
        assert archive.read(f'{VERSION}_full.csv') == stand.read_final(full_csv)
    assert b'b.docx' in stand.read_final(full_csv) and b'b.docx' not in stand.read_final(processed)


def test_missing_report_with_check_error_is_reported(stand, monkeypatch):
    stand.reports_text = [None]
    monkeypatch.setattr(tasks, 'HostInfo', lambda: SimpleNamespace(is_windows=True))

    tasks.conversion_test.body(None, telegram=True, check_error=True)

    assert stand.messages == ['Report not exists, report value = None']
    assert stand.sent == [] and stand.final_files() == [] and stand.tmp_entries() == []


@pytest.fixture
def windows(monkeypatch):
    monkeypatch.setattr(tasks, 'HostInfo', lambda: SimpleNamespace(is_windows=True))


def conversions(report: list) -> list:
    """
    :param report: Rows of a processed report.
    :return: 'file direction exit_code' of every conversion without the summary rows.
    """
    return sorted(f"{row['Input_file']} {row['Direction']} {row['Exit_code'].removesuffix('.0')}"
                  for row in report if row['Input_file'])


def test_exit88_recheck_uses_the_main_report(stand, windows):
    stand.reports_text = [rows('a.docx docx-pdf 88', 'c.docx docx-pdf 89') + TIME, TIME]

    tasks.conversion_test.body(None, check_error=True, errors_only=True)

    assert len(stand.raw) == 2 and dirname(stand.raw[0]) == dirname(stand.raw[1]), 'recheck reports in the run folder'
    assert stand.tmp_entries() == []
    assert conversions(stand.processed()) == ['c.docx docx-pdf 89'], 'a file that passed the recheck is removed'


@pytest.mark.parametrize('rechecks, expected', [
    ([rows('a.docx docx-odt 89') + TIME], ['a.docx docx-odt 89']),
    ([rows('a.docx docx-pdf 89', 'a.docx docx-odt 89') + TIME], ['a.docx docx-odt 89', 'a.docx docx-pdf 89']),
    ([rows('a.docx docx-pdf 88') + TIME, rows('a.docx docx-pdf TIMEOUT') + TIME],
     ['a.docx docx-odt 89', 'a.docx docx-pdf TIMEOUT']),
    ([rows('a.docx docx-pdf 88') + TIME] * 6, ['a.docx docx-odt 89', 'a.docx docx-pdf 88']),
    ([rows('a.docx docx-odt 89')] * 6, ['a.docx docx-odt 89', 'a.docx docx-pdf 88']),
    ([''] * 6, ['a.docx docx-odt 89', 'a.docx docx-pdf 88']),
    ([None] * 6, ['a.docx docx-odt 89', 'a.docx docx-pdf 88']),
], ids=['passed', 'other_code', 'second_recheck', 'always_88', 'interrupted_recheck', 'killed_recheck', 'no_recheck_report'])
def test_exit88_recheck_changes_only_rows_with_88(stand, windows, rechecks, expected):
    stand.reports_text = [rows('a.docx docx-pdf 88', 'a.docx docx-odt 89', 'b.docx docx-pdf 80') + TIME, *rechecks]

    tasks.conversion_test.body(None, telegram=True, check_error=True, errors_only=True)

    assert stand.checked_files == [None] + [['a.docx']] * len(rechecks)
    assert conversions(stand.processed()) == sorted(expected + ['b.docx docx-pdf 80'])


def test_exit88_recheck_keeps_passed_conversions_in_the_full_report(stand, windows):
    main = ['a.docx docx-odt 0', 'a.docx docx-pdf 88', 'b.docx docx-pdf 0', 'c.docx docx-pdf 89']
    stand.reports_text = [rows(*main) + TIME, rows('a.docx docx-pdf 0', 'a.docx docx-odt 0') + TIME]

    tasks.conversion_test.body(None, check_error=True, errors_only=False)

    full, = [name for name in stand.final_files() if name.endswith('_full.csv')]
    assert conversions(stand.read_rows(full)) == [row.replace('88', '0') for row in main]
    assert conversions(stand.processed()) == ['c.docx docx-pdf 89']
    assert [row['BugInfo'] for row in stand.processed()] == ['0', "Errors: ['c.docx']", 'Passed: 2']
    order = [(row['Input_file'], row['Direction'], row['Time']) for row in stand.read_rows(full)]
    assert order == [(*row.split()[:2], f'{time_}.0') for time_, row in enumerate(main, start=1)], 'durations depend on it'


def test_exit88_absent_from_the_full_recheck_report_stays(stand, windows):
    stand.reports_text = [rows('a.docx docx-pdf 88', 'b.docx docx-pdf 0') + TIME] + [TIME] * 6

    tasks.conversion_test.body(None, check_error=True, errors_only=False)

    assert conversions(stand.processed()) == ['a.docx docx-pdf 88']


def test_exit88_of_intermediate_files_stays_in_the_t_format_report(stand, windows):
    stand.reports_text = [rows('a.doct doct-pdf 88') + TIME, TIME]

    tasks.conversion_test.body(None, check_error=True, errors_only=True, t_format=True)

    assert conversions(stand.processed()) == ['a.doct doct-pdf 88']


def test_merged_report_keeps_bug_info_of_every_conversion(stand):
    # More rows than directions: otherwise the summary row gets the free index of a removed 'Time:' row.
    stand.reports_text = [rows(*[f'{i}.docx docx-pdf 89' for i in range(20)]) + TIME] * 20

    tasks.make_files.body(None)

    bug_info = [row['BugInfo'] for row in stand.processed()]
    assert bug_info[:-1] == ['0'] * 20 * len(stand.raw)
    assert bug_info[-1].startswith("Errors: ['0.docx', ")


def test_run_without_errors(stand):
    stand.reports_text = [TIME]

    tasks.conversion_test.body(None, telegram=True, errors_only=True)

    assert conversions(stand.processed()) == [] and len(stand.sent) == 1


@pytest.mark.parametrize('direction', ['docx-pdf', None], ids=['direction', 'extension_json'])
def test_make_files_full_keeps_reports_of_both_passes(stand, direction):
    tasks.make_files.body(None, direction=direction, full=True, telegram=True)

    assert stand.tmp_entries() == []
    files = stand.final_files()
    processed = [name for name in files if not name.endswith('_full.csv')]
    assert len(processed) == 2, f'both passes must be processed: {files}'
    assert files == sorted(processed + [f"{splitext(name)[0]}_full.csv" for name in processed])
    assert len(stand.sent) == 1 and stand.sent[0][f'{VERSION}_full.csv'] == stand.read_final(files[-1])


def test_failed_processing_keeps_the_raw_report(stand):
    stand.tg_fail = True

    with pytest.raises(ConnectionError):
        tasks.conversion_test.body(None, telegram=True, errors_only=True)

    assert all(exists(path) for path in stand.raw), 'the raw report stays until the old tmp reports sweep'
    assert len(stand.final_files()) == 2


def test_old_tmp_reports_are_swept_fresh_kept(stand):
    old = time.time() - X2ttesterTestConfig.TMP_REPORTS_TTL - 60
    os.makedirs(join(stand.tmp_reports, '4242'))
    for path in (join(stand.tmp_reports, '111_1_1_2026_1_1_1.csv'), join(stand.tmp_reports, '4242', '4243.csv')):
        open(path, 'w').close()
        os.utime(path, (old, old))
    os.utime(join(stand.tmp_reports, '4242'), (old, old))
    open(join(stand.tmp_reports, '222_14_12_2026_1_1_1.csv'), 'w').close()

    config = X2ttesterTestConfig()

    assert sorted(stand.tmp_entries()) == sorted(['222_14_12_2026_1_1_1.csv', basename(config.tmp_reports_dir)])
