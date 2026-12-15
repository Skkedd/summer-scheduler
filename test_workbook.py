import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from exporter import export_result_workbook
from models import Room, ScheduleSettings
from services.scenario_service import ScenarioInput, run_scenario, _build_staffing_days
from scheduler import remaining_capacity_through_deadline


class SyntheticExport(unittest.TestCase):
    def test_service_export(self):
        settings = ScheduleSettings('Fixture', 20, 8, .5, .5, .5, .5, 6, 1,
                                    True, False, False, False, False,
                                    100, 100, 100, 100, 100, 100, 1, 0)
        room = Room('Fixture', 1, 'A', 'West', 'ExampleRoom', 1, 600, 0,
                    0, 600, 'Office', 1, True, False, False, False, False)
        scenario = ScenarioInput(settings, [room],
                                 cleaning_staff_by_day=dict.fromkeys(range(1, 21), 4),
                                 absences_by_day={1: 2}, outside_help_by_day={2: 1})
        self.assertEqual(remaining_capacity_through_deadline(
            _build_staffing_days(scenario), settings), 474)
        result = run_scenario(scenario)
        self.assertTrue(result.met_deadline)
        self.assertEqual(result.finish_day, 1)
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'fixture.xlsx'
            export_result_workbook(result, settings, str(path))
            book = load_workbook(path, read_only=True)
            try:
                self.assertTrue(any('ExampleRoom' in str(row) for sheet in book
                                    for row in sheet.values))
            finally:
                book.close()
