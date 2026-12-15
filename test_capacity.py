from types import SimpleNamespace
import unittest

from scheduler import remaining_capacity_through_deadline
from services.scenario_service import ScenarioInput, _build_staffing_days


class CapacityParity(unittest.TestCase):
    def test_productive_hours(self):
        settings = SimpleNamespace(current_day=1, target_end_day=20,
                                   productive_hours_per_staff_per_day=6)
        for staff, expected in [(4, 480), (5, 600)]:
            scenario = ScenarioInput(settings, [], cleaning_staff_by_day={
                day: staff for day in range(1, 21)
            })
            hours = remaining_capacity_through_deadline(
                _build_staffing_days(scenario), settings)
            self.assertEqual(hours, expected)
