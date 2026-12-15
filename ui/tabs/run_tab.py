from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QPushButton, QLabel, QSpinBox, QHBoxLayout
)

from services.scenario_service import ScenarioInput, run_scenario


class RunTab(QWidget):
    def __init__(self, get_rooms_callback, get_settings_callback):
        super().__init__()

        self.get_rooms = get_rooms_callback
        self.get_settings = get_settings_callback

        layout = QVBoxLayout()

        # --- STAFF INPUT ---
        staff_row = QHBoxLayout()

        self.staff_input = QSpinBox()
        self.staff_input.setMinimum(1)
        self.staff_input.setMaximum(100)

        staff_row.addWidget(QLabel("Cleaning Staff:"))
        staff_row.addWidget(self.staff_input)

        layout.addLayout(staff_row)

        # --- RUN BUTTON ---
        self.run_button = QPushButton("Run Schedule")
        self.run_button.clicked.connect(self.run_clicked)
        layout.addWidget(self.run_button)

        # --- RESULT SUMMARY ---
        self.result_label = QLabel("No run yet")
        layout.addWidget(self.result_label)

        self.setLayout(layout)

    def run_clicked(self):
        rooms = self.get_rooms()

        staff = self.staff_input.value()

        settings = self.get_settings()
        scenario = ScenarioInput(
            settings=settings,
            rooms=rooms,
            cleaning_staff_by_day={
                day: staff for day in range(settings.current_day, settings.target_end_day + 1)
            },
        )

        result = run_scenario(scenario)

        self.result_label.setText(
            f"Finish Day: {result.finish_day} | Deadline Met: {result.met_deadline}"
        )