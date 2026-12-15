import unittest
from datetime import date
from types import SimpleNamespace
import tkinter as tk

import app


class AnalyticsRegressionTests(unittest.TestCase):
    def test_protocol_completion_statistics_counts_statuses(self):
        protocols = [
            {
                "id": 1,
                "number": "10",
                "date": "01.02.2026",
                "parsed_date": date(2026, 2, 1),
                "snapshot": {
                    "basis_tasks": [
                        {"status": "Выполнено"},
                        {"status": "В работе"},
                        {"status": "Выполнено\nНовый срок:\n05.02.2026"},
                    ]
                },
            }
        ]

        self.assertEqual(
            app._analytics_protocol_completion_statistics(protocols),
            [("10", "01.02.2026", 3, 2, "66.7%")],
        )

    def test_last_protocol_period_selects_only_latest_protocol(self):
        protocols = [
            {
                "id": 1,
                "number": "1",
                "date": "01.01.2026",
                "parsed_date": date(2026, 1, 1),
            },
            {
                "id": 2,
                "number": "2",
                "date": "02.01.2026",
                "parsed_date": date(2026, 2, 1),
            },
        ]

        selected, _description = app._analytics_protocols_for_period(
            protocols,
            "По последнему протоколу",
            date(2026, 2, 10),
        )

        self.assertEqual([protocol["id"] for protocol in selected], [2])


class ClaimRegressionTests(unittest.TestCase):
    def test_multiple_contracts_use_latest_contract_date_for_absence_fine(self):
        settings = {
            "fine_meeting_absence": "100",
            "fine_meeting_absence_adjusted": "1",
            "fine_meeting_absence_effective_date": "01.01.2026",
            "fine_meeting_absence_previous": "50",
        }
        contracts = [
            {"date": "01.12.2025"},
            {"date": "01.02.2026"},
        ]

        self.assertEqual(
            app._calculate_claim_absence_fine(
                settings,
                contracts,
                ["Протокол №1 от 10.02.2026"],
            ),
            "100 (сто) рублей 00 копеек",
        )

    def test_multiple_contract_sentence_has_plural_verb(self):
        contracts = [
            {"number": "1", "date": "01.01.2026", "subject": "Работы"},
            {"number": "2", "date": "02.01.2026", "subject": "Оборудование"},
        ]

        self.assertEqual(
            app._format_claim_contract_sentence(contracts),
            "заключены договоры подряда №1 от 01.01.2026 (Работы) и "
            "№2 от 02.01.2026 (Оборудование)",
        )


class ProtocolDraftRegressionTests(unittest.TestCase):
    def test_empty_form_does_not_create_draft(self):
        draft = {
            "general": {},
            "basis_tasks": [],
            "current_tasks": [
                {
                    "content": "",
                    "organization": "",
                    "responsible": "",
                    "due_date": "",
                    "contract": "",
                    "next_meeting": False,
                }
            ],
            "appendix_tasks": [
                {
                    "content": "",
                    "all_contractors": False,
                    "selected_contractors": [],
                    "responsible_by_contractor": {},
                }
            ],
        }

        self.assertFalse(app.FieldNoteApp._protocol_draft_has_data(None, draft))

    def test_filled_form_creates_draft(self):
        draft = {
            "general": {"protocol_number": "42"},
            "basis_tasks": [],
            "current_tasks": [
                {
                    "content": "Поручение",
                    "organization": "",
                    "responsible": "",
                    "due_date": "",
                    "contract": "",
                    "next_meeting": False,
                }
            ],
            "appendix_tasks": [],
        }

        self.assertTrue(app.FieldNoteApp._protocol_draft_has_data(None, draft))

    def test_contractor_tab_widget_is_not_treated_as_protocol_widget(self):
        root = tk.Tk()
        root.withdraw()
        protocol_frames = [
            tk.Frame(root)
            for _index in range(6)
        ]
        window = SimpleNamespace(
            protocol_step_one=protocol_frames[0],
            protocol_step_basis_tasks=protocol_frames[1],
            protocol_step_two=protocol_frames[2],
            protocol_step_appendix=protocol_frames[3],
            protocol_step_three=protocol_frames[4],
            protocol_step_preview=protocol_frames[5],
        )
        contractor_tab = tk.Label(root, text="Список подрядчиков")
        try:
            self.assertFalse(
                app.FieldNoteApp._is_protocol_draft_widget(
                    window,
                    contractor_tab,
                )
            )
        finally:
            root.destroy()


class AnalyticsLegendRegressionTests(unittest.TestCase):
    def test_pdf_legend_count_is_below_status_label(self):
        label_y, count_y = app._analytics_pie_legend_positions(250, 0)

        self.assertLess(count_y, label_y)
        self.assertEqual(label_y - count_y, 13)

    def test_pie_legend_rows_are_compact(self):
        first_label, _count_y = app._analytics_pie_legend_positions(250, 0)
        second_label, _count_y = app._analytics_pie_legend_positions(250, 1)

        self.assertEqual(first_label - second_label, 42)


if __name__ == "__main__":
    unittest.main()
