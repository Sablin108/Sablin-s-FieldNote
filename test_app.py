import sqlite3
import unittest
from contextlib import closing
from datetime import date
from pathlib import Path
import tempfile
from types import SimpleNamespace
import tkinter as tk
from unittest.mock import Mock, patch

import app


class IntegrationConnectionRegressionTests(unittest.TestCase):
    def test_windows_ssl_context_uses_system_certificate_store(self):
        fake_truststore = SimpleNamespace(inject_into_ssl=lambda: None)
        fake_context = SimpleNamespace()

        with patch.object(app.sys, "platform", "win32"), patch.object(
            app,
            "truststore",
            fake_truststore,
        ), patch.object(
            app.ssl,
            "create_default_context",
            return_value=fake_context,
        ) as create_context:
            context = app._create_url_ssl_context()

        self.assertIs(context, fake_context)
        create_context.assert_called_once_with()

    def test_ssl_context_falls_back_to_certifi(self):
        fake_context = SimpleNamespace(load_verify_locations=Mock())

        with patch.object(app.sys, "platform", "linux"), patch.object(
            app,
            "truststore",
            None,
        ), patch.object(
            app.ssl,
            "create_default_context",
            return_value=fake_context,
        ):
            context = app._create_url_ssl_context()

        self.assertIs(context, fake_context)
        fake_context.load_verify_locations.assert_called_once_with(
            cafile=app.certifi.where()
        )

    def test_windows_ssl_context_without_truststore_uses_system_defaults(self):
        fake_context = SimpleNamespace()

        with patch.object(app.sys, "platform", "win32"), patch.object(
            app,
            "truststore",
            None,
        ), patch.object(
            app.ssl,
            "create_default_context",
            return_value=fake_context,
        ) as create_context:
            context = app._create_url_ssl_context()

        self.assertIs(context, fake_context)
        create_context.assert_called_once_with()

    def test_director_full_name_is_formatted_in_dative_with_initials(self):
        self.assertEqual(
            app._format_claim_director_full_name_dative(
                "Иванов Иван Иванович"
            ),
            "Иванову И.И.",
        )
        self.assertEqual(
            app._format_claim_director_full_name_dative(
                "Иванова Анна Ивановна"
            ),
            "Ивановой А.И.",
        )

    def test_dadata_connection_error_includes_underlying_reason(self):
        with patch.object(
            app.request,
            "urlopen",
            side_effect=app.error.URLError("certificate verify failed"),
        ):
            status, message = app._fetch_dadata_response(None)

        self.assertEqual(status, "request_error")
        self.assertIn("certificate verify failed", message)
        self.assertIn("прокси и брандмауэра", message)

    def test_dns_connection_error_has_specific_guidance(self):
        message = app._connection_error_message(
            "Dadata",
            app.error.URLError("[Errno 11001] getaddrinfo failed"),
        )

        self.assertIn("не удалось определить адрес сервера через DNS", message)
        self.assertIn("DNS-настройки Windows", message)
        self.assertIn("Kaspersky", message)
        self.assertIn("suggestions.dadata.ru", message)
        self.assertIn("api.telegram.org", message)
        self.assertIn("11001", message)

    def test_timeout_connection_error_has_network_filter_guidance(self):
        message = app._connection_error_message(
            "Telegram",
            TimeoutError("timed out"),
        )

        self.assertIn("истекло время ожидания", message)
        self.assertIn("Kaspersky", message)
        self.assertIn("VPN", message)
        self.assertIn("прокси", message)

    def test_telegram_connection_error_redacts_bot_token(self):
        bot_token = "123456:secret-token"
        with patch.object(
            app.request,
            "urlopen",
            side_effect=app.error.URLError(
                f"connection failed for {bot_token}"
            ),
        ):
            status, message = app._telegram_api_request(
                bot_token,
                "sendMessage",
                b"",
                "application/json",
            )

        self.assertEqual(status, "error")
        self.assertNotIn(bot_token, message)
        self.assertIn("[скрыт]", message)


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
    def test_batch_claim_uses_task_date_when_database_date_is_missing(self):
        settings = {
            "fine_task_delay": "150",
            "fine_task_delay_adjusted": "1",
            "fine_task_delay_effective_date": "01.01.2026",
            "fine_task_delay_previous": "100",
        }

        amount = app._calculate_claim_fine(
            settings,
            [{"number": "2", "date": ""}],
            [
                {
                    "contract": "Договор №2 от 15.03.2025",
                    "count": 1,
                }
            ],
        )

        self.assertEqual(amount, "100 (сто) рублей 00 копеек")

    def test_batch_claim_with_both_bases_uses_task_date_for_adjusted_fines(self):
        protocol = {
            "id": 1,
            "number": "10",
            "date": "01.02.2026",
            "snapshot": {
                "absent_organizations": ["Подрядчик А"],
                "basis_tasks": [
                    {
                        "index": 1,
                        "organization": "Подрядчик А",
                        "content": "Выполнить работу",
                        "due_date": "01.02.2026",
                        "status": "Не выполнено",
                        "contract": "Договор №2 от 15.03.2025",
                    }
                ],
            },
        }
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            database_path = root / "claims.db"
            template_path = root / "template.docx"
            with closing(sqlite3.connect(database_path)) as connection:
                connection.execute(
                    "CREATE TABLE object_settings (key TEXT, value TEXT)"
                )
                connection.executemany(
                    "INSERT INTO object_settings (key, value) VALUES (?, ?)",
                    [
                        ("fine_task_delay", "150"),
                        ("fine_task_delay_adjusted", "1"),
                        ("fine_task_delay_effective_date", "01.01.2026"),
                        ("fine_task_delay_previous", "100"),
                        ("fine_meeting_absence", "60"),
                        ("fine_meeting_absence_adjusted", "1"),
                        (
                            "fine_meeting_absence_effective_date",
                            "01.01.2026",
                        ),
                        ("fine_meeting_absence_previous", "40"),
                    ],
                )
                connection.execute(
                    """
                    CREATE TABLE contractors (
                        id INTEGER PRIMARY KEY,
                        organization_name TEXT,
                        inn TEXT,
                        email TEXT,
                        legal_address TEXT,
                        director_position TEXT
                    )
                    """
                )
                connection.execute(
                    """
                    INSERT INTO contractors (
                        organization_name, inn, email, legal_address,
                        director_position
                    )
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    ("Подрядчик А", "", "", "", ""),
                )
                connection.commit()

            template = app.Document()
            template.add_paragraph("{{claim_fine_amount}}")
            template.add_paragraph("{{absence_fine_amount}}")
            template.add_paragraph("{{absence_fine_rate}}")
            template.save(template_path)

            with patch.object(app, "DB_PATH", database_path):
                document = app._build_contractor_claim_document(
                    "Подрядчик А",
                    [protocol],
                    include_absence=True,
                    include_nonperformance=True,
                    selected_contracts=[],
                    template_path=template_path,
                )

        rendered_text = "\n".join(
            paragraph.text for paragraph in document.paragraphs
        )
        self.assertIn("100 (сто) рублей 00 копеек", rendered_text)
        self.assertIn("40 (сорок) рублей 00 копеек", rendered_text)

    def test_license_acceptance_marker_is_persistent_outside_database(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            marker_path = Path(temporary_directory) / "license-accepted"
            with patch.object(app, "LICENSE_ACCEPTANCE_PATH", marker_path):
                app.FieldNoteApp._save_license_acceptance()
                accepted = app.FieldNoteApp._license_accepted(
                    SimpleNamespace()
                )
                marker_value = marker_path.read_text(encoding="utf-8")

        self.assertTrue(accepted)
        self.assertEqual(marker_value, "accepted")

    def test_legacy_license_marker_does_not_skip_current_version_prompt(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            legacy_marker = root / "Sablin's FieldNote.license-accepted"
            current_marker = (
                root / f"Sablin's FieldNote.license-accepted-{app.APP_VERSION}"
            )
            legacy_marker.write_text("accepted", encoding="utf-8")

            with patch.object(
                app,
                "LICENSE_ACCEPTANCE_PATH",
                current_marker,
            ):
                accepted = app.FieldNoteApp._license_accepted(
                    SimpleNamespace(_load_setting=lambda _key: None)
                )

        self.assertFalse(accepted)

    def test_batch_claim_builder_renders_contractor_and_relevant_protocol(self):
        protocol = {
            "id": 1,
            "number": "10",
            "date": "01.02.2026",
            "snapshot": {
                "absent_organizations": ["Подрядчик А"],
                "basis_tasks": [],
            },
        }
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            database_path = root / "claims.db"
            template_path = root / "template.docx"
            with closing(sqlite3.connect(database_path)) as connection:
                connection.execute(
                    "CREATE TABLE object_settings (key TEXT, value TEXT)"
                )
                connection.executemany(
                    "INSERT INTO object_settings (key, value) VALUES (?, ?)",
                    [
                        ("fine_meeting_absence", "100"),
                        ("fine_meeting_absence_adjusted", "0"),
                    ],
                )
                connection.execute(
                    """
                    CREATE TABLE contractors (
                        id INTEGER PRIMARY KEY,
                        organization_name TEXT,
                        inn TEXT,
                        email TEXT,
                        legal_address TEXT,
                        director_position TEXT,
                        director_full_name TEXT
                    )
                    """
                )
                connection.execute(
                    """
                    INSERT INTO contractors (
                        organization_name, inn, email, legal_address,
                        director_position, director_full_name
                    )
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        "Подрядчик А",
                        "1234567890",
                        "a@example.test",
                        "Адрес",
                        "Директор",
                        "Иванов Иван Иванович",
                    ),
                )
                connection.commit()

            template = app.Document()
            template.add_paragraph("{{contractor_name}}")
            template.add_paragraph(
                "{{contractor_director_full_name_dative}}"
            )
            template.add_paragraph("{{protocol_numbers}}")
            template.add_paragraph("{{absence_details}}")
            template.save(template_path)

            with patch.object(app, "DB_PATH", database_path):
                document = app._build_contractor_claim_document(
                    "Подрядчик А",
                    [protocol],
                    include_absence=True,
                    include_nonperformance=False,
                    selected_contracts=[],
                    template_path=template_path,
                )

        rendered_text = "\n".join(
            paragraph.text for paragraph in document.paragraphs
        )
        self.assertIn("Подрядчик А", rendered_text)
        self.assertIn("Иванову И.И.", rendered_text)
        self.assertIn("№10", rendered_text)
        self.assertIn("подрядчик отсутствовал", rendered_text)

    def test_task_only_claim_does_not_require_absence_contract_date(self):
        protocol = {
            "id": 1,
            "number": "10",
            "date": "01.02.2026",
            "snapshot": {
                "absent_organizations": [],
                "basis_tasks": [
                    {
                        "index": 1,
                        "organization": "Подрядчик А",
                        "content": "Выполнить работу",
                        "due_date": "01.02.2026",
                        "status": "Не выполнено",
                        "contract": "Договор №2",
                    }
                ],
            },
        }
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            database_path = root / "claims.db"
            template_path = root / "template.docx"
            with closing(sqlite3.connect(database_path)) as connection:
                connection.execute(
                    "CREATE TABLE object_settings (key TEXT, value TEXT)"
                )
                connection.executemany(
                    "INSERT INTO object_settings (key, value) VALUES (?, ?)",
                    [
                        ("fine_task_delay", "150"),
                        ("fine_task_delay_adjusted", "0"),
                        ("fine_meeting_absence", "60"),
                        ("fine_meeting_absence_adjusted", "1"),
                        (
                            "fine_meeting_absence_effective_date",
                            "01.01.2026",
                        ),
                        ("fine_meeting_absence_previous", "40"),
                    ],
                )
                connection.execute(
                    """
                    CREATE TABLE contractors (
                        id INTEGER PRIMARY KEY,
                        organization_name TEXT,
                        inn TEXT,
                        email TEXT,
                        legal_address TEXT,
                        director_position TEXT
                    )
                    """
                )
                connection.execute(
                    """
                    INSERT INTO contractors (organization_name)
                    VALUES (?)
                    """,
                    ("Подрядчик А",),
                )
                connection.commit()

            template = app.Document()
            template.add_paragraph("{{absence_fine_rate}}")
            template.add_paragraph("{{claim_fine_amount}}")
            template.save(template_path)

            with patch.object(app, "DB_PATH", database_path):
                document = app._build_contractor_claim_document(
                    "Подрядчик А",
                    [protocol],
                    include_absence=True,
                    include_nonperformance=True,
                    selected_contracts=[],
                    template_path=template_path,
                )

        rendered_text = "\n".join(
            paragraph.text for paragraph in document.paragraphs
        )
        self.assertEqual(document.paragraphs[0].text, "")
        self.assertIn("150 (сто пятьдесят) рублей 00 копеек", rendered_text)

    def test_batch_claim_output_paths_are_safe_and_do_not_overwrite(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            output_dir = Path(temporary_directory)
            reserved_names = set()
            first_path = app._claim_batch_output_path(
                output_dir,
                "ООО / подрядчик",
                reserved_names,
            )
            first_path.touch()
            second_path = app._claim_batch_output_path(
                output_dir,
                "ООО / подрядчик",
                reserved_names,
            )

        self.assertNotEqual(first_path, second_path)
        self.assertIn("(2)", second_path.stem)
        self.assertNotIn("/", first_path.name)

    def test_batch_claim_targets_only_include_matching_incidents(self):
        protocols = [
            {
                "id": 1,
                "number": "10",
                "date": "01.02.2026",
                "snapshot": {
                    "absent_organizations": ["Отсутствовал"],
                    "basis_tasks": [
                        {
                            "organization": "Не выполнил",
                            "content": "Поручение",
                            "status": "Не выполнено",
                            "due_date": "01.02.2026",
                            "contract": "№2 от 01.01.2026",
                        },
                        {
                            "organization": "Выполнил",
                            "content": "Поручение",
                            "status": "Выполнено",
                            "due_date": "01.02.2026",
                            "contract": "№3 от 01.01.2026",
                        },
                    ],
                },
            },
            {
                "id": 2,
                "number": "11",
                "date": "02.02.2026",
                "snapshot": {
                    "absent_organizations": [],
                    "basis_tasks": [],
                },
            },
        ]

        targets = app._claim_batch_targets(
            protocols,
            ["Отсутствовал", "Не выполнил", "Выполнил"],
            include_absence=True,
            include_nonperformance=True,
        )

        self.assertEqual(
            [
                (
                    target["contractor_name"],
                    [protocol["number"] for protocol in target["protocols"]],
                )
                for target in targets
            ],
            [("Отсутствовал", ["10"]), ("Не выполнил", ["10"])],
        )

    def test_batch_claim_options_exclude_our_organizations_from_history(self):
        self.assertEqual(
            app._claim_available_contractor_names(
                [
                    'ООО СК "КОНТИНЕНТ"',
                    "Подрядчик А",
                    'ооо ск "континент"',
                ],
                [' ООО СК "Континент" '],
            ),
            ("Подрядчик А",),
        )

    def test_batch_claim_contracts_use_task_contracts_unless_absent(self):
        contracts = [
            {"number": "1", "date": "01.01.2025", "subject": "Общий договор"},
            {"number": "2", "date": "01.02.2025", "subject": "Работы"},
        ]
        unfulfilled_items = [{"contract": "№2 от 01.02.2025"}]

        self.assertEqual(
            app._claim_batch_contracts(
                contracts,
                unfulfilled_items,
                [],
            ),
            [contracts[1]],
        )
        self.assertEqual(
            app._claim_batch_contracts(
                contracts,
                unfulfilled_items,
                ["Протокол №10 от 01.03.2025"],
            ),
            contracts,
        )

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
    def test_app_version_is_1_0_3(self):
        self.assertEqual(app.APP_VERSION, "1.0.3")

    def test_preview_basis_tasks_follow_selected_sort_mode(self):
        class Value:
            def get(self):
                return "По убыванию количества задач"

        window = SimpleNamespace(
            protocol_task_sort_var=Value(),
            _contractor_sort_key=lambda item: (
                item[0],
                "",
                str(item[2]).casefold(),
            ),
        )
        tasks = [
            {"organization": "ООО «Альфа»"},
            {"organization": "ООО «Бета»"},
            {"organization": "ООО «Альфа»"},
        ]
        sorted_tasks = app.FieldNoteApp._sort_protocol_task_dicts(
            window,
            tasks,
        )
        self.assertEqual(
            [task["organization"] for task in sorted_tasks],
            ["ООО «Альфа»", "ООО «Альфа»", "ООО «Бета»"],
        )

    def test_manual_basis_rows_support_organization_sorting(self):
        class Value:
            def __init__(self, value):
                self.value = value

            def get(self):
                return self.value

        row_b = {"organization_var": Value("ООО «Бета»")}
        row_a = {"organization_var": Value("ООО «Альфа»")}
        window = SimpleNamespace(
            protocol_task_sort_var=Value("По алфавитному порядку"),
            _contractor_sort_key=lambda item: (
                item[0],
                "",
                str(item[2]).casefold(),
            ),
        )
        sorted_rows = app.FieldNoteApp._sort_protocol_items(
            window,
            [row_b, row_a],
            app.FieldNoteApp._get_protocol_basis_row_organization,
        )
        self.assertIs(sorted_rows[0], row_a)

    def test_previous_basis_details_show_status_and_previous_new_due_date(self):
        details = app._protocol_basis_previous_details(
            {
                "previous_status": "Не выполнено",
                "previous_due_date": "20.05.2026",
            }
        )
        self.assertEqual(
            details,
            "(ранее: Не выполнено; Новый срок: 20.05.2026)",
        )

    def test_previous_basis_details_support_old_saved_tasks(self):
        details = app._protocol_basis_previous_details(
            {
                "previous_status": "В работе",
                "initial_due_date": "12.05.2026",
                "due_date": "20.05.2026",
            }
        )
        self.assertEqual(
            details,
            "(ранее: В работе; Новый срок: 20.05.2026)",
        )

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

    def test_default_form_values_do_not_create_draft(self):
        draft = {
            "general": {
                "protocol_number": "",
                "protocol_date": "",
                "next_meeting_date": "",
                "meeting_hour": "09",
                "meeting_minute": "00",
                "today": True,
                "manual_basis": True,
                "previous_number": "",
                "previous_date": "",
                "task_sort": "По алфавитному порядку",
            },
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
            "absent_organizations": [],
            "current_snapshot": None,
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

    def test_license_marker_is_created_in_missing_parent_directory(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            marker_path = (
                Path(temporary_directory)
                / "nested"
                / "Sablin's FieldNote.license-accepted"
            )
            with patch.object(app, "LICENSE_ACCEPTANCE_PATH", marker_path):
                app.FieldNoteApp._save_license_acceptance()
                self.assertTrue(marker_path.is_file())
                self.assertEqual(
                    marker_path.read_text(encoding="utf-8"),
                    "accepted",
                )

    def test_database_license_setting_does_not_skip_current_marker(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            marker_path = Path(temporary_directory) / "license-accepted"
            with patch.object(app, "LICENSE_ACCEPTANCE_PATH", marker_path):
                accepted = app.FieldNoteApp._license_accepted(
                    SimpleNamespace(
                        _load_setting=lambda _key: "true",
                    )
                )
        self.assertFalse(accepted)

    def test_basis_task_column_widths_fill_available_canvas(self):
        widths = app._basis_task_column_widths(
            1500,
            (1, 4, 3, 2, 2, 3),
        )
        self.assertEqual(sum(widths), 1500)
        self.assertGreater(widths[1], widths[2])
        self.assertEqual(
            len(widths),
            6,
        )

    def test_acknowledgments_fill_missing_authority_and_deduplicate_name(self):
        window = SimpleNamespace(
            protocol_organizations={
                "ООО «Тест»": {
                    "authority_documents": {
                        "Иванов Иван Иванович": "Устав",
                    },
                },
            },
            _contractor_sort_key=lambda item: (
                item[0],
                "",
                str(item[2]).casefold(),
            ),
            _format_protocol_authority=(
                app.FieldNoteApp._format_protocol_authority
            ),
            _format_protocol_initials=(
                app.FieldNoteApp._format_protocol_initials
            ),
        )
        acknowledgments = app.FieldNoteApp._get_protocol_acknowledgments(
            window,
            [
                {
                    "organization": "ООО «Тест»",
                    "responsible_person": "Иванов Иван Иванович",
                    "authority_document": "",
                },
                {
                    "organization": "ООО «Тест»",
                    "responsible_person": "Иванов Иван Иванович",
                    "authority_document": "Устав",
                },
            ],
        )
        self.assertEqual(len(acknowledgments), 1)
        self.assertEqual(len(acknowledgments[0]["signatories"]), 1)
        self.assertIn(
            "(Действующий на основании Устава)",
            acknowledgments[0]["signatories"][0],
        )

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
