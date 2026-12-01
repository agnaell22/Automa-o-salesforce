import csv
import json
import tempfile
import unittest
import zipfile
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import Workbook
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    ElementNotInteractableException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.keys import Keys

import automacao
from interface import (
    APP_EXECUTABLE_NAME,
    AutomationApp,
    _install_packaged_app,
    build_cli_args,
)
from automacao import (
    DEFAULT_WHATSAPP_GROUP,
    LEGACY_REPORT_FIELDS,
    REPORT_FIELDS,
    comparar_status,
    load_note_metadata,
    load_notes,
    normalize_note,
    parse_args,
    prepare_report,
    read_existing_report,
    select_notes_to_process,
    write_note_descriptions,
    write_report,
)
from salesforce import (
    ResultadoNota,
    _SearchStaleError,
    _abrir_compromisso_servico,
    _abrir_aba_relacionados,
    _baixar_arquivos_relacionados,
    _compromissos_relacionados,
    _extract_downloaded_images,
    _fechar_aba_registro_ativa,
    _fechar_modal_arquivos,
    _click_files_download_button,
    _matching_work_order_result,
    _no_work_order_results_visible,
    _processar_nota,
    _aguardar_status_wfm,
    _status_compromisso_relacionado,
    _select_and_download_modal_images,
    _visible_search_button,
    _visible_search_box,
    _work_order_search_result,
    _wait_for_stable_search_box,
    _buscar_ordem,
    consultar_notas,
    criar_navegador,
    _ler_status_wfm,
    _ler_valor_campo,
)
from whatsapp import (
    _note_message,
    _note_fingerprint,
    _find_file_input,
    _click_attachment_button,
    _click_media_menu_item,
    _document_message_states,
    _document_send_timeout,
    _media_caption_box,
    _media_dialog,
    _media_message_states,
    _normalized_group_text,
    _open_group,
    _wait_for_document_sent,
    _wait_for_media_sent,
    _send_button,
    _send_media,
    _send_images_with_caption,
    _xpath_literal,
    create_responses_archive,
    enviar_respostas,
    media_delivery_progress,
)


class InterfaceTests(unittest.TestCase):
    def test_installs_executable_sources_and_desktop_shortcut(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            executable = root / "download" / APP_EXECUTABLE_NAME
            executable.parent.mkdir()
            executable.write_bytes(b"packaged executable")
            source_directory = root / "bundle" / "source"
            source_directory.mkdir(parents=True)
            for filename in ("automacao.py", "interface.py", "salesforce.py", "whatsapp.py"):
                (source_directory / filename).write_text(
                    f"# {filename}",
                    encoding="utf-8",
                )
            install_directory = root / "LocalAppData" / "app"

            with (
                patch("interface._create_desktop_shortcut") as create_shortcut,
                patch("interface.subprocess.Popen") as launch,
            ):
                installed = _install_packaged_app(
                    executable,
                    install_directory,
                    source_directory,
                )

                self.assertTrue(installed)
                installed_executable = install_directory / APP_EXECUTABLE_NAME
                self.assertEqual(
                    installed_executable.read_bytes(),
                    b"packaged executable",
                )
                for filename in (
                    "automacao.py",
                    "interface.py",
                    "salesforce.py",
                    "whatsapp.py",
                ):
                    self.assertTrue(
                        (install_directory / "source" / filename).is_file()
                    )
                create_shortcut.assert_called_once_with(
                    installed_executable,
                    install_directory,
                )
                launch.assert_called_once_with(
                    [str(installed_executable)],
                    cwd=install_directory,
                )

    def test_does_not_reinstall_when_running_from_install_location(self):
        with tempfile.TemporaryDirectory() as directory:
            install_directory = Path(directory)
            executable = install_directory / APP_EXECUTABLE_NAME
            executable.touch()

            with (
                patch("interface._create_desktop_shortcut") as create_shortcut,
                patch("interface.subprocess.Popen") as launch,
            ):
                installed = _install_packaged_app(
                    executable,
                    install_directory,
                    install_directory / "missing-source",
                )

        self.assertFalse(installed)
        create_shortcut.assert_not_called()
        launch.assert_not_called()

    def test_progress_counters_show_remaining_work(self):
        app = SimpleNamespace(
            salesforce_progress_var=Mock(),
            whatsapp_progress_var=Mock(),
        )

        AutomationApp._update_progress(
            app,
            {
                "salesforce_done": 294,
                "salesforce_total": 807,
                "whatsapp_sent": 211,
                "whatsapp_total": 220,
            },
        )

        app.salesforce_progress_var.set.assert_called_once_with(
            "Salesforce: 294/807 concluídas; faltam consultar/reprocessar 513."
        )
        app.whatsapp_progress_var.set.assert_called_once_with(
            "WhatsApp: 211/220 enviadas e confirmadas; faltam 9."
        )

    def test_builds_arguments_with_custom_whatsapp_group(self):
        args = build_cli_args(
            "C:\\dados\\notas.xlsx",
            "C:\\dados\\Respostas",
            "Grupo de teste",
            "Notas",
            "Nota",
            "8",
            consult_salesforce=True,
            send_whatsapp=True,
        )

        self.assertEqual(
            args,
            [
                "--planilha",
                "C:\\dados\\notas.xlsx",
                "--aba",
                "Notas",
                "--coluna",
                "Nota",
                "--saida",
                "C:\\dados\\Respostas",
                "--consultar-salesforce",
                "--limite",
                "8",
                "--enviar-whatsapp",
                "--grupo-whatsapp",
                "Grupo de teste",
            ],
        )

    def test_can_run_without_salesforce_or_whatsapp(self):
        args = build_cli_args(
            "notas.xlsx",
            "Respostas",
            "",
            "Notas",
            "Nota",
            "1",
            consult_salesforce=False,
            send_whatsapp=False,
        )

        self.assertNotIn("--consultar-salesforce", args)
        self.assertNotIn("--enviar-whatsapp", args)
        self.assertNotIn("--grupo-whatsapp", args)


class NormalizeNoteTests(unittest.TestCase):
    def test_normalizes_integer_and_integral_float(self):
        self.assertEqual(normalize_note(12345, 2), "12345")
        self.assertEqual(normalize_note(12345.0, 2), "12345")

    def test_trims_text_and_ignores_blank_values(self):
        self.assertEqual(normalize_note(" 00123 ", 2), "00123")
        self.assertIsNone(normalize_note(" ", 2))
        self.assertIsNone(normalize_note(None, 2))

    def test_rejects_invalid_numbers(self):
        with self.assertRaises(ValueError):
            normalize_note(12.5, 2)
        with self.assertRaises(ValueError):
            normalize_note(True, 2)
        with self.assertRaisesRegex(ValueError, "somente algarismos"):
            normalize_note("../fora", 2)


class WorkbookTests(unittest.TestCase):
    def test_loads_column_case_insensitively_and_deduplicates(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "notas.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Notas sem evidências"
            sheet.append(["NOTA", "OBS"])
            sheet.append([123, "a"])
            sheet.append([123.0, "duplicada"])
            sheet.append([" 00456 ", "b"])
            sheet.append([None, "vazia"])
            workbook.save(path)

            self.assertEqual(
                load_notes(path, "Notas sem evidências", "Nota"),
                ["123", "00456"],
            )

    def test_reports_missing_sheet_or_column(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "notas.xlsx"
            workbook = Workbook()
            workbook.active.append(["Outra coluna"])
            workbook.save(path)

            with self.assertRaisesRegex(ValueError, "Aba"):
                load_notes(path, "Inexistente", "Nota")
            with self.assertRaisesRegex(ValueError, "Coluna"):
                load_notes(path, "Sheet", "Nota")

    def test_loads_metadata_and_writes_one_description_per_note(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "notas.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Notas sem evidências"
            sheet.append(
                [
                    "Nota",
                    "Texto code ação",
                    "Código de ação",
                    "Data encermto.",
                    "CenTrab respon.",
                    "Texto code ação",
                    "UTD",
                    "Status usuário",
                ]
            )
            sheet.append(
                [
                    123,
                    "Não Localizado",
                    "NE21",
                    datetime(2026, 9, 28),
                    "4DW501",
                    "Não Localizado",
                    "UTD-01",
                    "VRNE",
                ]
            )
            workbook.save(path)

            metadata = load_note_metadata(
                path,
                "Notas sem evidências",
                "Nota",
                ["123"],
            )
            output = root / "Respostas"
            (output / "123").mkdir(parents=True)
            write_note_descriptions(output, ["123"], metadata)

            self.assertEqual(metadata["123"]["data_encerramento"], "28/09/2026")
            self.assertEqual(metadata["123"]["UTD"], "UTD-01")
            self.assertEqual(
                (output / "123" / "descricao.txt").read_text(encoding="utf-8"),
                "Nota: 123\n"
                "Texto code ação: Não Localizado\n"
                "Código de ação: NE21\n"
                "Data de encerramento: 28/09/2026\n"
                "Centro de trabalho responsável: 4DW501\n"
                "UTD: UTD-01\n"
                "Status usuário: VRNE\n",
            )

    def test_updates_existing_description_from_current_metadata(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "Respostas"
            (output / "123").mkdir(parents=True)
            description_path = output / "123" / "descricao.txt"
            description_path.write_text("Nota: 123\nUTD: antiga\n", encoding="utf-8")
            metadata = {
                "123": {
                    "texto_code_acao": "Localizado",
                    "codigo_acao": "NE22",
                    "data_encerramento": "29/09/2026",
                    "centro_trabalho": "4DW502",
                    "UTD": "nova",
                    "status_usuario": "Concluído",
                }
            }

            write_note_descriptions(output, ["123"], metadata)

            content = description_path.read_text(encoding="utf-8")
            self.assertIn("Texto code ação: Localizado\n", content)
            self.assertIn("UTD: nova\n", content)
            self.assertNotIn("UTD: antiga", content)

    def test_rejects_conflicting_duplicate_description_columns(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "notas.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Notas sem evidências"
            sheet.append(
                [
                    "Nota",
                    "Texto code ação",
                    "Código de ação",
                    "Data encermto.",
                    "CenTrab respon.",
                    "Texto code ação",
                    "UTD",
                    "Status usuário",
                ]
            )
            sheet.append(
                [123, "A", "NE01", None, "4DW501", "B", "UTD-01", "VRNE"]
            )
            workbook.save(path)

            with self.assertRaisesRegex(ValueError, "duplicadas"):
                load_note_metadata(path, "Notas sem evidências", "Nota", ["123"])


class StatusComparisonTests(unittest.TestCase):
    def test_vrne_matches_incomplete_wfm_status(self):
        self.assertEqual(comparar_status("VRNE", "Incompleto"), "Confere")

    def test_vrne_does_not_match_completed_wfm_status(self):
        self.assertEqual(comparar_status("VRNE", "Concluído"), "Nao confere")

    def test_equal_statuses_match_and_missing_values_are_identified(self):
        self.assertEqual(comparar_status("Cancelado", "Cancelado"), "Confere")
        self.assertEqual(comparar_status("VRNE", ""), "Nao identificado")

    def test_reads_status_field_from_wfm_record(self):
        with patch(
            "salesforce._ler_valor_campo",
            side_effect=["Em andamento", "", ""],
        ):
            status = _ler_status_wfm(Mock())

        self.assertEqual(status, "Em andamento")

    def test_reads_status_from_header_when_it_is_not_a_list_item(self):
        parent = Mock()
        parent.text = "Status\nConcluído"
        label = Mock()
        label.find_element.return_value = parent
        driver = Mock()
        driver.find_elements.side_effect = [[], [label]]

        status = _ler_valor_campo(driver, "Status")

        self.assertEqual(status, "Concluído")

    def test_reads_status_from_related_service_appointment_card(self):
        driver = Mock()
        driver.execute_script.return_value = (
            "SA-6888167\n"
            "Registro pai:\n"
            "05522448\n"
            "Status:\n"
            "Cancelado\n"
            "Início da janela de c..."
        )

        status = _status_compromisso_relacionado(
            driver,
            "https://example.lightning.force.com/lightning/r/"
            "08pRo000000000001/view",
        )

        self.assertEqual(status, "Cancelado")
        script, appointment_id = driver.execute_script.call_args.args
        self.assertIn("compromissos de serviços", script)
        self.assertIn("appointmentLinksIn", script)
        self.assertEqual(appointment_id, "08pRo000000000001")

    def test_reads_status_field_from_open_shadow_dom(self):
        driver = Mock()
        driver.find_elements.return_value = []
        driver.execute_script.return_value = "Incompleto"

        status = _ler_valor_campo(driver, "Status")

        self.assertEqual(status, "Incompleto")
        self.assertIn("element.shadowRoot", driver.execute_script.call_args.args[0])

    def test_waits_for_status_field_to_load_after_opening_record(self):
        driver = Mock()
        wait = Mock()
        with (
            patch(
                "salesforce._ler_status_wfm",
                side_effect=["", "Incompleto"],
            ),
            patch("salesforce.WebDriverWait", return_value=wait) as wait_factory,
        ):
            result = _aguardar_status_wfm(driver)

        self.assertEqual(result, "Incompleto")
        wait_factory.assert_called_once_with(driver, 5)
        wait.until.assert_called_once()


class ReportTests(unittest.TestCase):
    def test_packaged_data_directory_uses_windows_localized_documents_folder(self):
        localized_documents = Path(
            r"C:\Users\Pessoa\OneDrive\Documentos"
        )
        with (
            patch.object(automacao.sys, "frozen", True, create=True),
            patch(
                "automacao._windows_documents_directory",
                return_value=localized_documents,
            ) as get_documents,
        ):
            data_directory = automacao._user_data_directory()

        get_documents.assert_called_once_with()
        self.assertEqual(
            data_directory,
            localized_documents / "Automacao Salesforce",
        )

    def test_development_data_directory_remains_in_project_folder(self):
        with patch.object(automacao.sys, "frozen", False, create=True):
            self.assertEqual(
                automacao._user_data_directory(),
                Path(r"D:\automação salesforce"),
            )

    def test_whatsapp_flags_use_the_configured_group_and_require_opt_in(self):
        with patch(
            "sys.argv",
            ["automacao.py", "--enviar-whatsapp", "--limite", "100"],
        ):
            args = parse_args()

        self.assertTrue(args.enviar_whatsapp)
        self.assertEqual(args.grupo_whatsapp, DEFAULT_WHATSAPP_GROUP)
        self.assertEqual(
            DEFAULT_WHATSAPP_GROUP,
            "Pendências Geoex - Metropolitana",
        )
        self.assertEqual(args.limite, 100)

    def test_selects_notes_not_yet_successfully_processed(self):
        notes = ["123", "456", "789", "012", "345"]
        existing_rows = {
            "123": {"status": "Concluída", "status_wfm": "Incompleto"},
            "456": {"status": "Sem imagens", "status_wfm": "Incompleto"},
            "789": {"status": "Erro"},
            "012": {"status": "Pendente"},
            "345": {"status": "Parcial"},
        }

        self.assertEqual(
            select_notes_to_process(notes, existing_rows, 2),
            ["789", "012"],
        )

    def test_selects_completed_notes_missing_wfm_status_for_refresh(self):
        notes = ["123", "456", "789", "012"]
        existing_rows = {
            "123": {"status": "Concluída", "status_wfm": ""},
            "456": {"status": "Sem imagens", "status_wfm": ""},
            "789": {"status": "Concluída", "status_wfm": "Incompleto"},
            "012": {"status": "Pendente"},
        }

        self.assertEqual(
            select_notes_to_process(notes, existing_rows, 3),
            ["012", "123", "456"],
        )

    def test_status_refresh_preserves_download_results_and_updates_report(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook_path = root / "notas.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Notas sem evidência"
            sheet.append(
                [
                    "Nota",
                    "Texto code ação",
                    "Código de ação",
                    "Data encermto.",
                    "CenTrab respon.",
                    "UTD",
                    "Status usuário",
                ]
            )
            sheet.append([123, "texto", "acao", "01/11/2026", "centro", "UTD", "VRNE"])
            workbook.save(workbook_path)
            workbook.close()

            output_dir = root / "Respostas"
            report_path = output_dir / automacao.REPORT_NAME
            write_report(
                report_path,
                ["123"],
                {
                    "123": {
                        "status": "Concluída",
                        "status_wfm": "",
                        "comparacao_status": "Nao identificado",
                        "motivo_nao_conclusao": "Motivo existente",
                        "arquivos_baixados": "123_foto.jpg",
                    }
                },
            )

            def refresh_status(
                notes,
                _salesforce_url,
                _output_dir,
                _profile_dir,
                on_result,
                output_fn,
                status_only_notes=None,
            ):
                self.assertEqual(notes, ["123"])
                self.assertEqual(status_only_notes, {"123": "Concluída"})
                self.assertIsNotNone(output_fn)
                result = ResultadoNota(
                    nota="123",
                    status="Concluída",
                    status_wfm="Incompleto",
                )
                on_result(result)
                return [result]

            with patch("salesforce.consultar_notas", side_effect=refresh_status):
                result = automacao.main(
                    [
                        "--planilha",
                        str(workbook_path),
                        "--saida",
                        str(output_dir),
                        "--consultar-salesforce",
                    ],
                    output_fn=lambda _message: None,
                )

            rows = read_existing_report(report_path)
            self.assertEqual(result, 0)
            self.assertEqual(rows["123"]["status"], "Concluída")
            self.assertEqual(rows["123"]["status_wfm"], "Incompleto")
            self.assertEqual(rows["123"]["comparacao_status"], "Confere")
            self.assertEqual(
                rows["123"]["motivo_nao_conclusao"],
                "Motivo existente",
            )
            self.assertEqual(rows["123"]["arquivos_baixados"], "123_foto.jpg")

    def test_prepare_report_appends_new_notes_and_preserves_removed_notes(self):
        with tempfile.TemporaryDirectory() as directory:
            report_path = Path(directory) / "relatorio.csv"
            write_report(
                report_path,
                ["123", "456"],
                {"123": {"UTD": "CANDEIAS"}},
            )
            rows_before = read_existing_report(report_path)
            rows_before["123"]["status"] = "Concluída"
            rows_before["123"]["arquivos_baixados"] = "123_foto.jpg"
            write_report(report_path, ["123", "456"], rows_before)

            rows = prepare_report(
                report_path,
                ["456", "789"],
                {"789": {"UTD": "NOVA"}},
            )

            self.assertEqual(list(rows), ["123", "456", "789"])
            self.assertEqual(rows["123"]["status"], "Concluída")
            self.assertEqual(rows["123"]["arquivos_baixados"], "123_foto.jpg")
            self.assertEqual(rows["456"]["status"], "Pendente")
            self.assertEqual(rows["789"]["status"], "Pendente")
            self.assertEqual(rows["789"]["UTD"], "NOVA")

    def test_report_lock_error_explains_that_excel_must_be_closed(self):
        with tempfile.TemporaryDirectory() as directory:
            report_path = Path(directory) / "relatorio.csv"
            write_report(report_path, ["123"])

            with (
                patch(
                    "automacao.os.replace",
                    side_effect=PermissionError(5, "Access is denied"),
                ),
                self.assertRaisesRegex(PermissionError, "Feche-o no Excel"),
            ):
                write_report(report_path, ["123"])

    def test_selects_next_pending_notes_after_completed_notes(self):
        notes = ["123", "456", "789"]
        existing_rows = {
            "123": {"status": "Concluída", "status_wfm": "Incompleto"},
            "456": {"status": "Sem imagens", "status_wfm": "Incompleto"},
            "789": {"status": "Pendente"},
        }

        self.assertEqual(select_notes_to_process(notes, existing_rows, 100), ["789"])

    def test_preserves_existing_results_for_notes_in_new_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "relatorio.csv"
            write_report(path, ["123", "456"])

            with path.open("r", encoding="utf-8-sig", newline="") as report_file:
                rows = list(csv.DictReader(report_file, delimiter=";"))
            rows[0]["status"] = "Concluída"
            rows[0]["motivo_nao_conclusao"] = "Acesso impedido"
            with path.open("w", encoding="utf-8-sig", newline="") as report_file:
                writer = csv.DictWriter(
                    report_file, fieldnames=rows[0].keys(), delimiter=";"
                )
                writer.writeheader()
                writer.writerows(rows)

            write_report(path, ["123", "789"])
            with path.open("r", encoding="utf-8-sig", newline="") as report_file:
                updated = list(csv.DictReader(report_file, delimiter=";"))

            self.assertEqual(
                [row["nota"] for row in updated],
                ["123", "456", "789"],
            )
            self.assertEqual(updated[0]["status"], "Concluída")
            self.assertEqual(updated[0]["motivo_nao_conclusao"], "Acesso impedido")
            self.assertEqual(updated[1]["status"], "Pendente")
            self.assertEqual(updated[2]["status"], "Pendente")

    def test_applies_salesforce_results_without_losing_other_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "relatorio.csv"
            write_report(path, ["123", "456"])
            update = {
                field: ""
                for field in REPORT_FIELDS
            }
            update.update(
                {
                    "nota": "123",
                    "UTD": "UTD-01",
                    "status": "Concluída",
                    "motivo_nao_conclusao": "Sem acesso",
                    "arquivos_baixados": "123_foto.jpg",
                }
            )
            write_report(path, ["123", "456"], {"123": update})

            with path.open("r", encoding="utf-8-sig", newline="") as report_file:
                rows = list(csv.DictReader(report_file, delimiter=";"))

            self.assertEqual(rows[0]["status"], "Concluída")
            self.assertEqual(rows[0]["UTD"], "UTD-01")
            self.assertEqual(rows[0]["motivo_nao_conclusao"], "Sem acesso")
            self.assertEqual(rows[0]["arquivos_baixados"], "123_foto.jpg")
            self.assertEqual(rows[1]["status"], "Pendente")

    def test_migrates_legacy_report_and_preserves_existing_status(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "relatorio.csv"
            with path.open("w", encoding="utf-8-sig", newline="") as report_file:
                writer = csv.DictWriter(
                    report_file,
                    fieldnames=LEGACY_REPORT_FIELDS,
                    delimiter=";",
                )
                writer.writeheader()
                writer.writerow(
                    {
                        "nota": "123",
                        "status": "Concluída",
                        "motivo_nao_conclusao": "Sem acesso",
                        "arquivos_baixados": "123_foto.jpg",
                        "erro": "",
                    }
                )

            write_report(
                path,
                ["123"],
                {"123": {"data_encerramento": "28/09/2026"}},
            )

            with path.open("r", encoding="utf-8-sig", newline="") as report_file:
                rows = list(csv.DictReader(report_file, delimiter=";"))

            self.assertEqual(rows[0]["status"], "Concluída")
            self.assertEqual(rows[0]["motivo_nao_conclusao"], "Sem acesso")
            self.assertEqual(rows[0]["data_encerramento"], "28/09/2026")
            self.assertEqual(rows[0]["centro_trabalho"], "")


class SalesforceLifecycleTests(unittest.TestCase):
    def test_keeps_chrome_open_when_login_does_not_finish(self):
        driver = Mock()
        with (
            patch("salesforce.criar_navegador", return_value=driver),
            patch(
                "salesforce._wait_for_login",
                side_effect=RuntimeError("login incompleto"),
            ),
        ):
            with self.assertRaisesRegex(RuntimeError, "login incompleto"):
                consultar_notas([], "https://example.my.salesforce.com/", Path("."), None)

        driver.service.stop.assert_called_once()
        driver.quit.assert_not_called()

    def test_closes_chrome_after_successful_authenticated_run(self):
        driver = Mock()
        on_result = Mock()
        results_to_process = [
            ResultadoNota(nota="123", status="Concluída"),
            ResultadoNota(nota="456", status="Sem imagens"),
        ]
        with (
            patch("salesforce.criar_navegador", return_value=driver),
            patch("salesforce._wait_for_login"),
            patch(
                "salesforce._processar_nota",
                side_effect=results_to_process,
            ),
        ):
            results = consultar_notas(
                ["123", "456"],
                "https://example.my.salesforce.com/",
                Path("."),
                None,
                on_result=on_result,
            )

        self.assertEqual(
            [result.status for result in results],
            ["Concluída", "Sem imagens"],
        )
        self.assertEqual(
            [call.args[0] for call in on_result.call_args_list],
            results,
        )
        driver.quit.assert_called_once()
        driver.service.stop.assert_not_called()

    def test_stops_processing_after_chrome_window_is_closed(self):
        driver = Mock()
        type(driver).current_url = unittest.mock.PropertyMock(
            side_effect=WebDriverException("no such window: target window already closed")
        )
        on_result = Mock()
        output = []
        first_result = ResultadoNota(nota="123", status="Erro")
        with (
            patch("salesforce.criar_navegador", return_value=driver),
            patch("salesforce._wait_for_login"),
            patch(
                "salesforce._processar_nota",
                return_value=first_result,
            ) as process_note,
        ):
            results = consultar_notas(
                ["123", "456", "789"],
                "https://example.my.salesforce.com/",
                Path("."),
                None,
                on_result=on_result,
                output_fn=output.append,
            )

        self.assertEqual(results, [first_result])
        process_note.assert_called_once_with(driver, Path("."), "123")
        on_result.assert_called_once_with(first_result)
        self.assertIn("interrompida", first_result.erro)
        self.assertTrue(any("interrompendo a fila" in line for line in output))
        driver.quit.assert_called_once()

    def test_stops_queue_when_search_remains_stale_after_retry(self):
        driver = Mock()
        on_result = Mock()
        output = []
        with (
            patch("salesforce.criar_navegador", return_value=driver),
            patch("salesforce._wait_for_login"),
            patch(
                "salesforce._processar_nota",
                side_effect=_SearchStaleError("busca instável"),
            ) as process_note,
        ):
            results = consultar_notas(
                ["123", "456", "789"],
                "https://example.my.salesforce.com/",
                Path("."),
                None,
                on_result=on_result,
                output_fn=output.append,
            )

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0].nota, "123")
        self.assertEqual(results[0].status, "Erro")
        self.assertEqual(results[0].erro, "busca instável")
        process_note.assert_called_once_with(driver, Path("."), "123")
        on_result.assert_called_once_with(results[0])
        self.assertTrue(any("notas restantes não foram processadas" in line for line in output))
        driver.quit.assert_called_once()

    def test_stops_chromedriver_when_quit_fails_after_window_closes(self):
        driver = Mock()
        type(driver).current_url = unittest.mock.PropertyMock(
            side_effect=WebDriverException("no such window")
        )
        driver.quit.side_effect = WebDriverException("no such window")
        with (
            patch("salesforce.criar_navegador", return_value=driver),
            patch("salesforce._wait_for_login"),
            patch(
                "salesforce._processar_nota",
                return_value=ResultadoNota(nota="123", status="Erro"),
            ),
        ):
            results = consultar_notas(
                ["123", "456"],
                "https://example.my.salesforce.com/",
                Path("."),
                None,
            )

        self.assertEqual(len(results), 1)
        driver.service.stop.assert_called_once()

    def test_chrome_uses_a_detached_profile_for_manual_login(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            driver = Mock()
            with (
                patch.dict("os.environ", {"LOCALAPPDATA": str(root)}),
                patch("salesforce.webdriver.Chrome", return_value=driver) as chrome,
            ):
                criar_navegador(root / "downloads", root / "chrome-profile")

            options = chrome.call_args.kwargs["options"]
            self.assertTrue(options.experimental_options["detach"])
            self.assertEqual(options.page_load_strategy, "eager")


class SalesforceNavigationTests(unittest.TestCase):
    def test_search_retries_when_salesforce_replaces_a_stale_search_field(self):
        search_button = Mock()
        search_box = Mock()
        search_box.tag_name = "input"
        result_wait = Mock()
        navigation_wait = Mock()
        driver = Mock()
        driver.current_url = "https://example.lightning.force.com/lightning"

        def open_work_order(_condition):
            driver.current_url = (
                "https://example.lightning.force.com/"
                "lightning/r/WorkOrder/123/view"
            )
            return "opened"

        result_wait.until.side_effect = open_work_order
        navigation_wait.until.side_effect = lambda condition: condition(driver)
        wait = Mock()
        wait.until.return_value = search_button

        with (
            patch(
                "salesforce.WebDriverWait",
                side_effect=[result_wait, navigation_wait],
            ),
            patch(
                "salesforce._wait_for_stable_search_box",
                side_effect=[
                    StaleElementReferenceException("search input rerendered"),
                    False,
                    search_box,
                ],
            ),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
        ):
            _buscar_ordem(driver, wait, "1030394792")

        search_button.click.assert_called_once_with()
        search_box.clear.assert_called_once_with()
        search_box.send_keys.assert_called_once_with("1030394792")

    def test_search_retries_with_active_field_when_clear_is_not_interactable(self):
        search_box = Mock()
        search_box.tag_name = "input"
        search_box.clear.side_effect = ElementNotInteractableException(
            "search input is not interactable"
        )
        result_wait = Mock()
        navigation_wait = Mock()
        driver = Mock()
        driver.current_url = "https://example.lightning.force.com/lightning"

        def open_work_order(_condition):
            driver.current_url = (
                "https://example.lightning.force.com/"
                "lightning/r/WorkOrder/123/view"
            )
            return "opened"

        result_wait.until.side_effect = open_work_order
        navigation_wait.until.side_effect = lambda condition: condition(driver)

        with (
            patch(
                "salesforce.WebDriverWait",
                side_effect=[result_wait, navigation_wait],
            ),
            patch("salesforce._wait_for_stable_search_box", return_value=search_box),
            patch("salesforce._active_search_box", return_value=search_box),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
        ):
            _buscar_ordem(driver, Mock(), "1030394792")

        search_box.clear.assert_called_once_with()
        search_box.send_keys.assert_any_call(Keys.CONTROL, "a", Keys.BACKSPACE)
        search_box.send_keys.assert_any_call("1030394792")

    def test_search_stops_after_bounded_stale_retries(self):
        driver = Mock()
        stale = StaleElementReferenceException("search input rerendered")
        with (
            patch("salesforce._fechar_modal_arquivos", return_value=False),
            patch(
                "salesforce._wait_for_stable_search_box",
                side_effect=[stale, stale],
            ) as stable_search_box,
        ):
            with self.assertRaises(_SearchStaleError):
                _buscar_ordem(driver, Mock(), "1030394792")

        self.assertEqual(stable_search_box.call_count, 2)

    def test_search_result_is_activated_atomically(self):
        search_button = Mock()
        search_box = Mock()
        search_box.tag_name = "input"
        first_wait = Mock()
        first_wait.until.return_value = search_button
        result_wait = Mock()
        navigation_wait = Mock()
        navigation_wait.until.side_effect = lambda condition: condition(driver)
        driver = Mock()
        driver.current_url = "https://example.lightning.force.com/lightning"

        def open_work_order(_condition):
            driver.current_url = (
                "https://example.lightning.force.com/"
                "lightning/r/WorkOrder/123/view"
            )
            return "opened"

        result_wait.until.side_effect = open_work_order
        driver.find_elements.return_value = [
            SimpleNamespace(text="Ordem de Serviço COE_CS1030177305")
        ]

        with (
            patch(
                "salesforce.WebDriverWait",
                side_effect=[result_wait, navigation_wait],
            ),
            patch(
                "salesforce._wait_for_stable_search_box",
                side_effect=[False, False, search_box],
            ),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
            patch("salesforce._fechar_aba_registro_ativa") as close_record,
        ):
            _buscar_ordem(driver, first_wait, "1030177305")

        close_record.assert_not_called()
        search_button.click.assert_called_once()
        search_box.click.assert_not_called()
        search_box.clear.assert_called_once_with()
        search_box.send_keys.assert_called_once_with("1030177305")
        search_calls = [call[0] for call in search_box.mock_calls]
        self.assertLess(
            search_calls.index("clear"),
            search_calls.index("send_keys"),
        )
        self.assertEqual(driver.execute_script.call_count, 1)
        self.assertIs(driver.execute_script.call_args.args[1], search_button)

    def test_search_does_not_accept_the_previously_open_work_order_page(self):
        search_box = Mock()
        search_box.tag_name = "input"
        result_wait = Mock()
        result_wait.until.return_value = "opened"
        navigation_wait = Mock()
        driver = Mock()
        driver.current_url = (
            "https://example.lightning.force.com/"
            "lightning/r/WorkOrder/123/view"
        )

        def wait_for_new_work_order(condition):
            if not condition(driver):
                raise TimeoutException()
            return True

        navigation_wait.until.side_effect = wait_for_new_work_order

        with (
            patch(
                "salesforce.WebDriverWait",
                side_effect=[result_wait, navigation_wait],
            ),
            patch("salesforce._wait_for_stable_search_box", return_value=search_box),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
        ):
            with self.assertRaisesRegex(
                RuntimeError,
                "a página permaneceu no registro anterior",
            ):
                _buscar_ordem(driver, Mock(), "1030394792")

    def test_opens_related_tab_and_waits_for_it_to_be_selected(self):
        driver = Mock()
        driver.execute_script.side_effect = ["clicked", "selected"]
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        _abrir_aba_relacionados(driver, wait, "1030177305")

        self.assertEqual(driver.execute_script.call_count, 2)
        self.assertIn(
            "element.shadowRoot",
            driver.execute_script.call_args.args[0],
        )

    def test_related_tab_uses_visible_appointment_card_when_already_open(self):
        driver = Mock()
        driver.execute_script.side_effect = ["content-ready", "content-ready"]
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        _abrir_aba_relacionados(driver, wait, "1030394792")

        self.assertEqual(driver.execute_script.call_count, 2)
        self.assertIn(
            "compromissos de serviços",
            driver.execute_script.call_args.args[0],
        )

    def test_finds_service_appointments_in_the_work_order_related_card(self):
        appointment_url = (
            "https://example.lightning.force.com/"
            "lightning/r/08pRo000000000001/view"
        )
        driver = Mock()
        driver.execute_script.return_value = [appointment_url]
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        result = _compromissos_relacionados(wait, "1030177305")

        self.assertEqual(result, [appointment_url])
        self.assertIn(
            "element.shadowRoot",
            driver.execute_script.call_args.args[0],
        )
        self.assertIn(
            "Compromissos de serviços",
            driver.execute_script.call_args.args[0],
        )

    def test_returns_empty_when_related_work_order_has_no_appointments(self):
        driver = Mock()
        driver.execute_script.return_value = []
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        self.assertEqual(
            _compromissos_relacionados(wait, "1030177305"),
            [],
        )

    def test_opens_service_appointment_from_the_related_card(self):
        appointment_id = "08pRo000000000001"
        appointment_url = (
            f"https://example.lightning.force.com/lightning/r/{appointment_id}/view"
        )
        driver = Mock()
        driver.current_url = (
            "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
        )

        def navigate_to_appointment(url):
            self.assertEqual(url, appointment_url)
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/"
                f"ServiceAppointment/{appointment_id}/view"
            )

        driver.get.side_effect = navigate_to_appointment
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        _abrir_compromisso_servico(
            driver,
            wait,
            "1030177305",
            appointment_url,
        )

        self.assertIn(appointment_id, driver.current_url)
        driver.get.assert_called_once_with(appointment_url)

    def test_search_box_searches_open_shadow_roots(self):
        visible_input = Mock()
        driver = Mock()
        driver.execute_script.return_value = visible_input

        self.assertIs(_visible_search_box(driver), visible_input)
        script = driver.execute_script.call_args_list[0].args[0]
        self.assertIn("element.shadowRoot", script)
        self.assertIn("type === 'search'", script)
        self.assertIn("rect.width > 0", script)
        self.assertIn("document.elementFromPoint", script)
        self.assertIn("topElement.shadowRoot.elementFromPoint", script)
        self.assertIn("return topElement === element", script)
        self.assertIn("isAccessibleFromPage(element)", script)

    def test_search_button_searches_open_shadow_roots(self):
        driver = Mock()
        button = Mock()
        driver.execute_script.return_value = button

        self.assertIs(_visible_search_button(driver), button)
        script = driver.execute_script.call_args.args[0]
        self.assertIn("element.shadowRoot", script)
        self.assertIn('button[aria-label="Search Salesforce"]', script)

    def test_intercepted_search_button_uses_the_active_salesforce_search_field(self):
        search_button = Mock()
        search_button.click.side_effect = ElementClickInterceptedException(
            "Search field overlays the button"
        )
        search_box = Mock()
        search_box.tag_name = "lightning-input"
        search_box.get_attribute.return_value = "saInput"
        wait = Mock()
        wait.until.return_value = search_button
        result_wait = Mock()
        navigation_wait = Mock()
        driver = Mock()
        driver.current_url = (
            "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
        )

        def open_work_order(_condition):
            driver.current_url = (
                "https://example.lightning.force.com/"
                "lightning/r/WorkOrder/456/view"
            )
            return "opened"

        result_wait.until.side_effect = open_work_order
        driver.switch_to.active_element = search_box
        navigation_wait.until.side_effect = lambda condition: condition(driver)

        with (
            patch(
                "salesforce.WebDriverWait",
                side_effect=[result_wait, navigation_wait],
            ),
            patch(
                "salesforce._wait_for_stable_search_box",
                side_effect=[False, False],
            ),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
        ):
            _buscar_ordem(driver, wait, "1030177305")

        search_box.send_keys.assert_any_call(Keys.CONTROL, "a", Keys.BACKSPACE)
        search_box.send_keys.assert_any_call("1030177305")
        self.assertEqual(wait.until.call_count, 1)

    def test_search_box_waits_for_stable_geometry(self):
        search_box = Mock()
        driver = Mock()
        driver.execute_script.side_effect = [
            [0, 0, 0, 0],
            [321, 52, 664, 32],
            [321, 52, 664, 32],
            [321, 52, 664, 32],
        ]

        def until_stable(condition):
            for _ in range(4):
                result = condition(driver)
                if result:
                    return result
            raise TimeoutException()

        with (
            patch("salesforce.WebDriverWait") as wait_class,
            patch(
                "salesforce._visible_search_box",
                return_value=search_box,
            ) as visible_search_box,
        ):
            wait_class.return_value.until.side_effect = until_stable

            result = _wait_for_stable_search_box(driver, timeout=2)

        self.assertIs(result, search_box)
        self.assertEqual(visible_search_box.call_count, 4)

    def test_search_box_wait_retries_when_lookup_goes_stale(self):
        search_box = Mock()
        driver = Mock()
        driver.execute_script.return_value = [321, 52, 664, 32]

        def until_stable(condition):
            for _ in range(5):
                result = condition(driver)
                if result:
                    return result
            raise TimeoutException()

        with (
            patch("salesforce.WebDriverWait") as wait_class,
            patch(
                "salesforce._visible_search_box",
                side_effect=[
                    StaleElementReferenceException("search input rerendered"),
                    search_box,
                    search_box,
                    search_box,
                ],
            ) as visible_search_box,
        ):
            wait_class.return_value.until.side_effect = until_stable

            result = _wait_for_stable_search_box(driver, timeout=2)

        self.assertIs(result, search_box)
        self.assertEqual(visible_search_box.call_count, 4)

    def test_search_box_does_not_select_input_outside_dialog(self):
        driver = Mock()
        driver.execute_script.return_value = None

        self.assertFalse(_visible_search_box(driver))

    def test_search_box_excludes_salesforce_object_type_picker(self):
        driver = Mock()
        driver.execute_script.return_value = None

        self.assertFalse(_visible_search_box(driver))
        self.assertIn(
            "by object type",
            driver.execute_script.call_args.args[0],
        )

    def test_search_results_match_inside_shadow_dom_without_case_sensitivity(self):
        driver = Mock()
        driver.execute_script.return_value = True

        self.assertTrue(_matching_work_order_result(driver, "1030177305"))
        script = driver.execute_script.call_args.args[0]
        self.assertIn("element.shadowRoot", script)
        self.assertIn("notePattern.test(label)", script)
        self.assertIn(r"'(^|\\D)' + note + '(\\D|$)'", script)
        self.assertIn("ordem", script)
        self.assertIn("toLowerCase()", script)
        self.assertIn("result.click()", script)

    def test_explicit_no_results_is_distinguished_from_a_search_timeout(self):
        driver = Mock()
        driver.execute_script.side_effect = [False, True]

        self.assertEqual(_work_order_search_result(driver, "1030177305"), "not-found")

        driver.execute_script.side_effect = None
        driver.execute_script.return_value = True
        self.assertTrue(_no_work_order_results_visible(driver))

    def test_search_timeout_does_not_claim_that_the_work_order_is_missing(self):
        search_box = Mock()
        search_box.tag_name = "input"
        result_wait = Mock()
        result_wait.until.side_effect = TimeoutException()

        with (
            patch(
                "salesforce._wait_for_stable_search_box",
                return_value=search_box,
            ),
            patch("salesforce.WebDriverWait", return_value=result_wait),
            patch("salesforce._fechar_modal_arquivos", return_value=False),
        ):
            with self.assertRaisesRegex(RuntimeError, "não confirmou se existe"):
                _buscar_ordem(Mock(), Mock(), "1030177305")

    def test_extracts_all_images_from_zip_and_ignores_other_files(self):
        with tempfile.TemporaryDirectory() as directory:
            destination = Path(directory)
            archive_path = destination / "download.zip"
            with zipfile.ZipFile(archive_path, "w") as archive:
                archive.writestr("equipe/foto1.JPG", b"image one")
                archive.writestr("equipe/foto2.png", b"image two")
                archive.writestr("equipe/relatorio.pdf", b"document")

            names = _extract_downloaded_images(
                [archive_path],
                "1030177305",
                destination,
            )

            self.assertEqual(
                names,
                ["1030177305_foto1.JPG", "1030177305_foto2.png"],
            )
            self.assertEqual(
                (destination / names[0]).read_bytes(),
                b"image one",
            )
            self.assertEqual(
                (destination / names[1]).read_bytes(),
                b"image two",
            )
            self.assertFalse(archive_path.exists())


class WhatsAppDeliveryTests(unittest.TestCase):
    def test_media_progress_counts_only_currently_confirmed_deliveries(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            note_dir = output_dir / "123"
            note_dir.mkdir(parents=True)
            description = note_dir / "descricao.txt"
            description.write_text("Nota: 123\n", encoding="utf-8")
            image = note_dir / "123_foto.jpg"
            image.write_bytes(b"image")
            row = {
                "status": "Concluída",
                "status_wfm": "Incompleto",
                "motivo_nao_conclusao": "",
            }
            rows = {"123": row}

            self.assertEqual(media_delivery_progress(output_dir, rows), (1, 0))

            state_path = root / ".Respostas_whatsapp_state.json"
            state_path.write_text(
                json.dumps(
                    {
                        "version": 2,
                        "notes": {
                            "123": _note_fingerprint(
                                "123",
                                _note_message(description, row),
                                [image],
                            )
                        },
                        "pending_notes": {"123": "pending-fingerprint"},
                        "archive_sha256": "",
                    }
                ),
                encoding="utf-8",
            )
            self.assertEqual(media_delivery_progress(output_dir, rows), (1, 0))

            state = json.loads(state_path.read_text(encoding="utf-8"))
            state["pending_notes"] = {}
            state_path.write_text(json.dumps(state), encoding="utf-8")
            self.assertEqual(media_delivery_progress(output_dir, rows), (1, 1))

    def test_document_message_lookup_checks_filename_and_accessible_status(self):
        driver = Mock()
        expected = [
            {"id": "message-id", "hasDocument": True, "sent": True}
        ]
        driver.execute_script.return_value = expected

        result = _document_message_states(driver, "Respostas.zip")

        self.assertEqual(result, expected)
        script = driver.execute_script.call_args.args[0]
        self.assertIn("[data-testid=\"msg-container\"]", script)
        self.assertIn("msg-(?:dbl)?check", script)
        self.assertIn("[aria-label]", script)
        self.assertIn("[title]", script)
        self.assertIn("row.querySelectorAll", script)
        self.assertIn("\\bsent\\b", script)
        self.assertEqual(driver.execute_script.call_args.args[1], "Respostas.zip")

    def test_document_send_waits_for_matching_zip_message_to_be_marked_sent(self):
        driver = Mock()
        old_message = {
            "id": "old",
            "hasDocument": True,
            "sent": True,
        }
        other_new_message = {
            "id": "other",
            "hasDocument": False,
            "sent": True,
        }
        pending_message = {
            "id": "new",
            "hasDocument": True,
            "sent": False,
        }
        sent_message = {
            "id": "new",
            "hasDocument": True,
            "sent": True,
        }
        wait_timeouts = []

        class ImmediateWait:
            def __init__(self, _driver, timeout):
                wait_timeouts.append(timeout)

            def until(self, condition):
                for _ in range(3):
                    if condition(driver):
                        return True
                raise AssertionError("The document was not confirmed as sent.")

        with tempfile.TemporaryDirectory() as directory:
            archive_path = Path(directory) / "Respostas.zip"
            archive_path.touch()
            with (
                patch(
                    "whatsapp._media_dialog",
                    side_effect=[Mock(), False, False],
                ),
                patch(
                    "whatsapp._document_message_states",
                    side_effect=[
                        [old_message, other_new_message, pending_message],
                        [old_message, other_new_message, sent_message],
                    ],
                ),
                patch("whatsapp.WebDriverWait", ImmediateWait),
            ):
                _wait_for_document_sent(driver, archive_path, {"old"})

        self.assertEqual(wait_timeouts, [300])

    def test_document_send_timeout_is_not_treated_as_success(self):
        driver = Mock()

        class ImmediateWait:
            def __init__(self, _driver, _timeout):
                pass

            def until(self, condition):
                if condition(driver):
                    return True
                raise TimeoutException()

        with tempfile.TemporaryDirectory() as directory:
            archive_path = Path(directory) / "Respostas.zip"
            archive_path.touch()
            with (
                patch("whatsapp._media_dialog", return_value=False),
                patch(
                    "whatsapp._document_message_states",
                    return_value=[
                        {
                            "id": "new",
                            "hasDocument": True,
                            "sent": False,
                        }
                    ],
                ),
                patch("whatsapp.WebDriverWait", ImmediateWait),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "não confirmou o envio"
                ):
                    _wait_for_document_sent(driver, archive_path, set())

    def test_document_send_timeout_scales_with_archive_size(self):
        with tempfile.TemporaryDirectory() as directory:
            archive_path = Path(directory) / "Respostas.zip"
            archive_path.write_bytes(b"x" * (2 * 1024 * 1024))

            self.assertEqual(_document_send_timeout(archive_path), 308)

    def test_legacy_delivery_state_retries_unconfirmed_archive(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            output_dir.mkdir()
            state_path = root / ".Respostas_whatsapp_state.json"
            state_path.write_text(
                json.dumps({"notes": {}, "archive_sha256": "old-hash"}),
                encoding="utf-8",
            )
            driver = Mock()

            with (
                patch("whatsapp._create_browser", return_value=driver),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch("whatsapp._send_document") as send_document,
            ):
                enviar_respostas(
                    output_dir,
                    {},
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda _prompt: "s",
                )

            send_document.assert_called_once_with(
                driver, root / "Respostas.zip"
            )
            state = json.loads(state_path.read_text(encoding="utf-8"))
            self.assertEqual(state["version"], 2)
            self.assertTrue(state["archive_sha256"])

    def test_retries_fresh_attachment_button_lookup_after_stale_dom(self):
        driver = Mock()
        driver.execute_script.side_effect = [
            StaleElementReferenceException(),
            False,
            True,
        ]

        class ImmediateWait:
            def __init__(self, _driver, _timeout):
                pass

            def until(self, condition):
                for _ in range(3):
                    if condition(driver):
                        return True
                raise AssertionError("Expected attachment button to appear.")

        with patch("whatsapp.WebDriverWait", ImmediateWait):
            _click_attachment_button(driver)

        self.assertEqual(driver.execute_script.call_count, 3)
        self.assertTrue(
            all(
                "button.click()" in call.args[0] and len(call.args) == 1
                for call in driver.execute_script.call_args_list
            )
        )

    def test_selects_media_menu_item_with_fresh_dom_lookup(self):
        driver = Mock()
        driver.execute_script.side_effect = [
            StaleElementReferenceException(),
            False,
            True,
        ]

        class ImmediateWait:
            def __init__(self, _driver, _timeout):
                pass

            def until(self, condition):
                for _ in range(3):
                    if condition(driver):
                        return True
                raise AssertionError("Expected menu item to become available.")

        with (
            patch("whatsapp.WebDriverWait", ImmediateWait),
        ):
            _click_media_menu_item(driver)

        self.assertEqual(driver.execute_script.call_count, 3)
        self.assertTrue(
            all(
                "controls[0].click()" in call.args[0]
                and "text.includes(label)" in call.args[0]
                and len(call.args) == 1
                for call in driver.execute_script.call_args_list
            )
        )

    def test_media_menu_timeout_is_actionable(self):
        driver = Mock()
        driver.execute_script.return_value = False

        class ImmediateWait:
            def __init__(self, _driver, _timeout):
                pass

            def until(self, condition):
                for _ in range(2):
                    condition(driver)
                raise TimeoutException()

        with (
            patch("whatsapp.WebDriverWait", ImmediateWait),
        ):
            with self.assertRaisesRegex(
                TimeoutException, "não apareceu ou não pôde ser selecionada"
            ) as raised:
                _click_media_menu_item(driver)

        self.assertEqual(driver.execute_script.call_count, 3)
        self.assertIn("Elementos visíveis", str(raised.exception))

    def test_photo_upload_prefers_image_and_video_input_over_image_only(self):
        image_input = Mock()
        image_input.get_attribute.return_value = "image/*"
        photo_video_input = Mock()
        photo_video_input.get_attribute.return_value = (
            "image/*,video/mp4,video/3gpp,video/quicktime"
        )
        driver = Mock()
        driver.find_elements.return_value = [image_input, photo_video_input]

        self.assertIs(
            _find_file_input(driver, images_only=True),
            photo_video_input,
        )

    def test_photo_upload_falls_back_when_only_image_input_exists(self):
        image_input = Mock()
        image_input.get_attribute.return_value = "image/*"
        driver = Mock()
        driver.find_elements.return_value = [image_input]

        self.assertIs(_find_file_input(driver, images_only=True), image_input)

    def test_archive_contains_the_entire_responses_folder_and_is_deterministic(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            note_dir = output_dir / "123"
            note_dir.mkdir(parents=True)
            (output_dir / "relatorio_processamento.csv").write_text(
                "nota;status\n123;Concluída\n",
                encoding="utf-8",
            )
            (note_dir / "descricao.txt").write_text("Nota: 123\n", encoding="utf-8")
            (note_dir / "123_foto.jpg").write_bytes(b"image")

            archive_path = create_responses_archive(output_dir)
            first_archive = archive_path.read_bytes()
            create_responses_archive(output_dir)

            self.assertEqual(archive_path, root / "Respostas.zip")
            self.assertEqual(archive_path.read_bytes(), first_archive)
            with zipfile.ZipFile(archive_path) as archive:
                self.assertEqual(
                    set(archive.namelist()),
                    {
                        "relatorio_processamento.csv",
                        "123/descricao.txt",
                        "123/123_foto.jpg",
                    },
                )

    def test_note_message_includes_salesforce_impediment_reason(self):
        with tempfile.TemporaryDirectory() as directory:
            description = Path(directory) / "descricao.txt"
            description.write_text("Nota: 123\nCódigo de ação: NE08\n", encoding="utf-8")

            message = _note_message(
                description,
                {
                    "status_wfm": "Incompleto",
                    "motivo_nao_conclusao": "Conta paga",
                },
            )

        self.assertEqual(
            message,
            "Nota: 123\nCódigo de ação: NE08\n"
            "Status WFM: Incompleto\nMotivo do impedimento: Conta paga",
        )

    def test_group_name_is_escaped_as_an_xpath_literal(self):
        self.assertEqual(
            _xpath_literal("""Grupo "A" d'água"""),
            """concat('Grupo "A" d', "'", 'água')""",
        )

    def test_group_text_normalization_removes_whitespace_and_directional_marks(self):
        self.assertEqual(
            _normalized_group_text("\u202aTeste   Geoex\u202c"),
            "teste geoex",
        )

    def test_group_search_falls_back_to_focusing_when_click_is_intercepted(self):
        group_name = "Pendências Geoex - Metropolitana"
        search_input = Mock()
        search_input.click.side_effect = ElementClickInterceptedException(
            "A search input is covered."
        )
        result = Mock()
        result.is_displayed.return_value = True
        result.click.side_effect = ElementClickInterceptedException(
            "Use JavaScript on the result row."
        )
        header = Mock()
        header.get_attribute.return_value = group_name
        driver = Mock()
        result.text = group_name
        result.get_attribute.return_value = None
        result.find_elements.return_value = []

        def find_elements(by, selector):
            if selector == (
                "[data-testid='cell-frame-container'], [role='listitem'], "
                "[role='row']"
            ):
                return [result]
            if selector.startswith("header "):
                return [header]
            return []

        driver.find_elements.side_effect = find_elements
        driver.execute_script.side_effect = lambda _script, *args: (
            args[0] if args else None
        )
        with patch("whatsapp._wait_for_search_input", return_value=search_input):
            _open_group(driver, group_name)

        driver.execute_script.assert_any_call("arguments[0].focus()", search_input)
        search_input.send_keys.assert_any_call(group_name)
        result.click.assert_called_once()
        self.assertTrue(
            any(
                "arguments[0].click()" in call.args[0]
                and call.args[1] is result
                for call in driver.execute_script.call_args_list
            )
        )
        self.assertEqual(
            driver.find_elements.call_args_list[0].args[1],
            "[data-testid='cell-frame-container'], [role='listitem'], "
            "[role='row']",
        )

    def test_group_search_accepts_accessible_name_and_header_heading(self):
        group_name = "Pendências Geoex - Metropolitana"
        search_input = Mock()
        result = Mock()
        result.is_displayed.return_value = True
        result.get_attribute.side_effect = lambda name: (
            group_name if name == "aria-label" else None
        )
        result.text = ""
        result.find_elements.return_value = []
        header_heading = Mock()
        header_heading.is_displayed.return_value = True
        header_heading.get_attribute.return_value = None
        header_heading.text = group_name
        driver = Mock()

        def find_elements(by, selector):
            if selector == (
                "[data-testid='cell-frame-container'], [role='listitem'], "
                "[role='row']"
            ):
                return [result]
            if selector.startswith("header "):
                return [header_heading]
            return []

        driver.find_elements.side_effect = find_elements
        driver.execute_script.side_effect = (
            lambda _script, *args: args[0] if args else None
        )
        with patch("whatsapp._wait_for_search_input", return_value=search_input):
            _open_group(driver, group_name)

        result.click.assert_called_once()
        self.assertTrue(driver.execute_script.called)

    def test_group_search_matches_result_with_message_preview_text(self):
        group_name = "Teste Geoex"
        search_input = Mock()
        result = Mock()
        result.is_displayed.return_value = True
        result.get_attribute.return_value = None
        result.text = "Teste Geoex\nVocê: teste de validação\n19:30"
        result.find_elements.return_value = []
        header = Mock()
        header.is_displayed.return_value = True
        header.get_attribute.return_value = None
        header.text = group_name
        driver = Mock()

        def find_elements(by, selector):
            if selector == (
                "[data-testid='cell-frame-container'], [role='listitem'], "
                "[role='row']"
            ):
                return [result]
            if selector.startswith("header "):
                return [header]
            return []

        driver.find_elements.side_effect = find_elements
        driver.execute_script.side_effect = (
            lambda _script, *args: args[0] if args else None
        )
        with patch("whatsapp._wait_for_search_input", return_value=search_input):
            _open_group(driver, group_name)

        result.click.assert_called_once()

    def test_sends_all_images_together_with_one_caption(self):
        images = [Path("one.jpg"), Path("two.jpg"), Path("three.jpg")]
        driver = Mock()
        with patch("whatsapp._send_images_with_caption") as send_images:
            _send_media(driver, images, "Descrição da nota")

        send_images.assert_called_once_with(
            driver, images, "Descrição da nota"
        )

    def test_media_preview_is_detected_by_caption_when_dialog_role_is_absent(self):
        caption_box = Mock()
        caption_box.is_displayed.return_value = True
        caption_box.get_attribute.side_effect = lambda name: (
            "Adicione uma legenda"
            if name == "data-placeholder"
            else None
        )
        preview_container = Mock()
        preview_container.is_displayed.return_value = True
        driver = Mock()
        driver.find_elements.side_effect = lambda by, selector: (
            []
            if selector == "//*[@role='dialog']"
            or "media-editor" in selector
            else [caption_box]
        )
        driver.execute_script.return_value = preview_container

        self.assertIs(_media_dialog(driver), preview_container)
        self.assertEqual(
            driver.execute_script.call_args.args[1],
            caption_box,
        )

    def test_media_preview_falls_back_to_send_button_container(self):
        preview_container = Mock()
        preview_container.is_displayed.return_value = True
        caption_box = Mock()
        caption_box.is_displayed.return_value = True
        caption_box.get_attribute.return_value = None
        driver = Mock()
        driver.find_elements.side_effect = lambda by, selector: (
            []
            if selector == "//*[@role='dialog']"
            or "media-editor" in selector
            else [caption_box]
        )
        driver.execute_script.return_value = preview_container

        self.assertIs(_media_dialog(driver), preview_container)
        self.assertEqual(len(driver.execute_script.call_args.args), 1)
        self.assertIn(
            "data-testid*=\"send\"",
            driver.execute_script.call_args.args[0],
        )

    def test_media_preview_is_detected_by_media_editor_canvas(self):
        canvas = Mock()
        canvas.is_displayed.return_value = True
        canvas.get_attribute.return_value = "media-editor-canvas"
        editor_container = Mock()
        editor_container.is_displayed.return_value = True
        unrelated_dialog = Mock()
        unrelated_dialog.is_displayed.return_value = True
        driver = Mock()
        driver.find_elements.side_effect = lambda by, selector: (
            [canvas]
            if "media-editor" in selector
            else [unrelated_dialog]
            if selector == "//*[@role='dialog']"
            else []
        )
        driver.execute_script.return_value = editor_container

        self.assertIs(_media_dialog(driver), editor_container)
        self.assertIsNot(_media_dialog(driver), unrelated_dialog)
        self.assertEqual(
            driver.execute_script.call_args.args[1],
            canvas,
        )
        self.assertIn(
            "node.querySelectorAll",
            driver.execute_script.call_args.args[0],
        )

    def test_media_dialog_ignores_unrelated_whatsapp_tooltip(self):
        unrelated_dialog = Mock()
        unrelated_dialog.is_displayed.return_value = True
        unrelated_dialog.find_elements.return_value = []
        driver = Mock()
        driver.find_elements.side_effect = lambda _by, selector: (
            [unrelated_dialog]
            if selector == "//*[@role='dialog']"
            else []
        )
        driver.execute_script.return_value = False

        self.assertFalse(_media_dialog(driver))

    def test_media_send_button_is_recognized_by_nested_send_icon(self):
        send_button = Mock()
        send_button.text = ""
        send_button.get_attribute.return_value = None
        send_button.is_displayed.return_value = True
        send_icon = Mock()
        send_icon.get_attribute.return_value = "send"
        send_button.find_elements.return_value = [send_icon]
        preview_container = Mock()
        preview_container.find_elements.return_value = [send_button]

        self.assertIs(_send_button(preview_container), send_button)

    def test_media_send_button_is_recognized_by_accessible_label(self):
        send_button = Mock()
        send_button.text = ""
        send_button.get_attribute.side_effect = lambda name: (
            "Enviar 1 item selecionado"
            if name == "aria-label"
            else None
        )
        send_button.find_elements.return_value = []
        send_button.is_displayed.return_value = True
        media_dialog = Mock()
        media_dialog.find_elements.return_value = [send_button]

        result = _send_button(media_dialog)

        self.assertIs(result, send_button)
        self.assertIn(
            "[aria-label*='Enviar']",
            media_dialog.find_elements.call_args.args[1],
        )

    def test_media_caption_lookup_prefers_media_caption_over_conversation_box(self):
        compose_box = Mock()
        compose_box.is_displayed.return_value = True
        compose_box.get_attribute.side_effect = lambda name: (
            "conversation-compose-box-input"
            if name == "data-testid"
            else "Digite uma mensagem para o grupo Teste Geoex"
            if name == "aria-label"
            else None
        )
        caption_box = Mock()
        caption_box.is_displayed.return_value = True
        caption_box.get_attribute.side_effect = lambda name: (
            "media-caption-input-container"
            if name == "data-testid"
            else "Digite uma mensagem"
            if name == "aria-label"
            else None
        )
        driver = Mock()
        driver.find_elements.return_value = [compose_box, caption_box]

        result = _media_caption_box(driver)

        self.assertIs(result, caption_box)

    def test_media_caption_lookup_does_not_use_the_conversation_composer(self):
        compose_box = Mock()
        compose_box.is_displayed.return_value = True
        compose_box.get_attribute.side_effect = lambda name: (
            "conversation-compose-box-input"
            if name == "data-testid"
            else "Digite uma mensagem para o grupo Teste Geoex"
            if name == "aria-label"
            else None
        )
        driver = Mock()
        driver.find_elements.return_value = [compose_box]

        self.assertFalse(_media_caption_box(driver))

    def test_multiple_photos_use_photo_video_menu_and_send_one_caption(self):
        with tempfile.TemporaryDirectory() as directory:
            images = [
                Path(directory) / "foto-1.jpg",
                Path(directory) / "foto-2.jpg",
            ]
            for image in images:
                image.write_bytes(b"original image")
            driver = Mock()
            file_input = Mock()
            file_input.get_property.return_value = True
            dialog = Mock()
            dialog.is_displayed.return_value = True
            caption_box = Mock()
            caption_box.is_displayed.return_value = True
            dialog.find_elements.return_value = [caption_box]
            send_button = Mock()
            media_dialog_calls = iter([dialog, dialog, dialog, False])

            with (
                patch("whatsapp._click_attachment_button"),
                patch("whatsapp._wait_for_conversation_compose_box"),
                patch("whatsapp._click_media_menu_item"),
                patch("whatsapp._find_file_input", return_value=file_input),
                patch("whatsapp._conversation_compose_box", return_value=Mock()),
                patch("whatsapp._media_caption_box", return_value=caption_box),
                patch(
                    "whatsapp._media_dialog",
                    side_effect=lambda _driver: next(media_dialog_calls),
                ),
                patch("whatsapp._send_button", return_value=send_button),
                patch(
                    "whatsapp.WebDriverWait",
                    return_value=Mock(
                        until=lambda condition: condition(driver)
                    ),
                ),
                patch("whatsapp._media_message_states", return_value=[]),
                patch("whatsapp._wait_for_media_sent") as wait_for_sent,
            ):
                _send_images_with_caption(
                    driver, images, "Primeira linha\nSegunda linha"
                )

        self.assertEqual(
            [
                call
                for call in driver.execute_script.call_args_list
                if call.args[0] == "arguments[0].click()"
            ],
            [unittest.mock.call("arguments[0].click()", send_button)],
        )
        file_input.send_keys.assert_called_once_with(
            "\n".join(str(image.resolve()) for image in images)
        )
        self.assertEqual(
            caption_box.send_keys.call_args_list,
            [
                unittest.mock.call("Primeira linha"),
                unittest.mock.call(Keys.SHIFT, Keys.ENTER),
                unittest.mock.call("Segunda linha"),
            ],
        )
        self.assertEqual(
            len(
                [
                    call
                    for call in driver.execute_script.call_args_list
                    if call.args[0] == "arguments[0].click()"
                ]
            ),
            1,
        )
        wait_for_sent.assert_called_once_with(
            driver, "Primeira linha\nSegunda linha", set()
        )

    def test_single_photo_uses_photo_video_menu_and_sends_caption(self):
        with tempfile.TemporaryDirectory() as directory:
            image = Path(directory) / "foto.jpg"
            image.write_bytes(b"original image")
            driver = Mock()
            file_input = Mock()
            file_input.get_property.return_value = True
            dialog = Mock()
            dialog.is_displayed.return_value = True
            caption_box = Mock()
            caption_box.is_displayed.return_value = True
            send_button = Mock()
            media_dialog_calls = iter([dialog, dialog, False])

            with (
                patch("whatsapp._wait_for_conversation_compose_box"),
                patch("whatsapp._click_attachment_button") as click_attach,
                patch("whatsapp._click_media_menu_item") as click_media,
                patch("whatsapp._conversation_compose_box", return_value=Mock()),
                patch(
                    "whatsapp._find_file_input",
                    return_value=file_input,
                ) as find_input,
                patch("whatsapp._media_caption_box", return_value=caption_box),
                patch(
                    "whatsapp._media_dialog",
                    side_effect=lambda _driver: next(media_dialog_calls),
                ),
                patch("whatsapp._send_button", return_value=send_button),
                patch(
                    "whatsapp.WebDriverWait",
                    return_value=Mock(
                        until=lambda condition: condition(driver)
                    ),
                ),
                patch("whatsapp._media_message_states", return_value=[]),
                patch("whatsapp._wait_for_media_sent") as wait_for_sent,
            ):
                _send_images_with_caption(driver, [image], "Nota 123")

        click_attach.assert_called_once_with(driver)
        click_media.assert_called_once_with(driver)
        find_input.assert_called_once_with(driver, images_only=True)
        file_input.send_keys.assert_called_once_with(str(image.resolve()))
        caption_box.send_keys.assert_called_once_with("Nota 123")
        self.assertIn(
            unittest.mock.call("arguments[0].click()", send_button),
            driver.execute_script.call_args_list,
        )
        wait_for_sent.assert_called_once_with(driver, "Nota 123", set())

    def test_wait_for_media_sent_requires_a_new_confirmed_caption_message(self):
        driver = Mock()
        message = {
            "id": "new-message",
            "text": "Nota: 123\nDescrição da nota",
            "hasMedia": True,
            "sent": True,
        }

        timeouts = []

        class ImmediateWait:
            def __init__(self, _driver, timeout):
                timeouts.append(timeout)

            def until(self, condition):
                return condition(driver)

        with (
            patch("whatsapp._media_dialog", return_value=False),
            patch("whatsapp._media_message_states", return_value=[message]),
            patch("whatsapp.WebDriverWait", ImmediateWait),
        ):
            _wait_for_media_sent(driver, "Nota: 123\nDescrição da nota", set())

        self.assertEqual(timeouts, [300])

    def test_multiple_photos_fail_before_upload_if_input_lacks_multiple(self):
        with tempfile.TemporaryDirectory() as directory:
            images = [Path(directory) / "one.jpg", Path(directory) / "two.jpg"]
            driver = Mock()
            file_input = Mock()
            file_input.get_property.return_value = False
            with (
                patch("whatsapp._click_attachment_button"),
                patch("whatsapp._wait_for_conversation_compose_box"),
                patch("whatsapp._click_media_menu_item"),
                patch("whatsapp._find_file_input", return_value=file_input),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "não aceita múltiplos arquivos"
                ):
                    _send_images_with_caption(
                        driver, images, "Descrição da nota"
                    )

        file_input.send_keys.assert_not_called()
        self.assertFalse(
            any(
                call.args[0] == "arguments[0].click()"
                for call in driver.execute_script.call_args_list
            )
        )

    def test_missing_caption_fails_without_sending_media_or_separate_text(self):
        with tempfile.TemporaryDirectory() as directory:
            image = Path(directory) / "foto.jpg"
            image.write_bytes(b"original image")
            driver = Mock()
            file_input = Mock()
            file_input.get_property.return_value = True
            media_editor = Mock()
            media_editor.find_elements.return_value = []

            class ImmediateWait:
                def __init__(self, _driver, _timeout):
                    pass

                def until(self, condition):
                    result = condition(driver)
                    if not result:
                        raise TimeoutException()
                    return result

            with (
                patch("whatsapp._click_attachment_button"),
                patch("whatsapp._wait_for_conversation_compose_box"),
                patch("whatsapp._click_media_menu_item"),
                patch("whatsapp._find_file_input", return_value=file_input),
                patch("whatsapp._media_dialog", return_value=media_editor),
                patch("whatsapp._media_caption_box", return_value=False),
                patch("whatsapp._media_preview_diagnostics", return_value="{}"),
                patch("whatsapp.WebDriverWait", ImmediateWait),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "campo da descrição"
                ):
                    _send_images_with_caption(
                        driver, [image], "Descrição da nota"
                    )

        self.assertFalse(
            any(
                call.args[0] == "arguments[0].click()"
                for call in driver.execute_script.call_args_list
            )
        )

    def test_sends_images_then_full_zip_and_skips_identical_repeat(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            note_dir = output_dir / "123"
            note_dir.mkdir(parents=True)
            (output_dir / "relatorio_processamento.csv").write_text(
                "nota;status\n123;Concluída\n456;Sem imagens\n",
                encoding="utf-8",
            )
            (note_dir / "descricao.txt").write_text("Nota: 123\n", encoding="utf-8")
            (note_dir / "123_foto.jpg").write_bytes(b"image data")
            empty_note_dir = output_dir / "456"
            empty_note_dir.mkdir()
            (empty_note_dir / "descricao.txt").write_text(
                "Nota: 456\n",
                encoding="utf-8",
            )
            driver = Mock()
            report_rows = {
                "123": {
                    "status": "Concluída",
                    "motivo_nao_conclusao": "Conta paga",
                },
                "456": {
                    "status": "Sem imagens",
                    "motivo_nao_conclusao": "",
                },
                "789": {
                    "status": "Erro",
                    "motivo_nao_conclusao": "",
                },
            }

            with (
                patch("whatsapp._create_browser", return_value=driver),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group") as open_group,
                patch("whatsapp._send_media") as send_media,
                patch("whatsapp._send_document") as send_document,
            ):
                process_events = []
                send_document.side_effect = lambda *_args: process_events.append(
                    "zip_confirmed"
                )
                driver.quit.side_effect = lambda: process_events.append(
                    "browser_closed"
                )
                confirmation_prompts = []
                progress_updates = []
                enviar_respostas(
                    output_dir,
                    report_rows,
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda prompt: (
                        confirmation_prompts.append(prompt) or "s"
                    ),
                    progress_fn=progress_updates.append,
                )

            self.assertEqual(
                progress_updates,
                [
                    {"whatsapp_sent": 0, "whatsapp_total": 1},
                    {"whatsapp_sent": 1, "whatsapp_total": 1},
                ],
            )
            self.assertEqual(
                confirmation_prompts,
                [
                    "Confirme que o grupo aberto é "
                    f"'{DEFAULT_WHATSAPP_GROUP}' e autorize os envios [s/N]: "
                ],
            )
            open_group.assert_called_once_with(driver, DEFAULT_WHATSAPP_GROUP)
            send_media.assert_called_once()
            media_args = send_media.call_args.args
            self.assertEqual(media_args[0], driver)
            self.assertEqual(media_args[1], [note_dir / "123_foto.jpg"])
            self.assertIn("Motivo do impedimento: Conta paga", media_args[2])
            send_document.assert_called_once_with(driver, root / "Respostas.zip")
            driver.quit.assert_called_once()
            self.assertEqual(
                process_events,
                ["zip_confirmed", "browser_closed"],
            )
            with zipfile.ZipFile(root / "Respostas.zip") as archive:
                self.assertIn("123/123_foto.jpg", archive.namelist())
                self.assertIn("456/descricao.txt", archive.namelist())
                self.assertIn(
                    "456",
                    archive.read("relatorio_processamento.csv").decode(),
                )

            with patch("whatsapp._create_browser") as create_browser:
                enviar_respostas(
                    output_dir,
                    report_rows,
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda _prompt: self.fail(
                        "Already delivered content must not request confirmation."
                    ),
                )

            create_browser.assert_not_called()

    def test_sends_at_most_two_images_per_note_but_keeps_all_in_zip(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            note_dir = output_dir / "123"
            note_dir.mkdir(parents=True)
            (output_dir / "relatorio_processamento.csv").write_text(
                "nota;status\n123;Concluída\n",
                encoding="utf-8",
            )
            (note_dir / "descricao.txt").write_text(
                "Nota: 123\n",
                encoding="utf-8",
            )
            images = [
                note_dir / f"123_foto-{index}.jpg"
                for index in range(1, 4)
            ]
            for image in images:
                image.write_bytes(image.name.encode())

            driver = Mock()
            with (
                patch("whatsapp._create_browser", return_value=driver),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch("whatsapp._send_media") as send_media,
                patch("whatsapp._send_document"),
            ):
                enviar_respostas(
                    output_dir,
                    {
                        "123": {
                            "status": "Concluída",
                            "motivo_nao_conclusao": "",
                        }
                    },
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda _prompt: "s",
                )

            self.assertEqual(send_media.call_count, 1)
            self.assertEqual(send_media.call_args.args[1], images[:2])
            with zipfile.ZipFile(root / "Respostas.zip") as archive:
                self.assertEqual(
                    {
                        name
                        for name in archive.namelist()
                        if name.startswith("123/") and name.endswith(".jpg")
                    },
                    {f"123/{image.name}" for image in images},
                )

    def test_unconfirmed_note_requires_user_check_before_retry(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            note_dir = output_dir / "123"
            note_dir.mkdir(parents=True)
            (output_dir / "relatorio_processamento.csv").write_text(
                "nota;status\n123;Concluída\n",
                encoding="utf-8",
            )
            (note_dir / "descricao.txt").write_text(
                "Nota: 123\n",
                encoding="utf-8",
            )
            (note_dir / "123_foto.jpg").write_bytes(b"image")

            with (
                patch("whatsapp._create_browser", return_value=Mock()),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch(
                    "whatsapp._send_media",
                    side_effect=RuntimeError("confirmação não recebida"),
                ),
                patch("whatsapp._send_document"),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "confirmação não recebida"
                ):
                    enviar_respostas(
                        output_dir,
                        {
                            "123": {
                                "status": "Concluída",
                                "motivo_nao_conclusao": "",
                            }
                        },
                        DEFAULT_WHATSAPP_GROUP,
                        input_fn=lambda _prompt: "s",
                    )

            retry_send = Mock()
            retry_document = Mock()
            prompts = []
            with (
                patch("whatsapp._create_browser", return_value=Mock()),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch("whatsapp._send_media", retry_send),
                patch("whatsapp._send_document", retry_document),
            ):
                enviar_respostas(
                    output_dir,
                    {
                        "123": {
                            "status": "Concluída",
                            "motivo_nao_conclusao": "",
                        }
                    },
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda prompt: (
                        prompts.append(prompt) or ("s" if len(prompts) == 1 else "n")
                    ),
                )

            self.assertEqual(retry_send.call_count, 0)
            self.assertEqual(retry_document.call_count, 1)
            self.assertEqual(len(prompts), 2)
            self.assertIn("não foi confirmada", prompts[1])

    def test_resumes_after_partial_failure_without_duplicating_sent_notes(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            output_dir = root / "Respostas"
            report_rows = {}
            for note in ("123", "456"):
                note_dir = output_dir / note
                note_dir.mkdir(parents=True)
                (note_dir / "descricao.txt").write_text(
                    f"Nota: {note}\n",
                    encoding="utf-8",
                )
                (note_dir / f"{note}_foto.jpg").write_bytes(
                    f"image {note}".encode()
                )
                report_rows[note] = {
                    "status": "Concluída",
                    "motivo_nao_conclusao": "",
                }

            first_driver = Mock()
            resume_driver = Mock()
            with (
                patch(
                    "whatsapp._create_browser",
                    return_value=first_driver,
                ),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch(
                    "whatsapp._send_media",
                    side_effect=[None, RuntimeError("falha simulada")],
                ) as first_run_send,
                patch("whatsapp._send_document"),
            ):
                with self.assertRaisesRegex(RuntimeError, "falha simulada"):
                    enviar_respostas(
                        output_dir,
                        report_rows,
                        DEFAULT_WHATSAPP_GROUP,
                        input_fn=lambda _prompt: "s",
                    )

            self.assertEqual(first_run_send.call_count, 2)
            first_driver.quit.assert_called_once()

            with (
                patch(
                    "whatsapp._create_browser",
                    return_value=resume_driver,
                ),
                patch("whatsapp._wait_for_search_input"),
                patch("whatsapp._open_group"),
                patch("whatsapp._send_media") as resume_send,
                patch("whatsapp._send_document") as send_document,
            ):
                enviar_respostas(
                    output_dir,
                    report_rows,
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda _prompt: "s",
                )

            self.assertEqual(resume_send.call_count, 1)
            self.assertEqual(
                resume_send.call_args.args[1],
                [output_dir / "456" / "456_foto.jpg"],
            )
            send_document.assert_called_once_with(
                resume_driver, root / "Respostas.zip"
            )
            resume_driver.quit.assert_called_once()

            with patch("whatsapp._create_browser") as create_browser:
                enviar_respostas(
                    output_dir,
                    report_rows,
                    DEFAULT_WHATSAPP_GROUP,
                    input_fn=lambda _prompt: self.fail(
                        "Identical notes and ZIP must not be sent again."
                    ),
                )

            create_browser.assert_not_called()

class SalesforceDownloadTests(unittest.TestCase):
    def test_files_button_is_clicked_atomically_inside_shadow_dom(self):
        driver = Mock()
        driver.execute_script.return_value = True

        result = _click_files_download_button(driver)

        self.assertTrue(result)
        script = driver.execute_script.call_args.args[0]
        self.assertIn("element.shadowRoot", script)
        self.assertIn("baixar arquivos", script)
        self.assertIn("aria-disabled", script)
        self.assertIn("button.click()", script)

    def test_files_button_search_retries_after_stale_reference(self):
        driver = Mock()
        driver.execute_script.side_effect = StaleElementReferenceException(
            "button was replaced"
        )

        self.assertFalse(_click_files_download_button(driver))

    def test_file_modal_is_closed_after_download_or_no_images(self):
        driver = Mock()
        driver.execute_script.side_effect = ["clicked", False]
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        with patch("salesforce.WebDriverWait", return_value=wait):
            self.assertTrue(_fechar_modal_arquivos(driver))

        self.assertIn("closeButton.click()", driver.execute_script.call_args_list[0].args[0])

    def test_open_file_modal_without_close_control_is_reported(self):
        driver = Mock()
        driver.execute_script.return_value = "missing-close"

        with self.assertRaisesRegex(RuntimeError, "botão para fechá-la"):
            _fechar_modal_arquivos(driver)

    def test_file_modal_is_left_open_when_download_processing_fails(self):
        driver = Mock()
        with (
            patch(
                "salesforce._baixar_arquivos_relacionados_impl",
                side_effect=RuntimeError("download failed"),
            ),
            patch("salesforce._fechar_modal_arquivos") as close_modal,
        ):
            with self.assertRaisesRegex(RuntimeError, "download failed"):
                _baixar_arquivos_relacionados(
                    driver,
                    Mock(),
                    "1030177305",
                    Path("."),
                )

        close_modal.assert_not_called()

    def test_modal_selection_and_download_are_performed_atomically(self):
        driver = Mock()
        driver.execute_script.return_value = {"started": True}

        result = _select_and_download_modal_images(driver)

        self.assertEqual(result, {"started": True})
        script = driver.execute_script.call_args.args[0]
        self.assertIn("input[type=\"checkbox\"]", script)
        self.assertIn("rows[index].checkbox.click()", script)
        self.assertIn("rows.some(row => !row.checkbox.checked)", script)
        self.assertIn("downloadButton.click()", script)

    def test_modal_selection_retries_after_stale_reference(self):
        driver = Mock()
        driver.execute_script.side_effect = StaleElementReferenceException(
            "modal row was replaced"
        )

        self.assertFalse(_select_and_download_modal_images(driver))

    def test_active_salesforce_record_tab_can_be_closed_without_closing_chrome(self):
        driver = Mock()
        tab = Mock()
        close_button = Mock()
        driver.execute_script.side_effect = [
            (tab, close_button),
            None,
            StaleElementReferenceException("tab was closed"),
        ]
        wait = Mock()
        wait.until.side_effect = lambda condition: condition(driver)

        with patch("salesforce.WebDriverWait", return_value=wait):
            self.assertTrue(_fechar_aba_registro_ativa(driver))

        driver.execute_script.assert_any_call(
            "arguments[0].click()",
            close_button,
        )
        script = driver.execute_script.call_args_list[0].args[0]
        self.assertIn('[role="tab"][aria-selected="true"]', script)
        self.assertIn("ordem de servi[cç]o", script)
        self.assertIn("service appointment", script)
        self.assertIn("return [activeTab, closeButton]", script)

    def test_empty_zip_returns_no_images_without_failing(self):
        with tempfile.TemporaryDirectory() as directory:
            destination = Path(directory)
            archive_path = destination / "download.zip"
            with zipfile.ZipFile(archive_path, "w") as archive:
                archive.writestr("readme.txt", "no photos")

            self.assertEqual(
                _extract_downloaded_images(
                    [archive_path],
                    "1030177305",
                    destination,
                ),
                [],
            )
            self.assertFalse(archive_path.exists())

    def test_corrupt_zip_is_reported_instead_of_marked_as_no_images(self):
        with tempfile.TemporaryDirectory() as directory:
            destination = Path(directory)
            archive_path = destination / "download.zip"
            archive_path.write_bytes(b"not a zip archive")

            with self.assertRaisesRegex(RuntimeError, "Não foi possível extrair"):
                _extract_downloaded_images(
                    [archive_path],
                    "1030177305",
                    destination,
                )

            self.assertTrue(archive_path.exists())

    def test_empty_attachments_are_reported_as_no_images(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch("salesforce._abrir_aba_relacionados"),
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch("salesforce._abrir_compromisso_servico"),
                patch("salesforce._ler_motivo", return_value=""),
                patch("salesforce._aguardar_status_wfm", return_value="Incompleto"),
                patch(
                    "salesforce._fechar_aba_registro_ativa",
                    return_value=True,
                ) as close_record_tab,
                patch("salesforce._baixar_arquivos_relacionados", return_value=[]),
            ):
                result = _processar_nota(
                    driver,
                    Path(directory),
                    "1030177305",
                )

            self.assertEqual(result.status, "Sem imagens")
            self.assertEqual(result.arquivos, [])
            self.assertEqual(result.erro, "")
            close_record_tab.assert_called_once_with(driver)

    def test_opens_related_service_appointment_before_downloading_files(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            events = []
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch(
                    "salesforce._abrir_aba_relacionados",
                    side_effect=lambda *_args: events.append("related"),
                ) as open_related,
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch(
                    "salesforce._abrir_compromisso_servico",
                    side_effect=lambda *_args: events.append("appointment"),
                ) as open_appointment,
                patch("salesforce._ler_motivo", return_value=""),
                patch(
                    "salesforce._fechar_aba_registro_ativa",
                    return_value=True,
                ) as close_record_tab,
                patch(
                    "salesforce._baixar_arquivos_relacionados",
                    side_effect=lambda *_args: events.append("download")
                    or ["1030177305_foto.jpg"],
                ) as download_files,
            ):
                result = _processar_nota(
                    driver,
                    Path(directory),
                    "1030177305",
                )

            self.assertEqual(result.status, "Concluída")
            self.assertEqual(result.arquivos, ["1030177305_foto.jpg"])
            self.assertEqual(
                events,
                ["related", "appointment", "download"],
            )
            open_related.assert_called_once()
            open_appointment.assert_called_once()
            download_files.assert_called_once()
            driver.get.assert_not_called()
            close_record_tab.assert_called_once_with(driver)

    def test_prefers_related_service_appointment_status(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch("salesforce._abrir_aba_relacionados"),
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch(
                    "salesforce._status_compromisso_relacionado",
                    return_value="Cancelado",
                ) as read_related_status,
                patch("salesforce._abrir_compromisso_servico"),
                patch("salesforce._ler_motivo", return_value=""),
                patch(
                    "salesforce._aguardar_status_wfm",
                ) as read_status,
                patch("salesforce._fechar_aba_registro_ativa", return_value=True),
                patch(
                    "salesforce._baixar_arquivos_relacionados",
                    return_value=["123_foto.jpg"],
                ),
            ):
                result = _processar_nota(driver, Path(directory), "123")

        self.assertEqual(result.status_wfm, "Cancelado")
        read_related_status.assert_called_once_with(
            driver,
            "https://example.lightning.force.com/lightning/r/"
            "08pRo000000000001/view",
        )
        read_status.assert_not_called()

    def test_falls_back_to_service_appointment_status_when_related_card_is_empty(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch("salesforce._abrir_aba_relacionados"),
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch(
                    "salesforce._status_compromisso_relacionado",
                    return_value="",
                ),
                patch("salesforce._abrir_compromisso_servico"),
                patch("salesforce._ler_motivo", return_value=""),
                patch(
                    "salesforce._aguardar_status_wfm",
                    return_value="Incompleto",
                ) as read_status,
                patch("salesforce._fechar_aba_registro_ativa", return_value=True),
                patch(
                    "salesforce._baixar_arquivos_relacionados",
                    return_value=["123_foto.jpg"],
                ),
            ):
                result = _processar_nota(driver, Path(directory), "123")

        self.assertEqual(result.status_wfm, "Incompleto")
        read_status.assert_called_once_with(driver)

    def test_refreshes_wfm_status_without_redownloading_completed_files(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch("salesforce._abrir_aba_relacionados"),
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch("salesforce._abrir_compromisso_servico"),
                patch("salesforce._ler_status_wfm", return_value="Incompleto"),
                patch(
                    "salesforce._fechar_aba_registro_ativa",
                    return_value=True,
                ),
                patch(
                    "salesforce._baixar_arquivos_relacionados"
                ) as download_files,
            ):
                result = _processar_nota(
                    driver,
                    Path(directory),
                    "123",
                    status_only_status="Concluída",
                )

        self.assertEqual(result.status, "Concluída")
        self.assertEqual(result.status_wfm, "Incompleto")
        self.assertEqual(result.arquivos, [])
        download_files.assert_not_called()
        driver.execute_cdp_cmd.assert_not_called()

    def test_reports_missing_wfm_status_without_changing_download_status(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch("salesforce._abrir_aba_relacionados"),
                patch(
                    "salesforce._compromissos_relacionados",
                    return_value=[
                        "https://example.lightning.force.com/lightning/r/"
                        "08pRo000000000001/view"
                    ],
                ),
                patch("salesforce._abrir_compromisso_servico"),
                patch("salesforce._aguardar_status_wfm", return_value=""),
                patch("salesforce._fechar_aba_registro_ativa", return_value=True),
                patch("salesforce._baixar_arquivos_relacionados") as download_files,
            ):
                result = _processar_nota(
                    driver,
                    Path(directory),
                    "123",
                    status_only_status="Sem imagens",
                )

        self.assertEqual(result.status, "Sem imagens")
        self.assertIn("Não foi possível ler o campo Status", result.erro)
        download_files.assert_not_called()

    def test_empty_file_modal_returns_no_images_without_clicking_download(self):
        close_button = Mock()
        modal = Mock()
        modal.is_displayed.return_value = True
        modal.text = "Nenhum arquivo"

        def modal_elements(_by, selector):
            if selector == ".//button[contains(., 'Cancelar e fechar')]":
                return [close_button]
            return []

        modal.find_elements.side_effect = modal_elements

        initial_wait = Mock()
        initial_wait.until.return_value = True
        modal_wait = Mock()
        modal_wait.until.side_effect = lambda condition: condition(driver)
        file_list_wait = Mock()
        file_list_wait.until.side_effect = lambda condition: condition(driver)
        driver = Mock()

        with (
            tempfile.TemporaryDirectory() as directory,
            patch(
                "salesforce.WebDriverWait",
                side_effect=[modal_wait, file_list_wait],
            ),
            patch("salesforce._fechar_modal_arquivos"),
            patch("salesforce._visible_file_modal", return_value=True),
            patch(
                "salesforce._select_and_download_modal_images",
                return_value={"empty": True},
            ),
        ):
            result = _baixar_arquivos_relacionados(
                driver,
                initial_wait,
                "1030177305",
                Path(directory),
            )
        self.assertEqual(result, [])

    def test_waits_for_modal_file_rows_before_selecting_and_downloading(self):
        def create_zip():
            with zipfile.ZipFile(Path(directory) / "download.zip", "w") as archive:
                archive.writestr("equipe/foto.jpg", b"image")
                archive.writestr("equipe/relatorio.pdf", b"document")

        initial_wait = Mock()
        initial_wait.until.return_value = True
        modal_wait = Mock()
        modal_wait.until.side_effect = lambda condition: condition(driver)
        file_list_wait = Mock()
        file_list_wait.until.side_effect = lambda condition: condition(driver)
        driver = Mock()

        with (
            tempfile.TemporaryDirectory() as directory,
            patch(
                "salesforce.WebDriverWait",
                side_effect=[modal_wait, file_list_wait],
            ),
            patch("salesforce.time.monotonic", side_effect=[0, 0, 0, 3, 3]),
            patch("salesforce.time.sleep"),
            patch("salesforce._fechar_modal_arquivos"),
            patch("salesforce._visible_file_modal", return_value=True),
            patch(
                "salesforce._select_and_download_modal_images",
                side_effect=lambda _driver: (create_zip() or {"started": True}),
            ) as select_and_download,
        ):
            result = _baixar_arquivos_relacionados(
                driver,
                initial_wait,
                "1030177305",
                Path(directory),
            )

            self.assertEqual(result, ["1030177305_foto.jpg"])
            self.assertEqual(
                (Path(directory) / "1030177305_foto.jpg").read_bytes(),
                b"image",
            )
            self.assertFalse((Path(directory) / "download.zip").exists())

        select_and_download.assert_called_once_with(driver)

    def test_direct_download_from_files_button_is_extracted_without_modal(self):
        def create_zip():
            with zipfile.ZipFile(Path(directory) / "download.zip", "w") as archive:
                archive.writestr("equipe/foto.jpg", b"image")
                archive.writestr("equipe/relatorio.pdf", b"document")

        initial_wait = Mock()
        initial_wait.until.side_effect = lambda _condition: (
            create_zip() or True
        )
        download_wait = Mock()
        download_wait.until.side_effect = lambda condition: condition(driver)
        driver = Mock()
        driver.find_elements.return_value = []

        with (
            tempfile.TemporaryDirectory() as directory,
            patch("salesforce.WebDriverWait", return_value=download_wait),
            patch("salesforce.time.monotonic", side_effect=[0, 0, 0, 3, 3]),
            patch("salesforce.time.sleep"),
            patch("salesforce._fechar_modal_arquivos"),
            patch("salesforce._visible_file_modal", return_value=False),
        ):
            result = _baixar_arquivos_relacionados(
                driver,
                initial_wait,
                "1030177305",
                Path(directory),
            )

            self.assertEqual(result, ["1030177305_foto.jpg"])
            self.assertEqual(
                (Path(directory) / "1030177305_foto.jpg").read_bytes(),
                b"image",
            )
            self.assertFalse((Path(directory) / "download.zip").exists())

        driver.find_elements.assert_not_called()

    def test_empty_file_table_with_headers_returns_no_images(self):
        close_button = Mock()
        modal = Mock()
        modal.is_displayed.return_value = True
        modal.text = "Arquivo Tipo Nenhum arquivo Baixar"
        modal.find_elements.side_effect = lambda _by, selector: (
            [Mock()]
            if selector == ".//button[normalize-space(.)='Baixar']"
            else [close_button]
            if selector == ".//button[contains(., 'Cancelar e fechar')]"
            else []
        )
        initial_wait = Mock()
        initial_wait.until.return_value = True
        modal_wait = Mock()
        modal_wait.until.side_effect = lambda condition: condition(driver)
        file_list_wait = Mock()
        file_list_wait.until.side_effect = lambda condition: condition(driver)
        driver = Mock()

        with (
            tempfile.TemporaryDirectory() as directory,
            patch(
                "salesforce.WebDriverWait",
                side_effect=[modal_wait, file_list_wait],
            ),
            patch("salesforce._fechar_modal_arquivos"),
            patch("salesforce._visible_file_modal", return_value=True),
            patch(
                "salesforce._select_and_download_modal_images",
                return_value={"empty": True},
            ),
        ):
            result = _baixar_arquivos_relacionados(
                driver,
                initial_wait,
                "1030177305",
                Path(directory),
            )

        self.assertEqual(result, [])

    def test_reports_failure_to_open_the_related_tab(self):
        with tempfile.TemporaryDirectory() as directory:
            driver = Mock()
            driver.current_url = (
                "https://example.lightning.force.com/"
                "lightning/r/WorkOrder/123/view"
            )
            with (
                patch("salesforce.WebDriverWait", return_value=Mock()),
                patch("salesforce._buscar_ordem"),
                patch(
                    "salesforce._abrir_aba_relacionados",
                    side_effect=RuntimeError("aba Relacionados indisponível"),
                ),
                patch("salesforce._fechar_aba_registro_ativa", return_value=True),
                patch("salesforce._compromissos_relacionados"),
                patch("salesforce._ler_motivo", return_value=""),
                patch(
                    "salesforce._baixar_arquivos_relacionados"
                ) as download_files,
            ):
                result = _processar_nota(
                    driver,
                    Path(directory),
                    "1030177305",
                )

            self.assertEqual(result.status, "Erro")
            self.assertEqual(result.erro, "aba Relacionados indisponível")
            download_files.assert_not_called()


if __name__ == "__main__":
    unittest.main()
