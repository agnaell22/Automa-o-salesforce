import hashlib
import json
import os
import tempfile
import unicodedata
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webelement import WebElement
from selenium.webdriver.support.ui import WebDriverWait


LOGIN_TIMEOUT_SECONDS = 300
PAGE_TIMEOUT_SECONDS = 30
DOCUMENT_SEND_TIMEOUT_SECONDS = 300
DOCUMENT_SEND_MAX_TIMEOUT_SECONDS = 3600
DOCUMENT_UPLOAD_MIN_RATE_BYTES_PER_SECOND = 256 * 1024
MEDIA_SEND_TIMEOUT_SECONDS = 300
CAPTION_FIELD_TIMEOUT_SECONDS = PAGE_TIMEOUT_SECONDS
MEDIA_MENU_TIMEOUT_SECONDS = 10
SUCCESSFUL_SALESFORCE_STATUSES = frozenset({"Concluída"})
WHATSAPP_STATE_VERSION = 2
MAX_WHATSAPP_IMAGES_PER_NOTE = 2
IMAGE_EXTENSIONS = frozenset(
    {".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".bmp"}
)


def create_responses_archive(output_dir: Path) -> Path:
    if not output_dir.is_dir():
        raise FileNotFoundError(f"Pasta de respostas não encontrada: {output_dir}")

    archive_path = output_dir.parent / f"{output_dir.name}.zip"
    file_descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{archive_path.stem}_",
        suffix=".tmp",
        dir=archive_path.parent,
    )
    os.close(file_descriptor)
    try:
        with zipfile.ZipFile(
            temporary_name,
            "w",
            compression=zipfile.ZIP_DEFLATED,
        ) as archive:
            files = sorted(
                path
                for path in output_dir.rglob("*")
                if path.is_file() and not path.is_symlink()
            )
            for path in files:
                relative_path = path.relative_to(output_dir).as_posix()
                info = zipfile.ZipInfo(
                    relative_path,
                    date_time=(1980, 1, 1, 0, 0, 0),
                )
                info.compress_type = zipfile.ZIP_DEFLATED
                archive.writestr(info, path.read_bytes())
        os.replace(temporary_name, archive_path)
    finally:
        if os.path.exists(temporary_name):
            os.remove(temporary_name)
    return archive_path


def _state_path(output_dir: Path) -> Path:
    return output_dir.parent / f".{output_dir.name}_whatsapp_state.json"


def _load_state(state_path: Path) -> dict[str, Any]:
    if not state_path.exists():
        return {
            "version": WHATSAPP_STATE_VERSION,
            "notes": {},
            "pending_notes": {},
            "archive_sha256": "",
        }
    try:
        state = json.loads(state_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as error:
        raise RuntimeError(
            f"Não foi possível ler o estado de envios do WhatsApp: {error}"
        ) from error
    if (
        not isinstance(state, dict)
        or not isinstance(state.get("notes"), dict)
        or not isinstance(state.get("pending_notes", {}), dict)
        or not isinstance(state.get("archive_sha256", ""), str)
    ):
        raise RuntimeError(
            f"O estado de envios do WhatsApp está inválido: {state_path}"
        )
    version = state.get("version")
    if version is not None and (
        not isinstance(version, int) or version not in (1, WHATSAPP_STATE_VERSION)
    ):
        raise RuntimeError(
            f"A versão do estado de envios do WhatsApp não é compatível: "
            f"{state_path}"
        )
    if version != WHATSAPP_STATE_VERSION:
        state["archive_sha256"] = ""
        state["version"] = WHATSAPP_STATE_VERSION
    state.setdefault("pending_notes", {})
    return state


def _save_state(state_path: Path, state: dict[str, Any]) -> None:
    state_path.parent.mkdir(parents=True, exist_ok=True)
    file_descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{state_path.stem}_",
        suffix=".tmp",
        dir=state_path.parent,
    )
    try:
        with os.fdopen(file_descriptor, "w", encoding="utf-8", newline="\n") as file:
            json.dump(state, file, ensure_ascii=False, indent=2)
            file.write("\n")
        os.replace(temporary_name, state_path)
    finally:
        if os.path.exists(temporary_name):
            os.remove(temporary_name)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _note_message(description_path: Path, report_row: dict[str, str]) -> str:
    if not description_path.is_file():
        raise FileNotFoundError(f"Descrição da nota não encontrada: {description_path}")
    message = description_path.read_text(encoding="utf-8").strip()
    wfm_status = (report_row.get("status_wfm") or "").strip()
    if wfm_status:
        message = f"{message}\nStatus WFM: {wfm_status}"
    reason = (report_row.get("motivo_nao_conclusao") or "").strip()
    if reason:
        message = f"{message}\nMotivo do impedimento: {reason}"
    return message


def _note_fingerprint(
    note: str,
    message: str,
    images: list[Path],
) -> str:
    digest = hashlib.sha256()
    digest.update(note.encode("utf-8"))
    digest.update(message.encode("utf-8"))
    for image in images:
        digest.update(image.name.encode("utf-8"))
        with image.open("rb") as file:
            for chunk in iter(lambda: file.read(1024 * 1024), b""):
                digest.update(chunk)
    return digest.hexdigest()


def media_delivery_progress(
    output_dir: Path,
    report_rows: dict[str, dict[str, str]],
) -> tuple[int, int]:
    state = _load_state(_state_path(output_dir))
    eligible = 0
    sent = 0
    for note, row in report_rows.items():
        if row.get("status") not in SUCCESSFUL_SALESFORCE_STATUSES:
            continue
        note_dir = output_dir / note
        images = (
            sorted(
                path
                for path in note_dir.iterdir()
                if path.is_file() and path.suffix.casefold() in IMAGE_EXTENSIONS
            )
            if note_dir.is_dir()
            else []
        )
        if not images:
            continue
        eligible += 1
        fingerprint = _note_fingerprint(
            note,
            _note_message(note_dir / "descricao.txt", row),
            images,
        )
        if (
            state["notes"].get(note) == fingerprint
            and note not in state["pending_notes"]
        ):
            sent += 1
    return eligible, sent


def _visible(element: WebElement) -> bool:
    try:
        return element.is_displayed()
    except WebDriverException:
        return False


def _search_button(driver: webdriver.Chrome) -> WebElement | bool:
    for button in driver.find_elements(By.CSS_SELECTOR, "button"):
        label = " ".join(
            (
                button.text or "",
                button.get_attribute("aria-label") or "",
                button.get_attribute("title") or "",
                button.get_attribute("data-testid") or "",
            )
        ).casefold()
        if _visible(button) and any(word in label for word in ("search", "pesquisar")):
            return button
    return False


def _search_input(driver: webdriver.Chrome) -> WebElement | bool:
    for element in driver.find_elements(
        By.CSS_SELECTOR,
        "input, [contenteditable='true']",
    ):
        label = " ".join(
            (
                element.get_attribute("aria-label") or "",
                element.get_attribute("placeholder") or "",
                element.get_attribute("data-testid") or "",
                element.get_attribute("title") or "",
            )
        ).casefold()
        if (
            _visible(element)
            and any(word in label for word in ("search", "pesquisar", "buscar"))
        ):
            return element
    return False


def _wait_for_search_input(driver: webdriver.Chrome) -> WebElement:
    def search_control(browser: webdriver.Chrome) -> tuple[str, WebElement] | bool:
        search_input = _search_input(browser)
        if search_input:
            return "input", search_input
        search_button = _search_button(browser)
        if search_button:
            return "button", search_button
        return False

    try:
        control = WebDriverWait(driver, LOGIN_TIMEOUT_SECONDS).until(search_control)
        if not control:
            raise TimeoutException("A busca do WhatsApp não apareceu.")
        control_type, control_element = control
        if control_type == "input":
            return control_element
        control_element.click()
        search_input = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
            _search_input
        )
        if not search_input:
            raise TimeoutException("O campo de busca do WhatsApp não apareceu.")
        return search_input
    except TimeoutException as error:
        raise RuntimeError(
            "O WhatsApp Web não ficou pronto. Leia o QR Code e aguarde a lista "
            "de conversas carregar no Chrome."
        ) from error


def _xpath_literal(value: str) -> str:
    if "'" not in value:
        return f"'{value}'"
    if '"' not in value:
        return f'"{value}"'
    parts = value.split("'")
    return "concat(" + ', "\'", '.join(f"'{part}'" for part in parts) + ")"


def _normalized_group_text(value: str) -> str:
    visible_text = "".join(
        character
        for character in value
        if unicodedata.category(character) != "Cf"
    )
    return " ".join(visible_text.split()).casefold()


def _open_group(driver: webdriver.Chrome, group_name: str) -> None:
    search_input = _wait_for_search_input(driver)
    try:
        search_input.click()
    except ElementClickInterceptedException:
        driver.execute_script("arguments[0].focus()", search_input)
    search_input.send_keys(Keys.CONTROL, "a")
    search_input.send_keys(group_name)
    def matching_result(browser: webdriver.Chrome) -> WebElement | bool:
        expected_name = _normalized_group_text(group_name)
        rows = browser.find_elements(
            By.CSS_SELECTOR,
            "[data-testid='cell-frame-container'], [role='listitem'], [role='row']",
        )
        for row in rows:
            try:
                if not _visible(row):
                    continue
                labels = [
                    row.text or "",
                    row.get_attribute("title") or "",
                    row.get_attribute("aria-label") or "",
                ]
                labels.extend(
                    element.text or ""
                    for element in row.find_elements(
                        By.CSS_SELECTOR,
                        "[data-testid='cell-frame-title'], [title], [aria-label]",
                    )
                    if _visible(element)
                )
                if any(
                    expected_name
                    in {
                        _normalized_group_text(line)
                        for line in label.splitlines()
                        if line.strip()
                    }
                    for label in labels
                ):
                    return row
            except StaleElementReferenceException:
                continue
        return False

    try:
        result = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(matching_result)
        if not result:
            raise TimeoutException("O grupo não apareceu na busca.")
    except TimeoutException as error:
        raise RuntimeError(
            f"O WhatsApp Web não exibiu um resultado visível para o grupo "
            f"'{group_name}'. Confirme que a conta conectada ao WhatsApp Web "
            "já participa desse grupo e que o nome corresponde ao cadastrado."
        ) from error

    def matching_header(browser: webdriver.Chrome) -> bool:
        compose_box = _conversation_compose_box(browser)
        if compose_box:
            compose_aria = (compose_box.get_attribute("aria-label") or "").casefold()
            if group_name.casefold() in compose_aria:
                return True
        expected_name = _normalized_group_text(group_name)
        for element in browser.find_elements(
            By.CSS_SELECTOR,
            "header [title], header [aria-label], header h1, header h2, "
            "header span, [data-testid='conversation-info-header'] "
            "[title], [data-testid='conversation-info-header'] "
            "[aria-label], [data-testid='conversation-info-header'] span, "
            "#main header [title], #main header [aria-label], #main header h1, #main header h2, "
            "#main header span",
        ):
            if not _visible(element):
                continue
            if any(
                element.get_attribute(attribute) == group_name
                or _normalized_group_text(element.get_attribute(attribute) or "") == expected_name
                for attribute in ("title", "aria-label")
            ):
                return True
            text_lines = {
                " ".join(line.split())
                for line in (element.text or "").splitlines()
                if line.strip()
            }
            if group_name in text_lines or any(
                _normalized_group_text(line) == expected_name for line in text_lines
            ):
                return True
        return False

    try:
        driver.execute_script(
            "arguments[0].scrollIntoView({block: 'center'});",
            result,
        )
        try:
            result.click()
        except ElementClickInterceptedException:
            driver.execute_script(
                """
                arguments[0].click();
                """,
                result,
            )
        try:
            WebDriverWait(driver, 3).until(matching_header)
        except TimeoutException:
            try:
                WebDriverWait(driver, PAGE_TIMEOUT_SECONDS - 3).until(
                    matching_header
                )
            except TimeoutException:
                diagnostics = driver.execute_script(
                    """
                    const visible = (element) =>
                        element.getClientRects().length > 0 &&
                        getComputedStyle(element).visibility !== 'hidden';
                    const describe = (element) => ({
                        testId: element.getAttribute('data-testid'),
                        role: element.getAttribute('role'),
                        title: element.getAttribute('title'),
                        aria: element.getAttribute('aria-label'),
                        text: (element.innerText || '').trim().slice(0, 160)
                    });
                    return JSON.stringify({
                        selectedRow: describe(arguments[0]),
                        headers: [...document.querySelectorAll(
                            'header, [data-testid="conversation-info-header"]'
                        )].filter(visible).slice(0, 4).map(describe),
                        visibleRows: [...document.querySelectorAll(
                            '[data-testid="cell-frame-container"], [role="listitem"]'
                        )].filter(visible).slice(0, 6).map(describe)
                    });
                    """,
                    result,
                )
                raise TimeoutException(str(diagnostics))
    except TimeoutException as error:
        raise RuntimeError(
            f"O WhatsApp Web exibiu o resultado de '{group_name}', mas não abriu "
            "a conversa nem confirmou o cabeçalho após clicar na linha do grupo. "
            f"Nenhuma mensagem foi enviada. Diagnóstico da interface: {error.msg}"
        ) from error


def _confirm(prompt: str, input_fn: Callable[[str], str]) -> bool:
    try:
        answer = input_fn(f"{prompt} [s/N]: ").strip().casefold()
    except EOFError as error:
        raise RuntimeError("A confirmação de envio foi interrompida.") from error
    return answer in {"s", "sim", "y", "yes"}


def _find_file_input(
    driver: webdriver.Chrome,
    *,
    images_only: bool,
) -> WebElement | bool:
    candidates: list[tuple[WebElement, str, bool]] = []
    for element in driver.find_elements(By.CSS_SELECTOR, "input[type='file']"):
        accept = (element.get_attribute("accept") or "").casefold()
        multiple = bool(element.get_property("multiple"))
        is_image_input = "image" in accept or any(
            extension in accept for extension in IMAGE_EXTENSIONS
        )
        if is_image_input == images_only:
            candidates.append((element, accept, multiple))
    if images_only:
        for element, accept, _multiple in candidates:
            if "video/" in accept:
                return element
        for element, _accept, multiple in candidates:
            if multiple:
                return element
        return False
    if candidates:
        return candidates[0][0]
    return False


def _media_dialog(driver: webdriver.Chrome) -> WebElement | bool:
    for preview in driver.find_elements(
        By.CSS_SELECTOR,
        "[data-testid*='media-editor'], [data-testid*='media-preview']",
    ):
        if not _visible(preview):
            continue
        if preview.get_attribute("data-testid") == "media-editor-canvas":
            editor = driver.execute_script(
                """
                const visible = (element) =>
                    element.getClientRects().length > 0 &&
                    getComputedStyle(element).visibility !== 'hidden';
                const label = (element) => [
                    element.innerText,
                    element.getAttribute('aria-label'),
                    element.getAttribute('title'),
                    element.getAttribute('data-testid'),
                    element.getAttribute('data-icon'),
                    ...[...element.querySelectorAll('[data-icon]')]
                        .map((icon) => icon.getAttribute('data-icon'))
                ].filter(Boolean).join(' ').toLowerCase();
                let node = arguments[0];
                for (let depth = 0; node && node !== document.body && depth < 10; depth++) {
                    const sendButton = [...node.querySelectorAll(
                        'button, [role="button"], [data-testid*="send"], [data-icon="send"]'
                    )].find((button) =>
                        visible(button) && /send|enviar/.test(label(button))
                    );
                    if (sendButton) return node;
                    node = node.parentElement;
                }
                return arguments[0].parentElement || arguments[0];
                """,
                preview,
            )
            if editor and _visible(editor):
                return editor
        elif _send_button(preview):
            return preview

    for dialog in driver.find_elements(By.XPATH, "//*[@role='dialog']"):
        if _visible(dialog) and _send_button(dialog):
            return dialog

    caption_labels = ("legenda", "caption")
    for element in driver.find_elements(
        By.CSS_SELECTOR,
        "textarea, [contenteditable='true'], input, [data-placeholder]",
    ):
        if not _visible(element):
            continue
        label = " ".join(
            (
                element.get_attribute("aria-label") or "",
                element.get_attribute("placeholder") or "",
                element.get_attribute("title") or "",
                element.get_attribute("data-placeholder") or "",
                element.get_attribute("data-testid") or "",
            )
        ).casefold()
        if not any(caption_label in label for caption_label in caption_labels):
            continue
        container = driver.execute_script(
            """
            let node = arguments[0].parentElement;
            while (node && node !== document.body) {
                const sendButton = [...node.querySelectorAll(
                    'button, [role="button"], [data-icon]'
                )].find((button) => {
                    const label = [
                        button.innerText,
                        button.getAttribute('aria-label'),
                        button.getAttribute('title'),
                        button.getAttribute('data-testid'),
                        button.getAttribute('data-icon')
                    ].filter(Boolean).join(' ').toLowerCase();
                    return /send|enviar/.test(label) &&
                        button.getClientRects().length > 0;
                });
                if (sendButton) return node;
                node = node.parentElement;
            }
            return arguments[0].parentElement;
            """,
            element,
        )
        if container and _visible(container):
            return container

    send_container = driver.execute_script(
        """
        const visible = (element) =>
            element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility !== 'hidden';
        const buttons = [...document.querySelectorAll(
            'button, [role="button"], [data-testid*="send"], [data-icon="send"]'
        )].filter((button) => {
            const label = [
                button.innerText,
                button.getAttribute('aria-label'),
                button.getAttribute('title'),
                button.getAttribute('data-testid'),
                button.getAttribute('data-icon'),
                ...[...button.querySelectorAll('[data-icon]')]
                    .map((icon) => icon.getAttribute('data-icon'))
            ].filter(Boolean).join(' ').toLowerCase();
            return visible(button) && /send|enviar/.test(label);
        });
        for (const button of buttons) {
            let node = button;
            for (let depth = 0; node && node !== document.body && depth < 8; depth++) {
                if (visible(node) && node.querySelector(
                    'textarea, [contenteditable="true"], [data-placeholder]'
                )) return node;
                node = node.parentElement;
            }
        }
        return false;
        """
    )
    if send_container and _visible(send_container):
        return send_container
    return False


def _conversation_compose_box(driver: webdriver.Chrome) -> WebElement | bool:
    for element in driver.find_elements(
        By.CSS_SELECTOR,
        "[data-testid='conversation-compose-box-input']",
    ):
        if _visible(element):
            return element
    return False


def _media_caption_box(driver: webdriver.Chrome) -> WebElement | bool:
    candidates = driver.find_elements(
        By.CSS_SELECTOR,
        "[data-testid='media-caption-input-container'], "
        "[data-testid='media-caption-input-container'] [contenteditable='true'], "
        "[data-testid='media-caption-input-container'] [role='textbox'], "
        "[contenteditable='true'], textarea, [role='textbox'], [data-placeholder]",
    )
    ranked_candidates: list[tuple[int, WebElement]] = []
    for element in candidates:
        if not _visible(element):
            continue
        test_id = element.get_attribute("data-testid") or ""
        if test_id == "conversation-compose-box-input":
            continue
        aria_label = (element.get_attribute("aria-label") or "").strip().casefold()
        placeholder = " ".join(
            (
                element.get_attribute("placeholder") or "",
                element.get_attribute("data-placeholder") or "",
            )
        ).strip().casefold()
        if test_id == "media-caption-input-container":
            rank = 0
        elif aria_label == "digite uma mensagem":
            rank = 1
        elif any(
            word in f"{aria_label} {placeholder}"
            for word in ("caption", "legenda")
        ):
            rank = 2
        elif element.find_elements(
            By.XPATH,
            "ancestor-or-self::*[@data-testid='media-caption-input-container']",
        ):
            rank = 3
        else:
            continue
        ranked_candidates.append((rank, element))
    if ranked_candidates:
        return min(ranked_candidates, key=lambda candidate: candidate[0])[1]
    return False


def _wait_for_conversation_compose_box(driver: webdriver.Chrome) -> None:
    compose_box = WebDriverWait(driver, MEDIA_MENU_TIMEOUT_SECONDS).until(
        _conversation_compose_box
    )
    if not compose_box:
        raise TimeoutException("O campo de composição da conversa não apareceu.")


def _media_preview_diagnostics(driver: webdriver.Chrome) -> str:
    diagnostics = driver.execute_script(
        """
        const visible = (element) =>
            element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility !== 'hidden';
        const describe = (element) => ({
            tag: element.tagName.toLowerCase(),
            aria: element.getAttribute('aria-label'),
            placeholder: element.getAttribute('placeholder'),
            dataPlaceholder: element.getAttribute('data-placeholder'),
            testId: element.getAttribute('data-testid'),
            accept: element.getAttribute('accept'),
            files: element.files ? [...element.files].map((file) => file.name) : [],
            visible: visible(element)
        });
        const previews = [...document.querySelectorAll(
            '[data-testid*="media-editor"], [data-testid*="media-preview"], ' +
            '[data-testid="image-thumb"]'
        )].filter(visible).map(describe);
        const canvas = document.querySelector(
            '[data-testid="media-editor-canvas"]'
        );
        const editorAncestors = [];
        for (let node = canvas, depth = 0;
             node && node !== document.body && depth < 8;
             node = node.parentElement, depth++) {
            editorAncestors.push({
                tag: node.tagName.toLowerCase(),
                testId: node.getAttribute('data-testid'),
                role: node.getAttribute('role'),
                aria: node.getAttribute('aria-label'),
                className: typeof node.className === 'string'
                    ? node.className.slice(0, 120) : ''
            });
        }
        const sendControls = [...document.querySelectorAll(
            'button, [role="button"], [data-testid], [data-icon]'
        )].filter(visible).filter((element) => {
            const label = [
                element.innerText,
                element.getAttribute('aria-label'),
                element.getAttribute('title'),
                element.getAttribute('data-testid'),
                element.getAttribute('data-icon')
            ].filter(Boolean).join(' ').toLowerCase();
            return /send|enviar/.test(label);
        }).slice(0, 20).map(describe);
        return JSON.stringify({
            dialogs: [...document.querySelectorAll('[role="dialog"]')]
                .filter(visible).length,
            previews,
            editorAncestors,
            sendControls,
            fileInputs: [...document.querySelectorAll('input[type="file"]')]
                .map(describe),
            editors: [...document.querySelectorAll(
                'textarea, [contenteditable="true"], [data-placeholder]'
            )].filter(visible).slice(-8).map(describe),
            buttons: [...document.querySelectorAll(
                'button, [role="button"], [data-testid*="send"], [data-icon="send"]'
            )].filter(visible).slice(-8).map(describe)
        });
        """
    )
    return str(diagnostics)


def _send_button(dialog: WebElement) -> WebElement | bool:
    for button in dialog.find_elements(
        By.CSS_SELECTOR,
        "button, [role='button'], [aria-label*='Enviar'], "
        "[aria-label*='Send'], [data-testid*='send'], [data-icon='send']",
    ):
        icon_labels = " ".join(
            icon.get_attribute("data-icon") or ""
            for icon in button.find_elements(By.CSS_SELECTOR, "[data-icon]")
        )
        label = " ".join(
            (
                button.text or "",
                button.get_attribute("aria-label") or "",
                button.get_attribute("title") or "",
                button.get_attribute("data-testid") or "",
                button.get_attribute("data-icon") or "",
                icon_labels,
            )
        ).casefold()
        if any(word in label for word in ("send", "enviar")) and _visible(button):
            return button
    return False


def _media_menu_diagnostics(driver: webdriver.Chrome) -> str:
    try:
        diagnostics = driver.execute_script(
            """
            const visible = (element) =>
                element.getClientRects().length > 0 &&
                getComputedStyle(element).visibility !== 'hidden';
            const describe = (element) => ({
                tag: element.tagName.toLowerCase(),
                role: element.getAttribute('role'),
                aria: element.getAttribute('aria-label'),
                title: element.getAttribute('title'),
                testId: element.getAttribute('data-testid'),
                text: (element.innerText || element.textContent || '')
                    .replace(/\\s+/g, ' ').trim().slice(0, 100),
                visible: visible(element)
            });
            return JSON.stringify({
                controls: [...document.querySelectorAll(
                    '[role="menuitem"], [role="button"], button'
                )].filter(visible).slice(-20).map(describe),
                fileInputs: [...document.querySelectorAll('input[type="file"]')]
                    .map((input) => ({
                        accept: input.getAttribute('accept'),
                        multiple: input.multiple,
                        files: [...input.files].map((file) => file.name)
                    }))
            });
            """
        )
        return str(diagnostics)
    except WebDriverException as error:
        return f"indisponível ({error.msg.splitlines()[0]})"


def _click_media_menu_item(driver: webdriver.Chrome) -> None:
    def find_and_click(browser: webdriver.Chrome) -> bool:
        try:
            return bool(
                browser.execute_script(
                    """
                    const labels = [
                        'fotosevideos',
                        'photosvideos',
                        'photosandvideos'
                    ];
                    const compactLabel = (value) => (value || '')
                        .normalize('NFD')
                        .replace(/[\\u0300-\\u036f]/g, '')
                        .toLocaleLowerCase()
                        .replace(/[^a-z0-9]/g, '');
                    const isVisible = (element) =>
                        element.getClientRects().length > 0 &&
                        getComputedStyle(element).visibility !== 'hidden';
                    const labelText = (element) => [
                        element.innerText,
                        element.textContent,
                        element.getAttribute('aria-label'),
                        element.getAttribute('title')
                    ].filter(Boolean).map(compactLabel).join(' ');
                    const matches = (element) => {
                        const text = labelText(element);
                        return labels.some((label) => text.includes(label));
                    };
                    const controls = [...document.querySelectorAll(
                        '[role="menuitem"], [role="button"], button, ' +
                        '[data-testid*="attach"], [data-testid*="media"]'
                    )].filter((element) => isVisible(element) && matches(element));
                    controls.sort((left, right) =>
                        labelText(left).length - labelText(right).length
                    );
                    if (controls.length) {
                        controls[0].click();
                        return true;
                    }
                    const textNodes = [...document.querySelectorAll('div, span')]
                        .filter((element) => isVisible(element) && matches(element))
                        .sort((left, right) =>
                            labelText(left).length - labelText(right).length
                        );
                    if (!textNodes.length) return false;
                    const target = textNodes[0].closest(
                        '[role="menuitem"], [role="button"], button'
                    ) || textNodes[0];
                    target.click();
                    return true;
                    """
                )
            )
        except StaleElementReferenceException:
            return False

    try:
        WebDriverWait(driver, MEDIA_MENU_TIMEOUT_SECONDS).until(find_and_click)
    except TimeoutException as error:
        raise TimeoutException(
            "A opção Fotos e vídeos não apareceu ou não pôde ser selecionada "
            "no menu de anexos. Elementos visíveis: "
            f"{_media_menu_diagnostics(driver)}"
        ) from error


def _click_attachment_button(driver: webdriver.Chrome) -> None:
    def find_and_click(browser: webdriver.Chrome) -> bool:
        try:
            return bool(
                browser.execute_script(
                    """
                    const normalize = (value) =>
                        (value || '').replace(/\\s+/g, ' ').trim().toLowerCase();
                    const isVisible = (element) =>
                        element.getClientRects().length > 0 &&
                        getComputedStyle(element).visibility !== 'hidden';
                    for (const button of document.querySelectorAll(
                        'button, [role="button"]'
                    )) {
                        if (!isVisible(button)) continue;
                        const label = normalize([
                            button.innerText,
                            button.getAttribute('aria-label'),
                            button.getAttribute('title'),
                            button.getAttribute('data-testid')
                        ].filter(Boolean).join(' '));
                        if (!/(attach|anexar|clip|anexo)/i.test(label)) continue;
                        button.click();
                        return true;
                    }
                    return false;
                    """
                )
            )
        except StaleElementReferenceException:
            return False

    try:
        WebDriverWait(driver, MEDIA_MENU_TIMEOUT_SECONDS).until(find_and_click)
    except TimeoutException as error:
        raise TimeoutException(
            "O botão de anexos não apareceu ou não pôde ser selecionado."
        ) from error


def _click_document_menu_item(driver: webdriver.Chrome) -> None:
    def find_and_click(browser: webdriver.Chrome) -> bool:
        try:
            return bool(
                browser.execute_script(
                    """
                    const normalize = (value) =>
                        (value || '').replace(/\\s+/g, ' ').trim().toLowerCase();
                    const isVisible = (element) =>
                        element.getClientRects().length > 0 &&
                        getComputedStyle(element).visibility !== 'hidden';
                    for (const element of document.querySelectorAll(
                        '[role="menuitem"], [role="button"], button, div, span'
                    )) {
                        if (!isVisible(element)) continue;
                        const label = normalize([
                            element.innerText,
                            element.getAttribute('aria-label'),
                            element.getAttribute('title')
                        ].filter(Boolean).join(' '));
                        if (label !== 'documento' && label !== 'document') continue;
                        const target = element.closest(
                            '[role="menuitem"], [role="button"], button'
                        ) || element;
                        target.click();
                        return true;
                    }
                    return false;
                    """
                )
            )
        except StaleElementReferenceException:
            return False

    try:
        WebDriverWait(driver, MEDIA_MENU_TIMEOUT_SECONDS).until(find_and_click)
    except TimeoutException as error:
        raise TimeoutException(
            "A opção Documento não apareceu ou não pôde ser selecionada."
        ) from error


def _send_images_with_caption(
    driver: webdriver.Chrome,
    images: list[Path],
    caption: str,
) -> None:
    if not images:
        raise ValueError("É necessário informar ao menos uma imagem.")

    stage = "abrir o menu de anexos"
    before_upload = ""
    selected_input = ""
    try:
        _wait_for_conversation_compose_box(driver)
        _click_attachment_button(driver)
        stage = "selecionar Fotos e vídeos"
        _click_media_menu_item(driver)

        stage = "localizar o seletor de fotos"
        file_input = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
            lambda browser: _find_file_input(browser, images_only=True)
        )
        supports_multiple = bool(file_input.get_property("multiple"))
        if len(images) > 1 and not supports_multiple:
            raise RuntimeError(
                "O seletor de fotos do WhatsApp não aceita múltiplos arquivos. "
                "Nenhuma imagem foi anexada; use um seletor que permita enviar "
                "o álbum com a legenda em uma única mensagem."
            )
        before_upload = _media_preview_diagnostics(driver)
        selected_input = str(
            driver.execute_script(
                """
                return JSON.stringify({
                    accept: arguments[0].getAttribute('accept'),
                    testId: arguments[0].getAttribute('data-testid'),
                    multiple: arguments[0].multiple
                });
                """,
                file_input,
            )
        )
        stage = "anexar as fotos"
        file_input.send_keys(
            "\n".join(str(image.resolve()) for image in images)
        )
        stage = "aguardar a prévia das imagens"
        dialog = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(_media_dialog)
        if not dialog:
            raise TimeoutException("A prévia das imagens não apareceu.")

        if caption:
            stage = "localizar o campo da descrição"

            def caption_box_ready(browser: webdriver.Chrome) -> WebElement | bool:
                return _media_caption_box(browser)

            caption_box = WebDriverWait(
                driver, CAPTION_FIELD_TIMEOUT_SECONDS
            ).until(caption_box_ready)
            if not caption_box:
                raise TimeoutException("O campo da descrição não apareceu.")
            stage = "preencher a descrição"
            caption_lines = (
                caption.replace("\r\n", "\n").replace("\r", "\n").split("\n")
            )
            for index, line in enumerate(caption_lines):
                if index:
                    caption_box.send_keys(Keys.SHIFT, Keys.ENTER)
                if line:
                    caption_box.send_keys(line)

        previous_message_ids = {
            message["id"]
            for message in _media_message_states(driver)
            if message["id"]
        }
        stage = "localizar o botão Enviar"
        send_button = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
            lambda browser: (
                _send_button(active_dialog)
                if (active_dialog := _media_dialog(browser))
                else False
            )
        )
        if not send_button:
            raise TimeoutException("O botão de envio das imagens não apareceu.")
        stage = "clicar no botão Enviar"
        driver.execute_script("arguments[0].click()", send_button)
        stage = "confirmar o envio das imagens"
        _wait_for_media_sent(driver, caption, previous_message_ids)
    except TimeoutException as error:
        details = (
            f" Seletor de arquivo usado: {selected_input}. "
            f"Estado antes do anexo: {before_upload}. "
            f"Estado após o anexo: {_media_preview_diagnostics(driver)}."
            if stage
            in {
                "aguardar a prévia das imagens",
                "localizar o campo da descrição",
                "preencher a descrição",
                "localizar o botão Enviar",
                "clicar no botão Enviar",
                "anexar as fotos",
            }
            else ""
        )
        raise RuntimeError(
            f"Não foi possível {stage} no WhatsApp Web. "
            f"Detalhe: {error}.{details}"
        ) from error
    except WebDriverException as error:
        raise RuntimeError(
            f"Falha do navegador durante a etapa '{stage}' ao enviar imagens "
            "pelo WhatsApp Web: "
            f"{error.msg.splitlines()[0]}"
        ) from error


def _send_media(
    driver: webdriver.Chrome,
    images: list[Path],
    caption: str,
) -> None:
    if not images:
        raise ValueError("É necessário informar ao menos uma imagem.")
    _send_images_with_caption(driver, images, caption)


def _send_document(driver: webdriver.Chrome, archive_path: Path) -> None:
    try:
        _click_attachment_button(driver)
        _click_document_menu_item(driver)
        file_input = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
            lambda browser: _find_file_input(browser, images_only=False)
        )
        file_input.send_keys(str(archive_path.resolve()))
        dialog = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(_media_dialog)
        if not dialog:
            raise TimeoutException("A prévia do ZIP não apareceu.")
        send_button = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
            lambda browser: (
                _send_button(active_dialog)
                if (active_dialog := _media_dialog(browser))
                else False
            )
        )
        if not send_button:
            raise TimeoutException("O botão de envio do ZIP não apareceu.")
        existing_message_ids = {
            message["id"]
            for message in _document_message_states(driver, archive_path.name)
            if message["id"]
        }
        driver.execute_script("arguments[0].click()", send_button)
        _wait_for_document_sent(
            driver,
            archive_path,
            existing_message_ids,
        )
    except TimeoutException as error:
        raise RuntimeError(
            "Não foi possível preparar ou confirmar o envio do ZIP no WhatsApp Web."
        ) from error
    except WebDriverException as error:
        raise RuntimeError(
            "Falha do navegador ao enviar o ZIP pelo WhatsApp Web: "
            f"{error.msg.splitlines()[0]}"
        ) from error


def _document_send_timeout(archive_path: Path) -> int:
    size = archive_path.stat().st_size
    estimated_upload_seconds = (
        size + DOCUMENT_UPLOAD_MIN_RATE_BYTES_PER_SECOND - 1
    ) // DOCUMENT_UPLOAD_MIN_RATE_BYTES_PER_SECOND
    return min(
        DOCUMENT_SEND_MAX_TIMEOUT_SECONDS,
        DOCUMENT_SEND_TIMEOUT_SECONDS + estimated_upload_seconds,
    )


def _media_message_states(
    driver: webdriver.Chrome,
) -> list[dict[str, str | bool]]:
    messages = driver.execute_script(
        """
        const visible = (element) =>
            element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility !== 'hidden';
        return [...document.querySelectorAll('[data-testid="msg-container"]')]
            .filter(visible)
            .map((message, index) => {
                const row = message.closest('[role="row"]') || message.parentElement;
                let id = message.getAttribute('data-id') ||
                         message.closest('[data-id]')?.getAttribute('data-id') ||
                         message.querySelector('[data-id]')?.getAttribute('data-id') || '';
                if (!id && row) {
                    for (const el of [row, ...row.querySelectorAll('*')]) {
                        const testId = el.getAttribute('data-testid') || '';
                        if (testId.startsWith('conv-msg-')) {
                            id = testId.replace('conv-msg-', '');
                            break;
                        }
                        if (el.getAttribute('data-id')) {
                            id = el.getAttribute('data-id');
                            break;
                        }
                    }
                }
                if (!id) {
                    const textSnippet = (message.innerText || '').slice(0, 40).replace(/\\s+/g, '_');
                    id = 'msg_' + index + '_' + textSnippet;
                }
                const statusLabels = [
                    ...message.querySelectorAll(
                        '[data-icon], [data-testid], [aria-label], [title]'
                    )
                ].map((element) => [
                    element.getAttribute('data-icon'),
                    element.getAttribute('data-testid'),
                    element.getAttribute('aria-label'),
                    element.getAttribute('title'),
                    element.className
                ].filter(Boolean).join(' ').toLowerCase());
                return {
                    id: id,
                    text: [
                        message.innerText,
                        message.textContent
                    ].filter(Boolean).join(' '),
                    hasMedia: Boolean(message.querySelector('img, video, [data-testid="image-thumb"], [data-testid="media-url-provider"]')),
                    sent: statusLabels.some((label) =>
                        /msg-(?:dbl)?check(?:\\b|-)|msg-ack|double\\s*check|single\\s*check|enviad[oa]s?|entregue|read|lido[as]?|wds-ic-read/.test(label))
                };
            });
        """
    )
    if not isinstance(messages, list) or any(
        not isinstance(message, dict)
        or not isinstance(message.get("id"), str)
        or not isinstance(message.get("text"), str)
        or not isinstance(message.get("hasMedia"), bool)
        or not isinstance(message.get("sent"), bool)
        for message in messages
    ):
        raise RuntimeError(
            "O WhatsApp Web retornou um estado inválido para a confirmação "
            "do envio das imagens."
        )
    return messages


def _wait_for_media_sent(
    driver: webdriver.Chrome,
    caption: str,
    previous_message_ids: set[str],
) -> None:
    normalized_caption = " ".join(caption.split()).casefold()
    first_line = caption.splitlines()[0].strip().casefold() if caption else ""

    def is_media_sent(browser: webdriver.Chrome) -> bool:
        if _media_dialog(browser):
            return False
        current_messages = _media_message_states(browser)
        if not current_messages:
            return False

        def matches_caption(text: str) -> bool:
            if not normalized_caption:
                return True
            norm = " ".join(text.split()).casefold()
            return normalized_caption in norm or (first_line and first_line in norm)

        # 1. Nova mensagem com id não visto anteriormente
        for message in current_messages:
            if (
                message["id"]
                and message["id"] not in previous_message_ids
                and message["hasMedia"]
                and message["sent"]
                and matches_caption(message["text"])
            ):
                return True

        # 2. A última mensagem enviada no chat tem a mídia, status enviado e a legenda
        last = current_messages[-1]
        if last["hasMedia"] and last["sent"] and matches_caption(last["text"]):
            return True

        return False

    try:
        WebDriverWait(driver, MEDIA_SEND_TIMEOUT_SECONDS).until(is_media_sent)
    except TimeoutException as error:
        messages = _media_message_states(driver)
        new_messages = [
            {
                "id": message["id"],
                "hasMedia": message["hasMedia"],
                "sent": message["sent"],
                "text": message["text"][:160],
            }
            for message in messages
            if message["id"] and message["id"] not in previous_message_ids
        ]
        raise RuntimeError(
            "O WhatsApp Web não confirmou o envio da imagem em "
            f"{MEDIA_SEND_TIMEOUT_SECONDS} segundos. A nota não foi marcada "
            "como enviada; verifique o grupo antes de tentar novamente. "
            f"Mensagens novas observadas: {new_messages}"
        ) from error


def _document_message_states(
    driver: webdriver.Chrome,
    archive_name: str,
) -> list[dict[str, str | bool]]:
    messages = driver.execute_script(
        """
        const visible = (element) =>
            element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility !== 'hidden';
        const archiveName = arguments[0].toLocaleLowerCase();
        return [...document.querySelectorAll('[data-testid="msg-container"]')]
            .filter(visible)
            .map((message, index) => {
                const row = message.closest('[role="row"]') || message.parentElement;
                let id = message.getAttribute('data-id') ||
                         message.closest('[data-id]')?.getAttribute('data-id') ||
                         message.querySelector('[data-id]')?.getAttribute('data-id') || '';
                if (!id && row) {
                    for (const el of [row, ...row.querySelectorAll('*')]) {
                        const testId = el.getAttribute('data-testid') || '';
                        if (testId.startsWith('conv-msg-')) {
                            id = testId.replace('conv-msg-', '');
                            break;
                        }
                        if (el.getAttribute('data-id')) {
                            id = el.getAttribute('data-id');
                            break;
                        }
                    }
                }
                if (!id) {
                    id = 'doc_msg_' + index;
                }
                const statusElements = [
                    message,
                    ...(row ? [row] : []),
                    ...message.querySelectorAll(
                        '[data-icon], [data-testid], [aria-label], [title]'
                    ),
                    ...(row ? [...row.querySelectorAll(
                        '[data-icon], [data-testid], [aria-label], [title]'
                    )] : [])
                ];
                const statusLabels = statusElements.map((element) => [
                    element.getAttribute('data-icon'),
                    element.getAttribute('data-testid'),
                    element.getAttribute('aria-label'),
                    element.getAttribute('title'),
                    element.className
                ].filter(Boolean).join(' ').toLowerCase());
                const messageText = [
                    message.innerText,
                    message.textContent,
                    ...[...message.querySelectorAll(
                        '[data-testid="document-thumb"], [title], [aria-label]'
                    )].flatMap((element) => [
                        element.innerText,
                        element.textContent,
                        element.getAttribute('title'),
                        element.getAttribute('aria-label')
                    ])
                ].filter(Boolean).join(' ').toLocaleLowerCase();
                return {
                    id: id,
                    hasDocument: messageText.includes(archiveName),
                    sent: statusLabels.some((label) =>
                        /msg-(?:dbl)?check(?:\\b|-)|msg-ack|double\\s*check|single\\s*check|enviad[oa]s?|entregue|read|lido[as]?|wds-ic-read|\\bsent\\b|\\bdelivered\\b/.test(label))
                };
            });
        """,
        archive_name,
    )
    if not isinstance(messages, list) or any(
        not isinstance(message, dict)
        or not isinstance(message.get("id"), str)
        or not isinstance(message.get("hasDocument"), bool)
        or not isinstance(message.get("sent"), bool)
        for message in messages
    ):
        raise RuntimeError(
            "O WhatsApp Web retornou um estado inválido para a confirmação "
            "do envio do documento."
        )
    return messages


def _wait_for_document_sent(
    driver: webdriver.Chrome,
    archive_path: Path,
    previous_message_ids: set[str],
) -> None:
    timeout_seconds = _document_send_timeout(archive_path)

    def is_document_sent(browser: webdriver.Chrome) -> bool:
        if _media_dialog(browser):
            return False
        current_messages = _document_message_states(browser, archive_path.name)
        if not current_messages:
            return False
        for message in current_messages:
            if (
                message["id"]
                and message["id"] not in previous_message_ids
                and message["hasDocument"]
                and message["sent"]
            ):
                return True
        last = current_messages[-1]
        if last["hasDocument"] and last["sent"]:
            return True
        return False

    try:
        WebDriverWait(driver, timeout_seconds).until(is_document_sent)
    except TimeoutException as error:
        messages = _document_message_states(driver, archive_path.name)
        new_messages = [
            {
                "id": message["id"],
                "hasDocument": message["hasDocument"],
                "sent": message["sent"],
            }
            for message in messages
            if message["id"] and message["id"] not in previous_message_ids
        ]
        raise RuntimeError(
            f"O WhatsApp Web não confirmou o envio de '{archive_path.name}' "
            f"em {timeout_seconds} segundos. O ZIP não foi "
            "marcado como enviado; verifique o grupo e tente novamente. "
            f"Mensagens novas observadas: {new_messages}"
        ) from error


def _create_browser(profile_dir: Path | None) -> webdriver.Chrome:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if not local_app_data:
        raise RuntimeError("A variável LOCALAPPDATA não está definida.")
    user_data_dir = profile_dir or (
        Path(local_app_data) / "SalesforceAutomation" / "WhatsAppProfile"
    )
    user_data_dir = user_data_dir.expanduser().resolve()
    user_data_dir.mkdir(parents=True, exist_ok=True)
    options = Options()
    options.add_argument(f"--user-data-dir={user_data_dir}")
    try:
        return webdriver.Chrome(options=options)
    except WebDriverException as error:
        raise RuntimeError(
            "Não foi possível iniciar o Chrome para o WhatsApp. Feche outras "
            "janelas que estejam usando o perfil dedicado."
        ) from error


def enviar_respostas(
    output_dir: Path,
    report_rows: dict[str, dict[str, str]],
    group_name: str,
    profile_dir: Path | None = None,
    input_fn: Callable[[str], str] = input,
    output_fn: Callable[[str], None] = print,
    progress_fn: Callable[[dict[str, int]], None] | None = None,
) -> None:
    group_name = group_name.strip()
    if not group_name:
        raise ValueError("Informe o nome do grupo de WhatsApp.")

    archive_path = create_responses_archive(output_dir)
    archive_hash = _sha256_file(archive_path)
    state_path = _state_path(output_dir)
    state = _load_state(state_path)
    sent_notes = state["notes"]
    pending_notes: list[tuple[str, str, list[Path], str]] = []
    eligible_notes = 0
    sent_count = 0

    for note, row in report_rows.items():
        if row.get("status") not in SUCCESSFUL_SALESFORCE_STATUSES:
            continue
        note_dir = output_dir / note
        images = (
            sorted(
                path
                for path in note_dir.iterdir()
                if path.is_file() and path.suffix.casefold() in IMAGE_EXTENSIONS
            )
            if note_dir.is_dir()
            else []
        )
        if not images:
            output_fn(f"WhatsApp: nota {note} ignorada (sem imagens).")
            continue
        message = _note_message(note_dir / "descricao.txt", row)
        fingerprint = _note_fingerprint(note, message, images)
        eligible_notes += 1
        if (
            sent_notes.get(note) == fingerprint
            and note not in state["pending_notes"]
        ):
            sent_count += 1
        if (
            sent_notes.get(note) != fingerprint
            or note in state["pending_notes"]
        ):
            pending_notes.append(
                (
                    note,
                    message,
                    images[:MAX_WHATSAPP_IMAGES_PER_NOTE],
                    fingerprint,
                )
            )

    def report_progress() -> None:
        if progress_fn is not None:
            progress_fn(
                {
                    "whatsapp_sent": sent_count,
                    "whatsapp_total": eligible_notes,
                }
            )

    report_progress()
    archive_pending = state.get("archive_sha256") != archive_hash
    if not pending_notes and not archive_pending:
        output_fn("WhatsApp: notas e ZIP já enviados; nenhum envio duplicado.")
        return

    driver = _create_browser(profile_dir)
    authenticated = False
    try:
        driver.get("https://web.whatsapp.com")
        _wait_for_search_input(driver)
        authenticated = True
        _open_group(driver, group_name)
        if not _confirm(
            f"Confirme que o grupo aberto é '{group_name}' e autorize os envios",
            input_fn,
        ):
            output_fn("WhatsApp: envios cancelados.")
            return

        for note, message, images, fingerprint in pending_notes:
            if note in state["pending_notes"]:
                if not _confirm(
                    f"A tentativa anterior para a nota {note} não foi "
                    "confirmada. Verifique o grupo no WhatsApp e confirme "
                    "que a mensagem NÃO foi enviada para autorizar uma nova "
                    "tentativa",
                    input_fn,
                ):
                    output_fn(
                        f"WhatsApp: nota {note} mantida pendente; "
                        "o envio anterior ainda não foi confirmado."
                    )
                    continue
                state["pending_notes"].pop(note)

            state["pending_notes"][note] = fingerprint
            _save_state(state_path, state)
            _send_media(driver, images, message)
            sent_notes[note] = fingerprint
            state["pending_notes"].pop(note, None)
            _save_state(state_path, state)
            sent_count += 1
            report_progress()
            output_fn(f"WhatsApp: nota {note} enviada.")

        if archive_pending:
            _send_document(driver, archive_path)
            state["archive_sha256"] = archive_hash
            _save_state(state_path, state)
            output_fn("WhatsApp: ZIP de Respostas enviado.")
    except WebDriverException as error:
        raise RuntimeError(
            "Falha do navegador durante o envio pelo WhatsApp Web: "
            f"{error.msg.splitlines()[0]}"
        ) from error
    finally:
        if authenticated:
            driver.quit()
        else:
            driver.service.stop()
