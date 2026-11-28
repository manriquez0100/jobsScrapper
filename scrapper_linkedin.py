"""Busca vacantes de LinkedIn periódicamente en una ventana abierta de Opera (Windows)."""

import argparse
import logging
import os
import random
import re
import sqlite3
import time
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urlsplit

import win32gui
from pywinauto import Desktop, keyboard
from pywinauto.controls.uiawrapper import UIAWrapper
from pywinauto.uia_defines import IUIA, NoPatternInterfaceError
from comtypes import COMError


JOBS = "https://www.linkedin.com/jobs"
DATA = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ScrapperLinkedIn"
DEFAULT_GEO_ID = 103323778  # México, a nivel nacional
QUERIES = (
    ".NET",
    "ASP.NET",
    "C# Developer",
    "Python",
    "Android",
    "Kotlin ",
)
EASY_APPLY = re.compile(r"^(?:Easy Apply|Solicitud sencilla|Solicitud simple)(?:\b.*)?$", re.I)
NEXT = re.compile(r"^(?:Next|Siguiente|Continuar|Continue)$", re.I)
REVIEW = re.compile(r"^(?:Review(?: application)?|Revisar(?: solicitud)?)$", re.I)
SUBMIT = re.compile(r"^(?:Submit application|Enviar (?:la |mi )?solicitud)$", re.I)
APPLICATION_TITLE = re.compile(
    r"^(?:Apply to|Aplicar a|Solicitar empleo en|Postular(?:te|se)? (?:a|en))\b", re.I
)
SUCCESS = re.compile(
    r"^(?:(?:your )?application (?:was |has been )?sent|(?:tu )?solicitud (?:se ha )?enviada"
    r"|se ha enviado tu solicitud|se envi[oó] tu solicitud)\b", re.I,
)
AUTH_PATHS = ("/login", "/uas/login", "/authwall", "/checkpoint", "/challenge", "/signup")
SIGN_IN = re.compile(
    r"^(?:Iniciar sesi[oó]n(?: en LinkedIn)?|Sign in(?: to LinkedIn)?|Join LinkedIn"
    r"|Verifica que eres humano|Verify (?:that )?you are human)$", re.I,
)
RESUME = re.compile(r"\.(?:pdf|docx?)\b", re.I)
SELECT = re.compile(r"^(?:Select|Seleccionar)(?:\b.*)?$", re.I)
SELECTED = re.compile(r"^(?:Selected|Seleccionad[oa])(?:[ .,:].*)?$", re.I)
JOB_PATH = re.compile(r"^/jobs/view/(?:[^/?#]+-)?(\d+)(?:/|$)")
JOB_AGE = re.compile(
    r"\bhace\s+(\d+|un[ao]?)\s+(minutos?|horas?)\b"
    r"|\b(\d+|an?)\s+(minutes?|hours?)\s+ago\b", re.I,
)
NO_JOBS = re.compile(
    r"^(?:No matching jobs|No jobs found|No results|0 (?:jobs|empleos|resultados)"
    r"|No se encontraron (?:empleos|resultados)|No hay (?:resultados|empleos))\b", re.I,
)
PAGE_BUTTON = re.compile(r"^(?:(?:ir a (?:la )?|go to ))?(?:p[aá]gina|page)\s+(\d+)\b", re.I)
NEXT_PAGE = re.compile(r"^(?:p[aá]gina siguiente|siguiente p[aá]gina|next page)$", re.I)
NEXT_SHORT = re.compile(r"^(?:siguiente|next)$", re.I)
RESULT_COUNT = re.compile(r"^(\d[\d.,\s]*)\+?\s+(?:resultados?|results?|empleos?|jobs?)\b", re.I)
CARD_TITLE = re.compile(r"\b(?:Descartar empleo «([^»]+)»|Dismiss (.+?) job\b)", re.I)
DISMISS_CARD = re.compile(r"^(?:Descartar|Dismiss)\b", re.I)
SELECTED_CARD = re.compile(r"^(?:Seleccionad[oa]|Selected),?\s+", re.I)
NON_REMOTE_CARD = re.compile(r"\((?:h[ií]brido|presencial|hybrid|on[ -]?site)\)$", re.I)
REMOTE_BADGE = re.compile(r"^(?:en remoto|remoto|remote|fully remote|trabajo remoto|a distancia)$", re.I)
EMPTY_OPTION = re.compile(
    r"^(?:select(?: an? (?:option|answer))?|choose(?: an? (?:option|answer))?"
    r"|selecciona(?: una opci[oó]n)?|seleccionar|elige(?: una opci[oó]n)?)\.{0,3}$", re.I
)
STALE_CONTROL = (COMError, NoPatternInterfaceError)
UIA_ELEMENT_NOT_AVAILABLE = 0x80040201


class CyclePaused(RuntimeError):
    """Espera al siguiente ciclo o a que el usuario intervenga en Opera."""


class PageTimeout(RuntimeError):
    """La página o el control esperado no apareció."""


@dataclass
class SearchPage:
    cards: dict[str, str]
    links: dict[str, str]
    offset: int
    reported_total: int | None = None

    @property
    def signature(self):
        return frozenset(self.cards), frozenset(self.links)

    @property
    def empty(self):
        return not (self.cards or self.links)


@dataclass
class SearchMetrics:
    pages: int = 0
    cards: int = 0
    excluded_remote: int = 0
    unreadable: int = 0
    duplicates: int = 0
    new: int = 0
    ids: set[str] = field(default_factory=set)
    reported_total: int | None = None
    end_reason: str = "ciclo interrumpido"


def link_value(control):
    try:
        return control.iface_value.CurrentValue or ""
    except STALE_CONTROL:
        return ""


def linkedin_url(value):
    try:
        url = urlsplit(value)
    except ValueError:
        return urlsplit("")
    if url.scheme == "https" and url.hostname in ("www.linkedin.com", "linkedin.com"):
        return url
    return urlsplit("")


def job_id(value):
    url = linkedin_url(value)
    match = JOB_PATH.match(url.path)
    if match:
        return match[1]
    if url.path.rstrip("/") in ("/jobs/search", "/jobs/search-results", "/jobs/collections"):
        current = parse_qs(url.query).get("currentJobId", [""])[0]
        if current.isascii() and current.isdecimal():
            return current
    return None


def search_url(query, hours, start, geo_id=DEFAULT_GEO_ID):
    return f"{JOBS}/search/?" + urlencode({
        "keywords": query,
        "geoId": geo_id,
        "f_WT": "2",
        "f_AL": "true",
        "f_TPR": f"r{hours * 3600}",
        "sortBy": "DD",
        "start": start,
    })


def wait_for(check, seconds=10):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        try:
            result = check()
            if result:
                return result
        except COMError:
            pass
        time.sleep(0.3)
    return None


def controls(root, role, **criteria):
    for info in root.element_info.descendants(control_type=role, **criteria):
        try:
            if info.control_type == role:
                yield UIAWrapper(info)
        except COMError:
            continue
        except KeyError as error:
            # Opera puede retirar un elemento mientras pywinauto construye su control.
            if error.args != (None,):
                raise


def named_controls(root, role, pattern):
    return [control for control in controls(root, role)
            if pattern.search(control.window_text())]


def has_account_nav(document):
    for link in controls(document, "Hyperlink"):
        path = linkedin_url(link_value(link)).path.rstrip("/")
        if path in ("/mynetwork", "/messaging", "/notifications"):
            return True
    return False


def opera_windows():
    return [window for window in Desktop(backend="uia").windows(
        class_name="Chrome_WidgetWin_1", visible_only=True
    ) if re.search(r" - Opera(?: GX)?$", window.window_text(), re.I)]


def documents(window):
    return [document for document in controls(window, "Document")
            if document.element_info.automation_id == "RootWebArea"]


def choose_window(windows, handle):
    if handle is not None:
        candidates = [window for window in windows if window.handle == handle]
    else:
        candidates = [window for window in windows if any(
            linkedin_url(link_value(doc)).path.startswith("/jobs") and has_account_nav(doc)
            for doc in documents(window)
        )]
        if not candidates:
            candidates = [window for window in windows
                          if window.handle == win32gui.GetForegroundWindow()] or windows
    if len(candidates) == 1:
        return candidates[0]
    raise CyclePaused("Selecciona una ventana de Opera con --list-windows y --window ID."
                      if windows else "Abre Opera en el escritorio de Windows.")


class OperaTab:
    def __init__(self, window, navigation_delay, click_delay_min, click_delay_max):
        self.window = window
        self.tab_id = None
        self.navigation_delay = navigation_delay
        self.click_delay_min = click_delay_min
        self.click_delay_max = click_delay_max
        self.click_delay = 0
        self.last_action_at = None

    def selected_tab(self):
        for tab in controls(self.window, "TabItem"):
            if tab.element_info.class_name == "TabView" and tab.is_selected():
                return tab.element_info.runtime_id
        return None

    def open(self):
        self.window.set_focus()
        if win32gui.GetForegroundWindow() != self.window.handle:
            logging.info("Pon la ventana de Opera seleccionada en primer plano. Esperaré 20 segundos.")
            wait_for(lambda: win32gui.GetForegroundWindow() == self.window.handle, 20)
        self.require_foreground()
        previous = self.selected_tab()
        keyboard.send_keys("^t")

        def new_tab():
            selected = self.selected_tab()
            return selected if selected and selected != previous else None

        self.tab_id = wait_for(new_tab, 4)
        if self.tab_id is None:
            raise CyclePaused("Opera no abrió una pestaña para el scraper.")

    def require_foreground(self):
        if win32gui.GetForegroundWindow() != self.window.handle:
            raise CyclePaused("Vuelve a la ventana de Opera para continuar.")

    def require_tab(self):
        self.require_foreground()
        if self.selected_tab() != self.tab_id:
            raise CyclePaused("Vuelve a la pestaña de LinkedIn que abrió el scraper.")

    def before_action(self, delay):
        self.require_tab()
        if self.last_action_at is not None:
            remaining = self.last_action_at + delay - time.monotonic()
            if remaining > 0:
                time.sleep(remaining)
                self.require_tab()

    def record_action(self):
        self.last_action_at = time.monotonic()
        self.click_delay = random.randint(self.click_delay_min, self.click_delay_max)

    def address(self):
        edits = list(controls(self.window, "Edit", class_name="AddressTextfieldView"))
        return edits[0] if len(edits) == 1 else None

    def main_document(self):
        address = self.address()
        url = linkedin_url(link_value(address)) if address else urlsplit("")
        if url.path.startswith(AUTH_PATHS):
            raise CyclePaused("LinkedIn pide iniciar sesión o verificar tu cuenta en Opera.")
        for document in documents(self.window):
            current = linkedin_url(link_value(document))
            if current.path and current.path.rstrip("/") == url.path.rstrip("/"):
                return document
        return None

    def go(self, url):
        self.before_action(self.navigation_delay)
        keyboard.send_keys("^l")

        def focused_address():
            edit = self.address()
            return edit if edit and edit.element_info.element.CurrentHasKeyboardFocus else None

        edit = wait_for(focused_address, 4)
        if edit is None:
            raise CyclePaused("Opera no enfocó su barra de direcciones.")
        self.require_foreground()
        literal = re.sub(r"([+^%~()[\]{}])", r"{\1}", url)
        keyboard.send_keys(literal, pause=0.005)

        def address_is_ready():
            return edit.element_info.element.CurrentHasKeyboardFocus and link_value(edit) == url

        if not wait_for(address_is_ready, 6):
            raise CyclePaused("La barra de Opera no contiene la dirección esperada.")
        self.require_foreground()
        keyboard.send_keys("{ENTER}")
        self.record_action()

        target = urlsplit(url)
        query = parse_qs(target.query)

        def loaded():
            self.require_foreground()
            # Consultar el foco también activa la exposición web con algunos proveedores UIA.
            IUIA().iuia.GetFocusedElement()
            document = self.main_document()
            if document is None:
                return None
            current = linkedin_url(link_value(document))
            if current.path.startswith(AUTH_PATHS):
                raise CyclePaused("LinkedIn pide iniciar sesión o verificar tu cuenta en Opera.")
            if target.path == "/jobs/search/":
                if current.path.rstrip("/") not in ("/jobs/search", "/jobs/search-results"):
                    return None
                actual_query = parse_qs(current.query)
                if any(actual_query.get(key) != value for key, value in query.items()
                       if key != "start" or value != ["0"]):
                    return None
            elif target.path != current.path and (
                not JOB_PATH.match(target.path) or job_id(url) != job_id(link_value(document))
            ):
                return None
            return document

        document = wait_for(loaded, 12)
        if document is None:
            raise PageTimeout("Opera no mostró la página accesible con la dirección esperada.")
        return document

    def invoke(self, control):
        self.before_action(self.click_delay)
        if not control.is_enabled():
            raise PageTimeout("El control esperado está deshabilitado.")
        control.iface_invoke.Invoke()
        self.record_action()

    def activate_with_keyboard(self, control):
        self.before_action(self.click_delay)
        if not control.is_enabled():
            raise PageTimeout("El botón está deshabilitado.")
        control.set_focus()
        if not wait_for(lambda: control.element_info.element.CurrentHasKeyboardFocus, 2):
            raise PageTimeout("Opera no enfocó el botón.")
        self.require_tab()
        if not control.element_info.element.CurrentHasKeyboardFocus:
            raise PageTimeout("El botón perdió el foco.")
        keyboard.send_keys("{ENTER}")
        self.record_action()

    def select_radio(self, control):
        if not control.is_selected():
            self.before_action(self.click_delay)
            if not control.is_enabled():
                return False
            control.select()
            self.record_action()
        return control.is_selected()


def session_document(tab):
    try:
        document = tab.go(f"{JOBS}/")
    except PageTimeout as error:
        raise CyclePaused(
            "Opera no expuso los controles de LinkedIn. Comprueba la pestaña y la "
            "opción Web accessibility en opera://accessibility/."
        ) from error

    def authenticated():
        current = tab.main_document()
        if current and has_account_nav(current):
            return current
        if current and any(named_controls(current, kind, SIGN_IN)
                           for kind in ("Hyperlink", "Button", "Text")):
            raise CyclePaused("Inicia sesión manualmente en la pestaña de Opera.")
        return None

    if has_account_nav(document) or wait_for(authenticated, 8):
        return
    raise CyclePaused("No pude verificar la sesión de LinkedIn en esta ventana de Opera.")


def result_cards(document):
    for button in controls(document, "Button"):
        name = button.window_text().strip()
        if not DISMISS_CARD.match(name):
            match = CARD_TITLE.search(name)
            if match:
                key = SELECTED_CARD.sub("", name[:match.start()]).strip()
                yield key, match[1] or match[2], button


def read_result_page(tab, query):
    document = tab.main_document()
    if document is None:
        return None
    url = linkedin_url(link_value(document))
    params = parse_qs(url.query)
    if (url.path.rstrip("/") not in ("/jobs/search", "/jobs/search-results")
            or params.get("keywords") != [query]):
        return None
    start = params.get("start", ["0"])[0]
    if not start.isascii() or not start.isdecimal():
        return None
    offset = int(start)
    reported_total = None
    for item in document.element_info.descendants(control_type="Text"):
        match = RESULT_COUNT.match(item.name.strip())
        if match:
            reported_total = int(re.sub(r"[.,\s]", "", match[1]))
            break
    cards = {key: title for key, title, _ in result_cards(document)}
    if cards:
        return SearchPage(cards, {}, offset, reported_total) if job_id(url.geturl()) else None
    links = {}
    for link in controls(document, "Hyperlink"):
        match = JOB_PATH.match(linkedin_url(link_value(link)).path)
        if match and link.window_text().strip():
            links.setdefault(match[1], link.window_text())
    if links or named_controls(document, "Text", NO_JOBS):
        return SearchPage({}, links, offset, reported_total)
    return None


def wait_for_result_page(tab, query, previous):
    last_state = None
    stable_since = 0.0

    def ready():
        nonlocal last_state, stable_since
        page = read_result_page(tab, query)
        if page is None or (
            previous is not None
            and (page.signature == previous.signature or (page.empty and page.offset == previous.offset))
        ):
            last_state = None
            return None
        state = page.offset, page.signature
        now = time.monotonic()
        if state != last_state:
            last_state, stable_since = state, now
            return None
        return page if now - stable_since >= (3 if page.empty else 1) else None

    return wait_for(ready, 15)


def next_page_button(document, next_number):
    buttons = list(controls(document, "Button"))
    numbered = [(button, PAGE_BUTTON.match(button.window_text().strip())) for button in buttons]
    numbered = [(button, int(match[1])) for button, match in numbered if match]
    targets = [button for button, number in numbered if number == next_number and button.is_enabled()]
    if len(targets) == 1:
        return targets[0], True

    explicit = [button for button in buttons if NEXT_PAGE.fullmatch(button.window_text().strip())]
    enabled = [button for button in explicit if button.is_enabled()]
    if len(enabled) == 1:
        return enabled[0], True
    if numbered and not explicit:
        # El texto «Siguiente» también aparece en carruseles dentro de la ficha.
        for number_button, _ in numbered:
            group = number_button.parent()
            if group is not None and group.element_info.control_type == "ListItem":
                group = group.parent()
            if group is None or group.element_info.control_type not in ("List", "Group"):
                continue
            next_buttons = [button for button in named_controls(group, "Button", NEXT_SHORT)
                            if button.is_enabled()]
            if len(next_buttons) == 1:
                return next_buttons[0], True
    return None, bool(numbered or explicit)


def advance_result_page(tab, query, hours, geo_id, index):
    tab.before_action(tab.navigation_delay)
    document = tab.main_document()
    if document is None:
        raise PageTimeout("No pude leer el paginador de LinkedIn.")
    button, has_paginator = next_page_button(document, index + 1)
    if button is not None:
        try:
            tab.invoke(button)
        except NoPatternInterfaceError:
            tab.activate_with_keyboard(button)
        return "paginador"
    if has_paginator:
        return None
    tab.go(search_url(query, hours, index * 25, geo_id))
    return "dirección de la página"


def open_result_card(tab, key, title):
    def selected_id():
        document = tab.main_document()
        if document is None:
            return None
        candidate = job_id(link_value(document))
        page_title = document.window_text().split(" | ")
        if (candidate and page_title[0].strip().casefold() == title.strip().casefold()
                and (len(page_title) < 2 or page_title[1].strip().casefold() in key.casefold())):
            return candidate
        return None

    selected = selected_id()
    if selected:
        return selected

    tab.before_action(tab.click_delay)
    document = tab.main_document()
    if document is None:
        return None
    previous = job_id(link_value(document))
    buttons = [button for current, _, button in result_cards(document) if current == key]
    if len(buttons) != 1:
        return None
    try:
        tab.invoke(buttons[0])
    except NoPatternInterfaceError:
        tab.activate_with_keyboard(buttons[0])
    def changed_selection():
        current = selected_id()
        return current if current != previous else None

    return wait_for(changed_selection, 6)


def discover(tab, hours, max_pages, geo_id, metrics):
    found = {}
    for query in dict.fromkeys(query.strip() for query in QUERIES if query.strip()):
        summary = metrics[query] = SearchMetrics()
        logging.info("Buscando %s", query)
        previous = None
        for index in range(max_pages):
            try:
                if index == 0:
                    tab.go(search_url(query, hours, 0, geo_id))
                    navigation = "búsqueda inicial"
                else:
                    navigation = advance_result_page(tab, query, hours, geo_id, index)
            except (PageTimeout, *STALE_CONTROL) as error:
                summary.end_reason = "error de navegación"
                logging.warning("Página %s para %s: %s", index + 1, query, error)
                break
            if navigation is None:
                summary.end_reason = "paginador sin página siguiente"
                break
            page = wait_for_result_page(tab, query, previous)
            if page is None:
                summary.end_reason = "página sin confirmar o repetida"
                logging.warning("%s, página %s: LinkedIn no mostró una página nueva estable.",
                                query, index + 1)
                break
            summary.pages += 1
            if summary.reported_total is None:
                summary.reported_total = page.reported_total
            if page.empty:
                summary.end_reason = "sin resultados"
                break
            summary.cards += len(page.cards) + len(page.links)
            excluded = unreadable = 0
            batch = list(page.links.items())
            logging.info("%s, página %s por %s: %s tarjetas o enlaces detectados.",
                         query, index + 1, navigation, len(page.cards) + len(page.links))
            for key, title in page.cards.items():
                if NON_REMOTE_CARD.search(key):
                    excluded += 1
                    continue
                try:
                    candidate = open_result_card(tab, key, title)
                except (PageTimeout, *STALE_CONTROL) as error:
                    logging.warning("No pude leer la tarjeta %s: %s", title, error)
                    candidate = None
                if candidate:
                    batch.append((candidate, title))
                else:
                    unreadable += 1
            duplicates = 0
            for candidate, title in batch:
                summary.ids.add(candidate)
                if candidate in found:
                    duplicates += 1
                else:
                    found[candidate] = title
            summary.new += len(batch) - duplicates
            summary.duplicates += duplicates
            summary.excluded_remote += excluded
            summary.unreadable += unreadable
            logging.info("%s, página %s: %s identificadas, %s nuevas, %s duplicadas, "
                         "%s no remotas y %s sin identificar.",
                         query, index + 1, len(batch), len(batch) - duplicates, duplicates,
                         excluded, unreadable)
            previous = page
        else:
            summary.end_reason = "límite de --pages"
    return found


def posted_within(details, hours):
    match = JOB_AGE.search(details)
    if match:
        count, unit = (match[1], match[2]) if match[1] else (match[3], match[4])
        age = int(count) if count.isdecimal() else 1
        return age < (hours if unit.lower().startswith("h") else hours * 60)
    return bool(re.search(
        r"\b(?:just now|moments ago|hace un momento|hace unos segundos|reci[eé]n publicado)\b",
        details, re.I,
    ))


def eligible_job(tab, candidate, hours):
    document = tab.main_document()
    if document is None:
        return None
    if job_id(link_value(document)) != candidate:
        raise CyclePaused("Opera cambió de vacante en mitad del ciclo.")
    for button in named_controls(document, "Button", EASY_APPLY):
        if not button.is_enabled():
            continue
        section = button.parent()
        for _ in range(6):
            if section is None or section.element_info.control_type == "Document":
                break
            details = [node.name for node in section.element_info.descendants(control_type="Text")
                       if node.name]
            if posted_within("\n".join(details), hours):
                badges = details + [node.name for role in ("Hyperlink", "Button")
                                    for node in section.element_info.descendants(control_type=role)]
                if any(REMOTE_BADGE.fullmatch(label.strip()) for label in badges):
                    return button, document.window_text()
            section = section.parent()
    return None


def match_job(tab, candidate, hours):
    tab.go(f"{JOBS}/view/{candidate}/")
    return wait_for(lambda: eligible_job(tab, candidate, hours), 5)


def application_dialog(tab, candidate):
    document = tab.main_document()
    if document is None or job_id(link_value(document)) != candidate:
        raise CyclePaused("La pestaña dejó de mostrar la vacante que estaba en revisión.")
    dialogs = [
        control
        for role in ("Window", "Group", "Pane")
        for control in named_controls(document, role, APPLICATION_TITLE)
        if control.element_info.element.CurrentAriaRole in ("dialog", "alertdialog")
    ]
    if len(dialogs) == 1:
        return dialogs[0]
    return None


def first_resume(tab, dialog):
    # Los controles nuevos pueden adjuntar el nombre a la opción o exponerlo como texto separado.
    radios = named_controls(dialog, "RadioButton", RESUME)
    if radios:
        return tab.select_radio(radios[0])

    labels = named_controls(dialog, "Text", RESUME)
    if not labels:
        return None
    first = labels[0]
    card = first.parent()
    for _ in range(5):
        if card is None or card.element_info.runtime_id == dialog.element_info.runtime_id:
            break
        if any(item.window_text() != first.window_text()
               for item in named_controls(card, "Text", RESUME)):
            break
        radios = list(controls(card, "RadioButton"))
        if len(radios) == 1:
            return tab.select_radio(radios[0])
        if named_controls(card, "Text", SELECTED) or named_controls(card, "Button", SELECTED):
            return True
        buttons = named_controls(card, "Button", SELECT)
        if len(buttons) == 1 and buttons[0].is_enabled():
            tab.invoke(buttons[0])
            return bool(wait_for(lambda: named_controls(card, "Text", SELECTED)
                                 or named_controls(card, "Button", SELECTED), 4))
        card = card.parent()
    return False


def form_signature(dialog):
    return tuple((item.control_type, item.name) for item in dialog.element_info.descendants())


def form_fields(dialog):
    values = []
    missing = False
    invalid = False
    for role in ("Edit", "ComboBox", "RadioButton", "CheckBox"):
        for control in controls(dialog, role):
            if not control.is_enabled():
                continue
            element = control.element_info.element
            required = element.CurrentIsRequiredForForm or control.window_text().rstrip().endswith("*")
            invalid |= not element.CurrentIsDataValidForForm
            try:
                if role == "CheckBox":
                    value = control.iface_toggle.CurrentToggleState
                    empty = value != 1
                elif role == "RadioButton":
                    value = control.is_selected()
                    # Cada opción individual puede estar desmarcada aunque el grupo sea válido.
                    empty = False
                else:
                    try:
                        value = (control.iface_value.CurrentValue or "").strip()
                    except NoPatternInterfaceError:
                        if role != "ComboBox":
                            continue
                        selection = control.iface_selection.GetCurrentSelection()
                        value = selection.GetElement(0).CurrentName.strip() if selection.Length else ""
                    empty = not value or bool(EMPTY_OPTION.fullmatch(value))
            except NoPatternInterfaceError:
                continue
            values.append((role, value))
            missing |= bool(required and empty)

    for group in controls(dialog, "Group"):
        element = group.element_info.element
        if element.CurrentAriaRole == "radiogroup":
            invalid |= not element.CurrentIsDataValidForForm
            if element.CurrentIsRequiredForForm:
                radios = [control for control in controls(group, "RadioButton") if control.is_enabled()]
                if radios:
                    missing |= not any(radio.is_selected() for radio in radios)
    return tuple(values), missing, invalid


def form_action(dialog):
    return (named_controls(dialog, "Button", SUBMIT)
            or named_controls(dialog, "Button", REVIEW)
            or named_controls(dialog, "Button", NEXT))


def wait_for_manual_input(tab, candidate, dialog):
    initial_values, _, _ = form_fields(dialog)
    initial_step = form_signature(dialog)
    initial_actions = form_action(dialog)
    initially_enabled = len(initial_actions) == 1 and initial_actions[0].is_enabled()
    logging.info(
        "Vacante %s: completa los campos pendientes en Opera. "
        "El flujo seguirá cuando detecte el cambio. Puedes cerrar el formulario para omitirlo.",
        candidate,
    )
    ready_state = None
    while True:
        time.sleep(2)
        if not win32gui.IsWindow(tab.window.handle):
            raise CyclePaused("La ventana de Opera se cerró.")
        try:
            tab.require_tab()
        except CyclePaused:
            ready_state = None
            continue
        try:
            current = application_dialog(tab, candidate)
            if current is None:
                return False
            values, missing, invalid = form_fields(current)
            step = form_signature(current)
            actions = form_action(current)
            enabled = len(actions) == 1 and actions[0].is_enabled()
        except COMError:
            ready_state = None
            continue
        edited = values != initial_values
        changed = edited or step != initial_step or enabled != initially_enabled
        if not (enabled and not missing and changed and (not invalid or edited)):
            ready_state = None
            continue
        # Esperar dos lecturas iguales para no avanzar mientras el usuario sigue escribiendo.
        state = values, step
        if state == ready_state:
            logging.info("Vacante %s: cambios detectados. Retomando formulario.", candidate)
            return True
        ready_state = state


def open_application(tab, candidate, hours):
    tab.before_action(tab.click_delay)
    dialog = application_dialog(tab, candidate)
    if dialog is not None:
        return dialog
    match = wait_for(lambda: eligible_job(tab, candidate, hours), 5)
    if match is None:
        raise PageTimeout("Solicitud sencilla dejó de estar disponible durante la espera.")
    try:
        tab.invoke(match[0])
    except COMError as error:
        if error.hresult & 0xFFFFFFFF != UIA_ELEMENT_NOT_AVAILABLE:
            raise
    except NoPatternInterfaceError:
        pass
    dialog = wait_for(lambda: application_dialog(tab, candidate), 6)
    if dialog is not None:
        return dialog

    tab.before_action(tab.click_delay)
    dialog = application_dialog(tab, candidate)
    if dialog is not None:
        return dialog
    match = wait_for(lambda: eligible_job(tab, candidate, hours), 5)
    if match is None:
        return None
    logging.info("Vacante %s: abriendo Solicitud sencilla con el teclado.", candidate)
    tab.activate_with_keyboard(match[0])
    return wait_for(lambda: application_dialog(tab, candidate), 6)


def apply(tab, db, candidate, hours):
    logging.info("Vacante %s: esperando antes de abrir Solicitud sencilla.", candidate)
    dialog = open_application(tab, candidate, hours)
    if dialog is None:
        return "no pude abrir o identificar el formulario de Solicitud sencilla"
    logging.info("Vacante %s: formulario abierto.", candidate)
    resume_selected = False
    steps = 0
    while steps < 12:
        tab.before_action(tab.click_delay)
        dialog = wait_for(lambda: application_dialog(tab, candidate), 4)
        if dialog is None:
            return "el formulario se cerró durante la espera"
        if not resume_selected:
            selected = first_resume(tab, dialog)
            if selected is False:
                return "no pude verificar el primer CV"
            if selected:
                resume_selected = True
                logging.info("Vacante %s: primer CV verificado.", candidate)

        _, missing, _ = form_fields(dialog)
        if missing:
            if not wait_for_manual_input(tab, candidate, dialog):
                return "formulario cerrado sin enviar"
            continue

        send = named_controls(dialog, "Button", SUBMIT)
        if send:
            if not resume_selected or len(send) != 1:
                return "falta verificar el CV o el botón de envío"
            if not send[0].is_enabled():
                if not wait_for_manual_input(tab, candidate, dialog):
                    return "formulario cerrado sin enviar"
                continue
            button_id = send[0].element_info.runtime_id
            tab.before_action(tab.click_delay)
            current_dialog = application_dialog(tab, candidate)
            send = named_controls(current_dialog, "Button", SUBMIT) if current_dialog else []
            if (len(send) != 1 or send[0].element_info.runtime_id != button_id
                    or not send[0].is_enabled()):
                return "el botón de envío cambió durante la espera"
            _, missing, invalid = form_fields(current_dialog)
            if missing or invalid:
                if not wait_for_manual_input(tab, candidate, current_dialog):
                    return "formulario cerrado sin enviar"
                continue
            # Registrar antes del clic para evitar un reenvío ante una confirmación ambigua.
            inserted = db.execute(
                "INSERT OR IGNORE INTO attempts VALUES (?, 'pendiente_de_verificar')", (candidate,)
            ).rowcount
            db.commit()
            if not inserted:
                return "ya se registró un intento"
            logging.info("Vacante %s: activando Enviar solicitud.", candidate)
            try:
                tab.invoke(send[0])
            except STALE_CONTROL:
                logging.warning("Vacante %s: Opera no confirmó la acción de envío.", candidate)

            def confirmation():
                document = tab.main_document()
                return document and job_id(link_value(document)) == candidate and (
                    named_controls(document, "Text", SUCCESS)
                    or named_controls(document, "Group", SUCCESS)
                )

            if not wait_for(confirmation, 9):
                return "envío pendiente de verificar en LinkedIn"
            db.execute("UPDATE attempts SET status = 'enviada' WHERE job_id = ?", (candidate,))
            db.commit()
            return "enviada"

        advance = named_controls(dialog, "Button", REVIEW) or named_controls(dialog, "Button", NEXT)
        if len(advance) != 1:
            return "no pude identificar el botón para avanzar"
        if not advance[0].is_enabled():
            if not wait_for_manual_input(tab, candidate, dialog):
                return "formulario cerrado sin enviar"
            continue
        before = form_signature(dialog)
        tab.before_action(tab.click_delay)
        dialog = application_dialog(tab, candidate)
        if dialog is None or form_signature(dialog) != before:
            return "el paso del formulario cambió durante la espera"
        advance = named_controls(dialog, "Button", REVIEW) or named_controls(dialog, "Button", NEXT)
        if len(advance) != 1 or not advance[0].is_enabled():
            return "el botón para avanzar dejó de estar disponible"
        logging.info("Vacante %s: activando %s.", candidate, advance[0].window_text())
        tab.invoke(advance[0])

        def next_step():
            current = application_dialog(tab, candidate)
            if current and form_signature(current) != before:
                return current
            return None

        dialog = wait_for(next_step, 5)
        if dialog is None:
            current_dialog = application_dialog(tab, candidate)
            if current_dialog is None or not wait_for_manual_input(tab, candidate, current_dialog):
                return "formulario cerrado sin enviar"
            continue
        _, missing, invalid = form_fields(dialog)
        if missing or invalid:
            if not wait_for_manual_input(tab, candidate, dialog):
                return "formulario cerrado sin enviar"
        else:
            steps += 1
    return "formulario sin completar"


def run_cycle(tab, db, args):
    session_document(tab)
    jobs = discover(tab, args.hours, args.pages, args.geo_id)
    logging.info("Vacantes únicas en la búsqueda: %s", len(jobs))
    matched = 0
    for candidate, title in jobs.items():
        previously_attempted = db.execute("SELECT 1 FROM attempts WHERE job_id = ?", (candidate,))
        if previously_attempted.fetchone():
            continue
        try:
            match = match_job(tab, candidate, args.hours)
            if match is None:
                continue
            _, page_title = match
            matched += 1
            logging.info("%s | %s/view/%s/", page_title or title, JOBS, candidate)
            if not args.dry_run:
                logging.info("Vacante %s: %s", candidate, apply(tab, db, candidate, args.hours))
        except (PageTimeout, *STALE_CONTROL) as error:
            logging.warning("Vacante %s: %s", candidate, error)
        if db.execute("SELECT 1 FROM attempts WHERE job_id = ?", (candidate,)).fetchone():
            logging.info("Pausa de %s segundos tras el intento de envío.", args.delay_seconds)
            time.sleep(args.delay_seconds)
    logging.info("Vacantes verificadas con Solicitud sencilla y antigüedad válida: %s", matched)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--hours", type=int, choices=(12, 24), default=24)
    parser.add_argument("--pages", type=int, default=4, help="Páginas por búsqueda")
    parser.add_argument("--interval-minutes", type=int, default=60,
                        help="Minutos entre inicios de ciclo (por defecto: 60)")
    parser.add_argument("--geo-id", type=int, default=DEFAULT_GEO_ID,
                        help="ID de ubicación de LinkedIn (por defecto: México)")
    parser.add_argument("--window", type=int, help="ID de la ventana abierta de Opera")
    parser.add_argument("--list-windows", action="store_true", help="Muestra los IDs de Opera")
    parser.add_argument("--navigation-delay", type=int, default=8,
                        help="Segundos mínimos antes de navegar a otra página (por defecto: 8)")
    parser.add_argument("--click-delay", type=int,
                        help="Pausa fija en segundos, o mínima si se indica --click-delay-max")
    parser.add_argument("--click-delay-max", type=int,
                        help="Pausa máxima en segundos (rango predeterminado: 4 a 12)")
    parser.add_argument("--delay-seconds", type=int, choices=(30, 60, 120, 180), default=30,
                        help="Segundos de pausa tras cada intento de envío (por defecto: 30)")
    parser.add_argument("--once", action="store_true", help="Ejecuta un solo ciclo")
    parser.add_argument("--dry-run", action="store_true", help="Lista vacantes sin abrir formularios")
    args = parser.parse_args()
    if min(args.pages, args.geo_id, args.interval_minutes) < 1:
        parser.error("--pages, --geo-id y --interval-minutes deben ser mayores que cero")
    click_delay_min = args.click_delay if args.click_delay is not None else 4
    click_delay_max = args.click_delay_max
    if click_delay_max is None:
        click_delay_max = click_delay_min if args.click_delay is not None else 12
    if args.navigation_delay < 1 or not 1 <= click_delay_min <= click_delay_max:
        parser.error("Las pausas deben ser de al menos un segundo y el máximo debe ser igual o mayor al mínimo")

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    windows = opera_windows()
    if args.list_windows:
        for window in windows:
            print(f"{window.handle}  {window.window_text()}")
        return
    try:
        tab = OperaTab(choose_window(windows, args.window), args.navigation_delay,
                       click_delay_min, click_delay_max)
        tab.open()
    except (CyclePaused, *STALE_CONTROL) as error:
        logging.error("%s", error)
        raise SystemExit(1) from error

    DATA.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DATA / "solicitudes.sqlite3") as db:
        db.execute("CREATE TABLE IF NOT EXISTS attempts (job_id TEXT PRIMARY KEY, status TEXT)")
        while True:
            started = time.monotonic()
            try:
                run_cycle(tab, db, args)
            except (CyclePaused, PageTimeout, *STALE_CONTROL) as error:
                logging.warning("Ciclo en pausa. %s", error)
                if args.once:
                    raise SystemExit(1) from error
            if args.once:
                return
            remaining = max(0, args.interval_minutes * 60 - (time.monotonic() - started))
            logging.info("El próximo ciclo comenzará en %.0f segundos.", remaining)
            time.sleep(remaining)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        pass
