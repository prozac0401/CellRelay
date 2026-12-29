"""Run the same Qt, Excel and browser paths as the desktop, with all HTTP intercepted."""

import asyncio
import json
import os
import time
from functools import partial
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock

import pytest
from openpyxl import Workbook
from PySide6.QtCore import QCoreApplication
from PySide6.QtWidgets import QMessageBox
from test_aws_add_user import DETAIL, FORM, detail_html, form_html

from app.browser.browser_worker import BrowserWorker
from app.config.settings import AWS_LOGIN_URL
from app.core.controller import CellRelayController
from app.core.state import AppState
from app.excel.excel_reader import ExcelReader
from app.ui.main_window import MainWindow


def wait_until(predicate, seconds=8):
    deadline = time.monotonic() + seconds
    while not predicate() and time.monotonic() < deadline:
        QCoreApplication.processEvents()
        time.sleep(0.01)
    assert predicate()


@pytest.fixture
def roster(tmp_path, sample_user):
    book = Workbook()
    sheet = book.active
    sheet.title = "Data"
    sheet.append([None] * 4)
    sheet["B4"], sheet["C4"], sheet["D4"] = "ID", "Name", "Team"
    for _ in range(3):
        sheet.append([None, sample_user.user_id, sample_user.name, sample_user.team])
    path = tmp_path / "input.xlsx"
    book.save(path)
    return path


@pytest.fixture
def controller(tmp_path, monkeypatch):
    monkeypatch.setattr(
        "app.core.controller.ExcelReader", partial(ExcelReader, backend="ooxml")
    )
    control = CellRelayController(tmp_path)
    try:
        yield control
    finally:
        control.shutdown()
        wait_until(lambda: control.wait_for_shutdown(1), seconds=20)


def test_tab_through_worker_and_back(controller, roster, monkeypatch, sample_user):
    events = []
    submissions = []
    rows = 3
    if path := os.environ.get("CELLRELAY_TEST_WORKBOOK"):
        # Run the same test with a private workbook and the native reader.
        # Reject any record outside the one authorized test identity.
        roster = Path(path)
        controller._excel = ExcelReader(backend="com")
        reader = ExcelReader(backend="ooxml")
        try:
            reader.load(roster)
            reader.select_sheet("Sheet1")
            batch = reader.read_user_records("B5")
            assert len(batch) == 36
            assert all(
                (r.email, r.name, r.team)
                == (sample_user.email, sample_user.name, sample_user.team)
                for r in batch
            )
            rows = len(batch)
        finally:
            reader.close()
    before = roster.read_bytes()

    async def offline_browser(self, url, channel):
        await self._ensure_playwright()
        self._browser = await self._playwright.chromium.launch(
            channel="msedge", headless=True
        )
        self._context = await self._browser.new_context(service_workers="block")

        async def local_only(route):
            if route.request.url not in {FORM, DETAIL}:
                await route.abort()
                return
            events.append(route.request.url)
            html = (
                form_html(sample_user)
                if route.request.url == FORM
                else detail_html(sample_user)
            )
            await route.fulfill(content_type="text/html; charset=utf-8", body=html)

        await self._context.route("**/*", local_only)
        self._page = await self._context.new_page()
        self._page.on(
            "console",
            lambda m: (
                submissions.append(json.loads(m.text)) if m.type == "log" else None
            ),
        )
        await self._page.goto(FORM)
        self.browser_opened.emit(url, channel)

    monkeypatch.setattr(BrowserWorker, "_open_browser", offline_browser)
    monkeypatch.setattr(
        QMessageBox, "question", lambda *args: QMessageBox.StandardButton.Yes
    )
    controller._settings.start_cell = "B6"
    view = MainWindow(controller)
    assert view.start_cell_edit.text() == "B6"
    view.workflow_tabs.setCurrentIndex(1)
    assert view.start_cell_edit.text() == "B5"
    view.excel_path_edit.setText(str(roster))
    controller.load_excel(str(roster))
    view.open_browser_button.click()
    wait_until(lambda: controller._browser_open, 20)
    assert not view.start_button.isEnabled()
    view.test_selector_button.click()
    wait_until(lambda: controller.aws_add_user_ready)
    assert not controller.aws_page_ready
    assert view.user_form_url_edit.text() == FORM
    assert view.start_button.isEnabled() and not submissions
    view.start_button.click()
    assert not view.workflow_tabs.isEnabled()
    wait_until(
        lambda: controller.state in {AppState.ERROR, AppState.COMPLETED}, 60 + rows * 3
    )
    assert controller.state == AppState.COMPLETED, controller.progress.last_message
    assert events == [FORM, DETAIL] * rows
    assert (
        submissions
        == [
            [
                sample_user.email,
                sample_user.name,
                "Role Learner",
                sample_user.team,
                True,
            ]
        ]
        * rows
    )
    assert controller.progress.processed_count == rows
    assert controller.progress.current_cell == f"B{5 + rows}"
    assert not controller.aws_add_user_ready
    assert not view.start_button.isEnabled()
    assert controller._store.load_progress().last_completed_cell == f"B{4 + rows}"
    assert controller._store.load_progress().start_cell == "B5"
    assert controller._store.load_settings().start_cell == "B6"
    assert sample_user.user_id not in controller._store.progress_path.read_text("utf8")
    assert roster.read_bytes() == before
    view.close()


def test_login_navigation_may_be_pending_and_multiple_forms_are_ambiguous(monkeypatch):
    worker = BrowserWorker()
    page = SimpleNamespace(url=AWS_LOGIN_URL, is_closed=lambda: False)
    worker._context = SimpleNamespace(pages=[page])
    check = AsyncMock(return_value=FORM)
    monkeypatch.setattr(
        worker, "_user_workflow", lambda *_: SimpleNamespace(verify=check)
    )

    async def exercise():
        asyncio.get_running_loop().call_later(0.18, setattr, page, "url", FORM)
        assert await worker._verify_user_form(2) == FORM
        worker._context.pages.append(SimpleNamespace(url=FORM, is_closed=lambda: False))
        with pytest.raises(RuntimeError, match="하나만"):
            await worker._verify_user_form(2)
        check.assert_awaited_once()

    asyncio.run(exercise())


def start(c, path):
    c.start_job(str(path), "Data", "B5", AWS_LOGIN_URL, "textarea", "aws_add_user")


@pytest.fixture
def commands(controller):
    c = controller
    c._on_browser_opened(AWS_LOGIN_URL, "msedge")
    c._add_user_command.disconnect()
    pending = []
    c._add_user_command.connect(lambda *args: pending.append(args))
    return pending


def test_manual_user_start_records_real_cell_without_changing_training(
    controller, commands, roster
):
    c = controller
    c._settings.start_cell = "D12"
    c._on_user_form_tested(True, "OK", FORM)
    c.start_job(str(roster), "Data", "b6", AWS_LOGIN_URL, "textarea", "aws_add_user")
    assert commands[0][1].cell == "B6"
    assert c.progress.total_items == 2
    assert c._store.load_settings().start_cell == "D12"
    assert c._store.load_progress().start_cell == "B6"
    c.stop_job()
    wait_until(lambda: c.state == AppState.READY)
    assert c._store.load_progress().start_cell == "B6"


def test_training_check_cannot_authorize_user_add(controller, commands, roster):
    c = controller
    c._aws_page_ready = True
    start(c, roster)
    assert c.state == AppState.ERROR and not commands
    c._test_user_form_command.disconnect()
    c.test_target("aws_add_user", "")
    assert not c.aws_page_ready and not c.aws_add_user_ready
    c._on_user_form_tested(True, "OK", FORM)
    assert c.aws_add_user_ready
    c._test_aws_page_command.disconnect()
    c.test_target("aws_skill_builder", "")
    assert not c.aws_add_user_ready
    c._on_aws_page_tested(True, "OK", "other")
    start(c, roster)
    assert c.state == AppState.ERROR and not commands


def test_late_and_repeated_receipts_do_not_resubmit(controller, commands, roster):
    c = controller
    c._on_user_form_tested(True, "OK", FORM)
    start(c, roster)
    run = c._run_id
    assert len(commands) == 1
    c.pause_job()
    c._on_user_verified(run, "B5")
    c._on_user_verified(run, "B5")
    assert c._store.load_progress().phase == "AWS_USER_VERIFIED"
    assert c.progress.processed_count == 1 and len(commands) == 1
    c.resume_job()
    c._on_user_verified(run, "B5")
    c._on_user_verified(run - 1, "B6")
    assert len(commands) == 2 and c.progress.current_cell == "B6"
    c.stop_job()
    c._on_user_verified(run, "B6")
    wait_until(lambda: c.state == AppState.READY)
    assert c.progress.current_cell == "B7" and len(commands) == 2
    assert not c.aws_add_user_ready


@pytest.mark.parametrize("stage", ["ADD_USER_SUBMITTING", "ADD_USER_VERIFYING"])
def test_stop_after_add_is_uncertain_and_keeps_cell(
    controller, commands, roster, stage
):
    c = controller
    c._on_user_form_tested(True, "OK", FORM)
    start(c, roster)
    c._on_assignment_stage_changed(c._run_id, stage, "…")
    c.stop_job()
    wait_until(lambda: c.state == AppState.ERROR)
    assert c.progress.current_cell == "B5" and len(commands) == 1
    assert c._store.load_progress().last_error.startswith("STOPPED_UNCONFIRMED")
    assert not c.aws_add_user_ready


def test_failed_row_stops_without_retry(controller, commands, roster):
    c = controller
    c._on_user_form_tested(True, "OK", FORM)
    start(c, roster)
    c._on_worker_failure("aws_add_user", c._run_id, "팀 불일치", "")
    wait_until(lambda: c.state == AppState.ERROR)
    assert c.progress.current_cell == "B5" and len(commands) == 1
    assert "팀 불일치" in c._store.load_progress().last_error
    assert not c.aws_add_user_ready
