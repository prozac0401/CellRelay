"""Playwright worker that runs entirely on a dedicated QThread."""

from __future__ import annotations

import asyncio
import logging
import threading
import traceback
from enum import Enum
from typing import Any

from playwright.async_api import (
    Browser,
    BrowserContext,
    Page,
    Playwright,
    async_playwright,
)
from PySide6.QtCore import QObject, Signal, Slot

from app.browser.aws_add_user import AwsAddUser
from app.browser.aws_skill_builder import (
    AwsAssignmentCancelled,
    AwsSkillBuilderAssignment,
)
from app.excel.user_records import UserRecord

logger = logging.getLogger(__name__)


class InputMethod(str, Enum):
    """Input-strategy seam for future clipboard and keyboard support."""

    FILL = "fill"


_WATCHER_INSTALL_SCRIPT = r"""
(element, stableMs) => {
    const key = "__cellRelayClearWatcher";
    const previous = element[key];
    if (previous && typeof previous.dispose === "function") {
        previous.dispose();
    }

    const readValue = () => {
        if ("value" in element) {
            return String(element.value ?? "");
        }
        return String(element.textContent ?? "");
    };

    const watcher = {
        status: "waiting",
        emptySince: null,
        timer: null,
        interval: null,
        observer: null,
        disposed: false,
    };

    const cancelTimer = () => {
        if (watcher.timer !== null) {
            clearTimeout(watcher.timer);
            watcher.timer = null;
        }
    };

    const cleanup = () => {
        cancelTimer();
        if (watcher.interval !== null) {
            clearInterval(watcher.interval);
            watcher.interval = null;
        }
        if (watcher.observer !== null) {
            watcher.observer.disconnect();
        }
        element.removeEventListener("input", check);
        element.removeEventListener("change", check);
    };

    const check = () => {
        if (watcher.disposed || watcher.status !== "waiting") {
            return;
        }
        if (readValue() !== "") {
            watcher.emptySince = null;
            cancelTimer();
            return;
        }
        if (watcher.emptySince !== null) {
            return;
        }
        watcher.emptySince = performance.now();
        watcher.timer = setTimeout(() => {
            watcher.timer = null;
            if (!watcher.disposed && readValue() === "") {
                watcher.status = "cleared";
                watcher.clearedAt = Date.now();
                cleanup();
            } else {
                watcher.emptySince = null;
                check();
            }
        }, stableMs);
    };

    watcher.dispose = () => {
        watcher.disposed = true;
        watcher.status = "disposed";
        cleanup();
    };

    element[key] = watcher;
    element.addEventListener("input", check);
    element.addEventListener("change", check);
    watcher.observer = new MutationObserver(check);
    watcher.observer.observe(element, {
        attributes: true,
        childList: true,
        subtree: true,
        characterData: true,
    });

    // Events and MutationObserver are primary. This low-frequency fallback also
    // catches frameworks that assign the DOM value property without an event.
    const sampleMs = Math.min(200, Math.max(50, Math.floor(stableMs / 4)));
    watcher.interval = setInterval(check, sampleMs);
    check();
    return watcher.status;
}
"""

_WATCHER_STATUS_SCRIPT = r"""
element => element.__cellRelayClearWatcher?.status ?? "missing"
"""

_WATCHER_DISPOSE_SCRIPT = r"""
element => {
    const watcher = element.__cellRelayClearWatcher;
    if (watcher && typeof watcher.dispose === "function") {
        watcher.dispose();
    }
}
"""

_ELEMENT_INFO_SCRIPT = r"""
element => ({
    tag: element.tagName.toLowerCase(),
    type: String(element.getAttribute("type") ?? "text").toLowerCase(),
    disabled: Boolean(element.disabled),
    readOnly: Boolean(element.readOnly),
    contentEditable: element.getAttribute("contenteditable"),
})
"""


class BrowserWorker(QObject):
    """Own Playwright resources and serialize browser operations in one thread."""

    browser_opened = Signal(str, str)
    selector_tested = Signal(bool, str, int)
    aws_page_tested = Signal(bool, str, str)
    user_form_tested = Signal(bool, str, str)
    user_verified = Signal(int, str)
    text_inputted = Signal(int, str)
    clear_detected = Signal(int)
    assignment_stage_changed = Signal(int, str, str)
    assignment_completed = Signal(int)
    assignment_skipped = Signal(int, str)
    operation_cancelled = Signal(int, str)
    operation_failed = Signal(str, int, str, str)
    shutdown_finished = Signal()
    stop_acknowledged = Signal(int)

    def __init__(self) -> None:
        super().__init__()
        self._playwright: Playwright | None = None
        self._event_loop: asyncio.AbstractEventLoop | None = None
        self._browser: Browser | None = None
        self._context: BrowserContext | None = None
        self._page: Page | None = None
        self._user_page: Page | None = None
        self._user_return_url = ""
        self._browser_name = ""
        self._stop_event = threading.Event()
        self._pause_event = threading.Event()

    def reset_control_flags(self) -> None:
        """Thread-safe control call made before a new run is queued."""
        self._stop_event.clear()
        self._pause_event.clear()

    def request_pause(self) -> None:
        """Thread-safe pause request; no QThread event-loop turn is required."""
        self._pause_event.set()

    def request_resume(self) -> None:
        self._pause_event.clear()

    def request_stop(self) -> None:
        self._stop_event.set()
        self._pause_event.clear()

    @Slot(int)
    def acknowledge_stop(self, run_id: int) -> None:
        """Queued barrier: prior operations have returned before this slot runs."""
        self.stop_acknowledged.emit(run_id)

    @Slot(str, str)
    def open_browser(self, url: str, channel: str) -> None:
        try:
            self._run_async(self._open_browser(url, channel))
        except Exception as exc:  # noqa: BLE001 - Qt slot must report every failure.
            self._emit_failure("open_browser", 0, exc)

    async def _open_browser(self, url: str, channel: str) -> None:
        self._user_page = None
        await self._ensure_playwright()
        if self._browser is None or not self._browser.is_connected():
            assert self._playwright is not None
            try:
                self._browser = await self._playwright.chromium.launch(
                    channel=channel or "msedge",
                    headless=False,
                )
                actual_browser = channel or "msedge"
            except Exception:
                if (channel or "msedge") != "msedge":
                    raise
                logger.warning(
                    "Microsoft Edge launch failed; trying Playwright Chromium",
                    exc_info=True,
                )
                self._browser = await self._playwright.chromium.launch(headless=False)
                actual_browser = "chromium"
            self._browser_name = actual_browser
            self._context = await self._browser.new_context()
            self._page = await self._context.new_page()
        else:
            actual_browser = self._browser_name or channel or "msedge"
            if self._page is None or self._page.is_closed():
                assert self._context is not None
                self._page = await self._context.new_page()

        assert self._page is not None
        await self._page.goto(
            url,
            wait_until="domcontentloaded",
            timeout=30_000,
        )
        logger.info("Browser started (%s): %s", actual_browser, url)
        self.browser_opened.emit(url, actual_browser)

    @Slot(str)
    def test_selector(self, selector: str) -> None:
        try:
            self._run_async(self._test_selector(selector))
        except Exception as exc:
            message = f"Text 영역을 확인하지 못했습니다: {exc}"
            logger.exception("Selector test failed: %s", selector)
            self.selector_tested.emit(False, message, 0)

    async def _test_selector(self, selector: str) -> None:
        locator, count = await self._one_locator(selector)
        if count == 0:
            self.selector_tested.emit(
                False,
                "Selector에 해당하는 요소를 찾지 못했습니다.",
                0,
            )
            return
        if count > 1:
            self.selector_tested.emit(
                False,
                f"Selector에 해당하는 요소가 {count}개입니다. 하나만 선택되도록 수정하세요.",
                count,
            )
            return
        info = await self._validate_fillable(locator)
        tag = info["tag"]
        self.selector_tested.emit(
            True,
            f"Text 영역을 찾았습니다. ({tag}, 1개)",
            1,
        )
        logger.info("Selector found: %s", selector)

    @Slot(str)
    def test_aws_page(self, expected_url: str) -> None:
        """Read-only login/page readiness check; never enters an Excel value."""
        try:
            self._run_async(self._test_aws_page(expected_url))
        except Exception as exc:  # noqa: BLE001 - readiness failure is user-facing.
            message = f"AWS 페이지를 확인하지 못했습니다: {exc}"
            logger.warning("AWS training page readiness check failed: %s", exc)
            self.aws_page_tested.emit(False, message, "")

    async def _test_aws_page(self, expected_url: str) -> None:
        workflow = AwsSkillBuilderAssignment(
            page=await self._select_target_page(expected_url),
            stop_event=self._stop_event,
            pause_event=self._pause_event,
        )
        actual_url = await workflow.validate_ready(expected_url)
        message = (
            "AWS 교육 상세 페이지와 교육 할당 버튼을 확인했습니다. "
            "이제 작업을 시작할 수 있습니다."
        )
        logger.info("AWS training page readiness check passed: %s", actual_url)
        self.aws_page_tested.emit(True, message, actual_url)

    async def _user_checkpoint(self) -> bool:
        paused = False
        while self._pause_event.is_set() and not self._stop_event.is_set():
            paused = True
            await asyncio.sleep(0.1)
        if self._stop_event.is_set():
            raise AwsAssignmentCancelled("사용자 추가 작업을 중지했습니다.")
        return paused

    def _user_workflow(self, page: Page, run_id: int) -> AwsAddUser:
        async def stage(code: str, message: str) -> None:
            if run_id:
                self.assignment_stage_changed.emit(run_id, code, message)

        return AwsAddUser(page, checkpoint=self._user_checkpoint, stage=stage)

    @Slot()
    def test_user_form(self) -> None:
        self._user_page = None
        try:
            url = self._run_async(self._verify_user_form())
        except Exception as exc:  # noqa: BLE001 - report Qt slot failures to the controller.
            self.user_form_tested.emit(False, f"사용자 추가 화면 확인 실패: {exc}", "")
            return
        self.user_form_tested.emit(True, "개별 사용자 추가 화면을 확인했습니다.", url)

    def _user_forms(self) -> list[Page]:
        return [
            page for page in (self._context.pages if self._context else [])
            if not page.is_closed() and AwsAddUser.is_add_page(page.url)
        ]

    async def _verify_user_form(self, timeout_seconds: float = 15) -> str:
        # Manual login/navigation may have happened while the worker's asyncio
        # loop was idle. Process Playwright events before trusting the tab list.
        loop = asyncio.get_running_loop()
        deadline = loop.time() + timeout_seconds
        while True:
            await asyncio.sleep(0.15)
            await self._user_checkpoint()
            pages = self._user_forms()
            if pages or loop.time() >= deadline:
                break
        if len(pages) != 1:
            raise RuntimeError(
                "CellRelay에서 연 브라우저에 Admin → Users → Add individual user "
                "화면을 하나만 열어 주세요."
            )
        page = pages[0]
        url = await self._user_workflow(page, 0).verify()
        if self._user_forms() != [page] or page.url != url:
            raise RuntimeError("검사 중 사용자 추가 탭이 변경되었습니다. 다시 확인하세요.")
        self._page = self._user_page = page
        self._user_return_url = url
        return url

    @Slot(int, object, str)
    def add_aws_user(self, run_id: int, record: UserRecord, expected_url: str) -> None:
        try:
            page = self._user_page
            if (
                page is None or page.is_closed() or page is not self._page
                or page.url != self._user_return_url
            ):
                raise RuntimeError("확인한 탭이 닫히거나 변경되었습니다. 추가 화면을 다시 확인하세요.")
            self._run_async(
                self._user_workflow(page, run_id).add(
                    expected_url, record.email, record.name, record.team
                )
            )
        except AwsAssignmentCancelled:
            self.operation_cancelled.emit(run_id, "aws_add_user")
        except Exception as exc:  # noqa: BLE001 - never unwind across a Qt slot.
            # Playwright traces may contain the submitted personal data.
            message = str(exc) if isinstance(exc, RuntimeError) else "브라우저 상태를 확인하세요."
            self.operation_failed.emit("aws_add_user", run_id, message, type(exc).__name__)
        else:
            self._user_return_url = page.url
            self.user_verified.emit(run_id, record.cell)

    @Slot(int, str, str, str)
    def input_text(self, run_id: int, selector: str, text: str, method: str) -> None:
        try:
            self._run_async(self._input_text(run_id, selector, text, method))
        except Exception as exc:  # noqa: BLE001 - Qt slot must report every failure.
            if self._stop_event.is_set():
                self.operation_cancelled.emit(run_id, "input_text")
                return
            self._emit_failure("input_text", run_id, exc)

    async def _input_text(
        self,
        run_id: int,
        selector: str,
        text: str,
        method: str,
    ) -> None:
        if not await self._wait_until_resumed(run_id, "input_text"):
            return
        if InputMethod(method) is not InputMethod.FILL:
            raise ValueError(f"지원하지 않는 입력 방식입니다: {method}")
        locator, count = await self._one_locator(selector)
        if count != 1:
            raise RuntimeError(
                f"Text 영역이 정확히 1개여야 합니다. 현재 {count}개입니다."
            )
        await self._validate_fillable(locator)
        await locator.fill(text, timeout=10_000)
        actual = await locator.input_value(timeout=5_000)
        if actual != text:
            raise RuntimeError("입력 후 Text 영역의 값이 Excel 값과 일치하지 않습니다.")
        if actual == "":
            raise RuntimeError("빈 값은 입력 완료로 처리할 수 없습니다.")
        logger.info("Text inserted for run %s", run_id)
        self.text_inputted.emit(run_id, actual)

    @Slot(int, str, int, int)
    def wait_for_clear(
        self,
        run_id: int,
        selector: str,
        stable_empty_ms: int,
        status_check_interval_ms: int,
    ) -> None:
        """Wait for an event-driven, stable empty value without moving Excel state."""
        try:
            self._run_async(
                self._wait_for_clear(
                    run_id,
                    selector,
                    stable_empty_ms,
                    status_check_interval_ms,
                )
            )
        except Exception as exc:  # noqa: BLE001 - Qt slot must report every failure.
            if self._stop_event.is_set():
                self.operation_cancelled.emit(run_id, "wait_for_clear")
                return
            self._emit_failure("wait_for_clear", run_id, exc)

    async def _wait_for_clear(
        self,
        run_id: int,
        selector: str,
        stable_empty_ms: int,
        status_check_interval_ms: int,
    ) -> None:
        locator, count = await self._one_locator(selector)
        if count != 1:
            raise RuntimeError(
                f"Text 영역이 정확히 1개여야 합니다. 현재 {count}개입니다."
            )
        await locator.evaluate(_WATCHER_INSTALL_SCRIPT, max(100, stable_empty_ms))

        while True:
            if self._stop_event.is_set():
                await self._dispose_watcher(selector)
                self.operation_cancelled.emit(run_id, "wait_for_clear")
                return
            if self._pause_event.is_set():
                await asyncio.sleep(0.1)
                continue
            page = self._require_page()

            locator = page.locator(selector)
            count = await locator.count()
            if count == 1:
                status = await locator.evaluate(_WATCHER_STATUS_SCRIPT)
                if status == "cleared":
                    logger.info("Text cleared and stable for %sms", stable_empty_ms)
                    self.clear_detected.emit(run_id)
                    return
                if status == "missing":
                    # React can replace the element. A new stable-empty window
                    # starts on the replacement; a transient empty value is safe.
                    await locator.evaluate(
                        _WATCHER_INSTALL_SCRIPT,
                        max(100, stable_empty_ms),
                    )
            elif count > 1:
                raise RuntimeError(f"감시 중 Selector가 {count}개 요소와 일치했습니다.")

            interval_seconds = min(
                0.25,
                max(0.05, status_check_interval_ms / 1000.0),
            )
            await asyncio.sleep(interval_seconds)

    @Slot(int, str, str)
    def assign_aws_user(
        self,
        run_id: int,
        search_value: str,
        expected_url: str,
    ) -> None:
        """Run one AWS-specific assignment without exposing the value in logs."""
        try:
            self._run_async(self._assign_aws_user(run_id, search_value, expected_url))
        except AwsAssignmentCancelled:
            self.operation_cancelled.emit(run_id, "aws_assign_user")
        except Exception as exc:  # noqa: BLE001 - Qt slot must report every failure.
            if self._stop_event.is_set():
                self.operation_cancelled.emit(run_id, "aws_assign_user")
                return
            self._emit_failure("aws_assign_user", run_id, exc)

    async def _assign_aws_user(
        self,
        run_id: int,
        search_value: str,
        expected_url: str,
    ) -> None:
        if not await self._wait_until_resumed(run_id, "aws_assign_user"):
            return
        workflow = AwsSkillBuilderAssignment(
            page=await self._select_target_page(expected_url),
            stop_event=self._stop_event,
            pause_event=self._pause_event,
            on_stage=lambda stage, message: self.assignment_stage_changed.emit(
                run_id,
                stage,
                message,
            ),
        )
        result = await workflow.assign_user(search_value, expected_url)
        if result.assigned:
            logger.info(
                "AWS assignment UI submitted for run %s; administrator roster review required",
                run_id,
            )
            self.assignment_completed.emit(run_id)
            return
        logger.info("AWS user was not assigned for run %s", run_id)
        self.assignment_skipped.emit(run_id, result.skip_reason)

    @Slot()
    def shutdown(self) -> None:
        self.request_stop()
        try:
            self._run_async(self._shutdown())
        except Exception:
            logger.exception("Browser shutdown failed")
        finally:
            self._page = None
            self._user_page = None
            self._context = None
            self._browser = None
            self._playwright = None
            self._browser_name = ""
            if self._event_loop is not None:
                self._event_loop.close()
                self._event_loop = None
            self.shutdown_finished.emit()

    async def _shutdown(self) -> None:
        if self._context is not None:
            await self._context.close()
        if self._browser is not None:
            await self._browser.close()
        if self._playwright is not None:
            await self._playwright.stop()

    async def _ensure_playwright(self) -> None:
        if self._playwright is None:
            self._playwright = await async_playwright().start()

    def _run_async(self, coroutine: Any) -> Any:
        if self._event_loop is None:
            self._event_loop = asyncio.new_event_loop()
            asyncio.set_event_loop(self._event_loop)
        return self._event_loop.run_until_complete(coroutine)

    def _require_page(self) -> Page:
        if self._page is None or self._page.is_closed():
            raise RuntimeError("먼저 브라우저를 여세요.")
        return self._page

    async def _select_target_page(
        self,
        expected_url: str,
        timeout_ms: int = 15_000,
    ) -> Page:
        """Wait for login navigation/new tabs, then select the requested training."""
        timeout_ms = max(1_000, timeout_ms)
        loop = asyncio.get_running_loop()
        deadline = loop.time() + timeout_ms / 1000
        while loop.time() < deadline:
            if self._stop_event.is_set():
                raise AwsAssignmentCancelled("페이지 확인을 중지했습니다.")
            pages = list(self._context.pages) if self._context is not None else []
            if self._page is not None and self._page not in pages:
                pages.append(self._page)
            candidates = [
                page
                for page in pages
                if not page.is_closed()
                and AwsSkillBuilderAssignment.is_training_page(page.url)
                and (
                    not expected_url
                    or AwsSkillBuilderAssignment.is_same_training_destination(
                        expected_url, page.url
                    )
                )
            ]
            if len(candidates) > 1:
                raise RuntimeError(
                    "교육 상세 탭이 여러 개입니다. 작업할 탭 하나만 남겨주세요."
                )
            if candidates:
                self._page = candidates[0]
                return self._page
            await asyncio.sleep(0.2)
        raise RuntimeError(
            "CellRelay가 연 Edge에서 입력한 교육 상세 URL이 "
            f"{timeout_ms / 1000:g}초 안에 준비되지 않았습니다. "
            "수동 로그인과 페이지 이동이 완료되었는지 확인한 뒤 다시 시도하세요."
        )

    async def _one_locator(self, selector: str) -> tuple[Any, int]:
        if not selector.strip():
            raise ValueError("Text Selector를 입력하세요.")
        locator = self._require_page().locator(selector)
        return locator, await locator.count()

    @staticmethod
    async def _validate_fillable(locator: Any) -> dict[str, Any]:
        info: dict[str, Any] = await locator.evaluate(_ELEMENT_INFO_SCRIPT)
        tag = info["tag"]
        if tag not in {"textarea", "input"}:
            if info.get("contentEditable") == "true":
                raise RuntimeError("contenteditable은 현재 MVP에서 지원하지 않습니다.")
            raise RuntimeError("현재 MVP는 textarea와 input 요소만 지원합니다.")
        if tag == "input" and info["type"] not in {
            "text",
            "search",
            "email",
            "url",
            "tel",
            "password",
            "number",
        }:
            raise RuntimeError(f"fill할 수 없는 input type입니다: {info['type']}")
        if info["disabled"] or info["readOnly"]:
            raise RuntimeError("Text 영역이 disabled 또는 readonly 상태입니다.")
        if not await locator.is_visible():
            raise RuntimeError("Text 영역이 현재 화면에 보이지 않습니다.")
        if not await locator.is_editable():
            raise RuntimeError("Text 영역을 편집할 수 없습니다.")
        return info

    async def _wait_until_resumed(self, run_id: int, operation: str) -> bool:
        while self._pause_event.is_set():
            if self._stop_event.is_set():
                self.operation_cancelled.emit(run_id, operation)
                return False
            await asyncio.sleep(0.1)
        if self._stop_event.is_set():
            self.operation_cancelled.emit(run_id, operation)
            return False
        return True

    async def _dispose_watcher(self, selector: str) -> None:
        try:
            page = self._require_page()
            locator = page.locator(selector)
            if await locator.count() == 1:
                await locator.evaluate(_WATCHER_DISPOSE_SCRIPT)
        except Exception:
            logger.debug("Could not dispose clear watcher", exc_info=True)

    def _emit_failure(self, operation: str, run_id: int, exc: Exception) -> None:
        detail = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
        logger.error("Browser operation failed: %s", operation, exc_info=exc)
        self.operation_failed.emit(operation, run_id, str(exc), detail)
