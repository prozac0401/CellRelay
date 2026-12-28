"""Add one AWS Skill Builder learner and verify the resulting user detail page."""

from __future__ import annotations

import asyncio
import re
import time
from collections.abc import Awaitable, Callable
from urllib.parse import parse_qs, urlsplit

from playwright.async_api import Error as PlaywrightError
from playwright.async_api import Page

from app.browser.aws_labels import names
from app.browser.aws_skill_builder import AwsAssignmentCancelled, AwsAssignmentError

_ADD_PATH = "/admin/organization/user/add"
_DETAIL_PATH = "/admin/organization/user"
_EMAIL = names(r"Email address", r"이메일\s*주소")
_NAME = names(r"Full name", "성명", "전체 이름", "이름")
_ROLE = names("Role Choose a role", r"역할\s*역할 선택", "역할 선택")
_LEARNER = names("Learner", "학습자")
_LEARNER_BUTTON = names("Role Learner", r"역할\s*학습자")
_TEAM = names(r"Team Choose team\(s\)", r"팀\s*팀 선택", "팀 선택")
_REMOVE = re.compile(r"^(?:Remove |제거 |삭제 )| (?:제거|삭제)$", re.IGNORECASE)
_SUBSCRIBE = names("Assign subscription", r"구독\s*할당")
_ADD = names("Add", "추가")
_ROLES = names("Roles & permissions", "Roles and permissions", "역할 및 권한")
_SUBSCRIPTIONS = names("Skill Builder Team Subscriptions", "Skill Builder 팀 구독")
_ROLE_HEADER = names("Role", "역할")
_TEAM_HEADER = names("Team", "팀")
_STATUS_HEADER = names("Status", "상태")
_ACTIVE = names("Active", "활성", "활성 상태")
_AWS_ERROR = re.compile(r"^(?:Error\b|오류)", re.IGNORECASE)
_FORM_TIMEOUT = 20.0
_TEAM_TIMEOUT = 15.0
_DETAIL_TIMEOUT = 45.0
_REFRESH_AFTER = 5.0
_ACTION_MS = 5_000


def _destination(url: str) -> tuple[str, str, str] | None:
    """Identify only AWS forms and individual detail pages with one organization."""
    try:
        parsed = urlsplit(url)
    except ValueError:
        return None
    if parsed.scheme != "https" or parsed.netloc.lower() != "skillbuilder.aws":
        return None
    path = parsed.path.removesuffix("/")
    query = parse_qs(parsed.query, keep_blank_values=True)
    required = {"orgId"} if path == _ADD_PATH else {"orgId", "userId"}
    if path not in {_ADD_PATH, _DETAIL_PATH} or set(query) != required:
        return None
    for values in query.values():
        if len(values) != 1 or not re.fullmatch(r"[\w-]+", values[0]):
            return None
    return path, query["orgId"][0], query.get("userId", [""])[0]


class AwsAddUser:
    """One submission per row. An unverified result must never cause a retry."""

    def __init__(
        self,
        page: Page,
        *,
        checkpoint: Callable[[], Awaitable[bool]],
        stage: Callable[[str, str], Awaitable[None]],
    ) -> None:
        self._page = page
        self._checkpoint = checkpoint
        self._stage = stage
        self._paused_seconds = 0.0
        self._email = page.get_by_role("textbox", name=_EMAIL)
        self._name = page.get_by_role("textbox", name=_NAME)
        self._role = page.get_by_role("button", name=_ROLE)
        self._team = page.get_by_role("button", name=_TEAM)
        self._remove = page.get_by_role("button", name=_REMOVE)
        self._subscribe = page.get_by_role("checkbox", name=_SUBSCRIBE)
        self._add_button = page.get_by_role("button", name=_ADD)

    @staticmethod
    def is_add_page(url: str) -> bool:
        target = _destination(url)
        return target is not None and target[0] == _ADD_PATH

    @staticmethod
    def is_detail_page(url: str) -> bool:
        target = _destination(url)
        return target is not None and target[0] == _DETAIL_PATH

    @staticmethod
    def is_same_organization(expected_url: str, actual_url: str) -> bool:
        expected, actual = _destination(expected_url), _destination(actual_url)
        return expected is not None and actual is not None and expected[1] == actual[1]

    def _now(self) -> float:
        return time.monotonic() - self._paused_seconds

    async def _guard(self, expected_url: str, *, form: bool = True) -> bool:
        started = time.monotonic()
        paused = await self._checkpoint()
        if paused:
            self._paused_seconds += time.monotonic() - started
        actual = self._page.url
        if (
            self._page.is_closed()
            or not self.is_add_page(expected_url)
            or not self.is_same_organization(expected_url, actual)
            or (form and not self.is_add_page(actual))
        ):
            raise AwsAssignmentError(
                "사용자 추가 페이지 또는 대상 AWS 조직이 변경되었습니다."
            )
        return paused

    async def verify(self) -> str:
        """Read-only check. Do not replace another user's partially filled form."""
        url = self._page.url
        try:
            await self._wait_for_blank_form(url)
        except PlaywrightError:
            raise AwsAssignmentError("사용자 추가 양식을 확인할 수 없습니다.") from None
        return url

    async def _wait_for_blank_form(self, url: str) -> None:
        deadline = self._now() + _FORM_TIMEOUT
        while self._now() < deadline:
            await self._guard(url)
            for item in (
                self._email,
                self._name,
                self._role,
                self._team,
                self._subscribe,
                self._add_button,
            ):
                if not await item.is_visible():
                    break
            else:
                if (
                    await self._email.input_value(timeout=_ACTION_MS)
                    or await self._name.input_value(timeout=_ACTION_MS)
                    or await self._remove.count()
                ):
                    raise AwsAssignmentError(
                        "기존 입력이 있습니다. 빈 사용자 추가 양식을 다시 여세요."
                    )
                await self._guard(url)
                return
            await asyncio.sleep(0.15)
        raise AwsAssignmentError("빈 개별 사용자 추가 양식이 준비되지 않았습니다.")

    async def add(self, expected_url: str, email: str, name: str, team: str) -> None:
        """Fill a fresh form and wait for verifiable membership and subscription."""
        if (
            not re.fullmatch(r"[^\s@]+@samsung\.com", email)
            or not name.strip()
            or not team.strip()
        ):
            raise AwsAssignmentError("이메일, 이름, 팀 입력값을 확인하세요.")
        try:
            await self._stage("ADD_USER_FORM", "사용자 추가 양식을 확인하고 있습니다.")
            await self._guard(expected_url, form=False)
            if self.is_detail_page(self._page.url):
                await self._page.goto(
                    expected_url, wait_until="domcontentloaded", timeout=20_000
                )
            await self._wait_for_blank_form(expected_url)
            await self._stage(
                "ADD_USER_FILLING", "사용자 정보와 학습자 역할을 입력하고 있습니다."
            )
            await self._fill(expected_url, email, name, team)
            await self._guard(expected_url)
            await self._stage("ADD_USER_SUBMITTING", "사용자 추가를 요청하고 있습니다.")
            while True:
                await self._validate_selections(email, name, team)
                # If paused at the last checkpoint, don't trust stale selections.
                if not await self._guard(expected_url):
                    break
        except PlaywrightError:
            # Playwright exceptions can include input values, DOM text and URLs.
            raise AwsAssignmentError(
                "사용자 추가 양식 입력 또는 선택을 확인하지 못했습니다."
            ) from None

        try:
            await self._add_button.click(timeout=_ACTION_MS)
            await self._stage(
                "ADD_USER_VERIFYING",
                "사용자 상세 화면에서 팀 역할과 활성 구독을 확인하고 있습니다.",
            )
            await self._verify_result(expected_url, email, team)
        except AwsAssignmentCancelled:
            raise
        except (PlaywrightError, AwsAssignmentError) as exc:
            reason = (
                str(exc)
                if isinstance(exc, AwsAssignmentError)
                else "화면 응답을 확인하지 못했습니다."
            )
            raise AwsAssignmentError(
                f"사용자 추가 결과 미확인: {reason} 다시 시도하기 전에 AWS에서 확인하세요."
            ) from None

    async def _fill(self, url: str, email: str, name: str, team: str) -> None:
        await self._guard(url)
        await self._email.fill(email, timeout=_ACTION_MS)
        await self._guard(url)
        await self._name.fill(name, timeout=_ACTION_MS)
        await self._guard(url)
        await self._role.click(timeout=_ACTION_MS)
        await self._guard(url)
        await self._page.get_by_role("option", name=_LEARNER).click(timeout=_ACTION_MS)
        await self._guard(url)
        await self._team.click(timeout=_ACTION_MS)
        await self._choose_team(url, team)
        await self._guard(url)
        if (
            await self._team.get_attribute("aria-expanded", timeout=_ACTION_MS)
            == "true"
        ):
            await self._team.press("Escape", timeout=_ACTION_MS)
        await self._guard(url)
        await self._subscribe.check(timeout=_ACTION_MS)

    async def _choose_team(self, url: str, team: str) -> None:
        choices = self._page.get_by_role("listbox").get_by_role(
            "option", name=team, exact=True
        )
        deadline = self._now() + _TEAM_TIMEOUT
        while self._now() < deadline:
            await self._guard(url)
            count = await choices.count()
            if count > 1:
                raise AwsAssignmentError(
                    "같은 이름의 팀이 여러 개입니다. Team 값을 확인하세요."
                )
            if count == 1 and await choices.is_visible():
                # ARIA normalizes whitespace. Require a literal text match too.
                if (await choices.inner_text(timeout=_ACTION_MS)).strip() != team:
                    raise AwsAssignmentError(
                        "AWS 팀 이름과 Excel의 팀 이름이 일치하지 않습니다."
                    )
                await choices.click(timeout=_ACTION_MS)
                return
            await asyncio.sleep(0.15)
        raise AwsAssignmentError("정확히 일치하는 팀이 없습니다. Team 값을 확인하세요.")

    async def _validate_selections(self, email: str, name: str, team: str) -> None:
        selected = self._page.get_by_role("group", name=team, exact=True)
        if (
            await self._email.input_value(timeout=_ACTION_MS) != email
            or await self._name.input_value(timeout=_ACTION_MS) != name
            or not await self._page.get_by_role(
                "button", name=_LEARNER_BUTTON
            ).is_visible()
            or await self._remove.count() != 1
            or not await selected.get_by_role("button", name=_REMOVE).is_visible()
            or not await self._subscribe.is_checked(timeout=_ACTION_MS)
            or not await self._add_button.is_enabled(timeout=_ACTION_MS)
        ):
            raise AwsAssignmentError(
                "이메일, 이름, 학습자 역할, 팀 한 개와 구독 체크를 확인하지 못했습니다."
            )

    async def _verify_result(self, url: str, email: str, team: str) -> None:
        deadline = self._now() + _DETAIL_TIMEOUT
        detail = None
        refreshes = 0
        while self._now() < deadline:
            await self._guard(url, form=False)
            current = _destination(self._page.url)
            if detail and current != detail:
                raise AwsAssignmentError("확인 중인 사용자가 변경되었습니다.")
            if await self._page.get_by_role("group", name=_AWS_ERROR).count():
                raise AwsAssignmentError("AWS에 오류 알림이 표시되었습니다.")
            if current and current[0] == _DETAIL_PATH:
                if not detail:
                    detail = current
                    refresh_at = self._now() + _REFRESH_AFTER
                if await self._matches_user(email):
                    if await self._matches_access(team):
                        if (
                            not await self._matches_user(email)
                            or _destination(self._page.url) != detail
                        ):
                            raise AwsAssignmentError(
                                "확인 중인 사용자가 변경되었습니다."
                            )
                        return
                    if refreshes < 2 and self._now() >= refresh_at:
                        # First load can show an empty subscription table. Only
                        # fetch the same detail via GET, never reload a POST.
                        await self._guard(url, form=False)
                        if _destination(self._page.url) != detail:
                            raise AwsAssignmentError(
                                "확인 중인 사용자가 변경되었습니다."
                            )
                        await self._page.goto(
                            self._page.url,
                            wait_until="domcontentloaded",
                            timeout=15_000,
                        )
                        refreshes += 1
                        refresh_at = self._now() + _REFRESH_AFTER
            await asyncio.sleep(0.2)
        raise AwsAssignmentError(
            "사용자 이메일, 팀별 학습자 역할 또는 활성 구독을 확인하지 못했습니다."
        )

    async def _matches_user(self, email: str) -> bool:
        # AWS renders nested definition lists. An email elsewhere (e.g. in a
        # contact field) must never confirm the identity of this user.
        values = await (
            self._page.locator("dt")
            .filter(has_text=_EMAIL)
            .locator("xpath=following-sibling::*[1][self::dd]")
            .all_inner_texts()
        )
        if not values or not values[0].strip():
            return False
        if len(values) != 1 or values[0].strip().casefold() != email.casefold():
            raise AwsAssignmentError("사용자 상세 화면의 이메일이 일치하지 않습니다.")
        return True

    async def _matches_access(self, team: str) -> bool:
        for label, column, value in (
            (_ROLES, _ROLE_HEADER, _LEARNER),
            (_SUBSCRIPTIONS, _STATUS_HEADER, _ACTIVE),
        ):
            table = self._page.get_by_role("table", name=label)
            if await table.count() != 1:
                return False
            # Match by column, not by row substring. An organization, an
            # unrelated date or a different team's role could have the same name.
            headers = await table.get_by_role("columnheader").all_inner_texts()
            team_cols = [
                i
                for i, text in enumerate(headers)
                if _TEAM_HEADER.fullmatch(text.strip())
            ]
            value_cols = [
                i for i, text in enumerate(headers) if column.fullmatch(text.strip())
            ]
            if len(team_cols) != 1 or len(value_cols) != 1:
                return False
            matches = 0
            for row in await table.get_by_role("row").all():
                cells = await row.get_by_role("cell").all_inner_texts()
                if (
                    len(cells) == len(headers)
                    and cells[team_cols[0]].strip() == team
                    and value.fullmatch(cells[value_cols[0]].strip())
                ):
                    matches += 1
            if matches != 1:
                return False
        return True
