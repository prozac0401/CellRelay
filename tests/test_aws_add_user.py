"""Test the add-user workflow on intercepted documents only, without AWS access."""

import asyncio
import json
from html import escape
from types import SimpleNamespace

import pytest
from playwright.async_api import async_playwright

from app.browser import aws_add_user
from app.browser.aws_add_user import AwsAddUser
from app.browser.aws_skill_builder import AwsAssignmentCancelled, AwsAssignmentError

BASE = "https://skillbuilder.aws/admin/organization/user"
FORM = BASE + "/add?orgId=test-org"
DETAIL = BASE + "?orgId=test-org&userId=test-record"


def test_only_explicit_aws_org_form_and_detail_urls():
    assert AwsAddUser.is_add_page(FORM)
    assert AwsAddUser.is_detail_page(DETAIL)
    assert AwsAddUser.is_same_organization(FORM, DETAIL)
    assert not AwsAddUser.is_add_page(DETAIL)
    assert not AwsAddUser.is_detail_page(FORM)
    assert not AwsAddUser.is_same_organization(
        FORM, DETAIL.replace("test-org", "other")
    )
    for url in (
        FORM.replace("https", "http"),
        FORM.replace(".aws", ".aws.invalid"),
        FORM.replace(".aws", ".aws:1234"),
        FORM.replace("https://", "https://example@"),
        FORM.split("?")[0],
        FORM.replace("test-org", ""),
        FORM + "&orgId=",
        FORM + "&orgId=test-org",
        FORM + "&userId=record",
        BASE + "?orgId=test-org",
        DETAIL + "&userId=record",
    ):
        assert not AwsAddUser.is_add_page(url)
        assert not AwsAddUser.is_detail_page(url)


def form_html(user):
    team = escape(user.team)
    return f"""<!doctype html><meta charset="utf-8">
    <h1>Add individual user</h1>
    <input aria-label="Email address" id="email">
    <input aria-label="Full name" id="fullName">
    <button id="roles" onclick="choices.hidden=false">Role Choose a role</button>
    <div id="choices" role="listbox" hidden>
      <div role="option">Learning Admin</div>
      <div role="option" onclick="roles.textContent='Role Learner';choices.hidden=true">Learner</div>
    </div>
    <button id="teams" aria-expanded="false"
      onclick="list.hidden=false;this.setAttribute('aria-expanded','true')"
      onkeydown="if(event.key==='Escape'){{list.hidden=true;this.setAttribute('aria-expanded','false')}}">Team Choose team(s)</button>
    <div id="list" role="listbox" hidden>
      <div role="option">{team} (archived)</div>
      <div role="option" id="option" onclick="selectedTeam.hidden=false">{team}</div>
    </div>
    <div id="selectedTeam" role="group" aria-label="{team}" hidden>
      {team}<button aria-label="Remove {team}">×</button>
    </div>
    <input type="checkbox" aria-label="Assign subscription" id="sub">
    <button id="submit">Add</button>
    <script>
      submit.onclick = () => {{
        console.log(JSON.stringify([email.value,fullName.value,roles.textContent,
          selectedTeam.hidden?null:selectedTeam.getAttribute('aria-label'),sub.checked]));
        location.href = "{DETAIL}";
      }};
    </script>"""


def detail_html(user, *, subscribed=True):
    team = escape(user.team)
    subscription = (
        f"<td>Start</td><td>End</td><td>Active</td><td>{team}</td><td>Date</td><td></td>"
        if subscribed
        else "<td>No subscriptions to display</td>"
    )
    return f"""<!doctype html><meta charset="utf-8">
    <h2>General Information</h2>
    <dl><dd><dl><dt>Email address</dt><dd>{escape(user.email)}</dd></dl></dd></dl>
    <table aria-label="Roles &amp; permissions">
      <tr><th>Role</th><th>Organization</th><th>Team</th><th>Action</th></tr>
      <tr><td>Learning Admin Manager</td><td>Organization</td><td>-</td><td></td></tr>
      <tr><td>Learner</td><td>Organization</td><td>{team}</td><td></td></tr>
    </table>
    <table aria-label="Skill Builder Team Subscriptions">
      <tr><th>Start date</th><th>Expiration date</th><th>Status</th><th>Team</th><th>Assigned on</th><th>Action</th></tr>
      <tr><td>{team}</td><td>End</td><td>Active</td><td>-</td><td>Date</td><td></td></tr>
      <tr>{subscription}</tr>
    </table>"""


def run_intercepted(user, exercise):
    async def run():
        async with async_playwright() as p:
            browser = await p.chromium.launch(channel="msedge", headless=True)
            try:
                context = await browser.new_context(service_workers="block")
                state = SimpleNamespace(
                    form=form_html(user),
                    details=[],
                    submissions=[],
                    reads=0,
                    stages=[],
                    cancelled=False,
                )

                async def intercept(route):
                    if route.request.url == FORM:
                        html = state.form
                    elif route.request.url == DETAIL:
                        state.reads += 1
                        html = (
                            state.details.pop(0) if state.details else detail_html(user)
                        )
                    else:
                        await route.abort()
                        return
                    await route.fulfill(
                        content_type="text/html; charset=utf-8", body=html
                    )

                await context.route("**/*", intercept)
                page = await context.new_page()
                page.on(
                    "console",
                    lambda m: (
                        state.submissions.append(json.loads(m.text))
                        if m.type == "log"
                        else None
                    ),
                )
                await page.goto(FORM)

                async def checkpoint():
                    if state.cancelled:
                        raise AwsAssignmentCancelled("중지")
                    if getattr(state, "pause", False):
                        state.pause = False
                        await page.locator("#sub").uncheck()
                        return True
                    return False

                async def stage(code, message):
                    state.stages.append(code)
                    if getattr(state, "on_stage", None):
                        await state.on_stage(code)

                flow = AwsAddUser(page, checkpoint=checkpoint, stage=stage)
                await exercise(page, state, flow)
            finally:
                await browser.close()

    asyncio.run(run())


def test_same_account_three_submissions_and_delayed_subscription(
    sample_user, monkeypatch
):
    user = sample_user
    monkeypatch.setattr(aws_add_user, "_REFRESH_AFTER", 0.1)
    monkeypatch.setattr(aws_add_user, "_DETAIL_TIMEOUT", 5.0)

    async def exercise(page, state, flow):
        state.details = [detail_html(user, subscribed=False)]
        assert await flow.verify() == FORM
        assert (
            await page.get_by_role("textbox", name="Email address").input_value() == ""
        )
        assert not state.submissions
        for _ in range(3):
            await flow.add(FORM, user.email, user.name, user.team)
            assert page.url == DETAIL
        assert (
            state.submissions
            == [[user.email, user.name, "Role Learner", user.team, True]] * 3
        )
        assert state.reads == 4  # Three Add clicks, one read-only refresh.
        assert state.stages.count("ADD_USER_SUBMITTING") == 3
        assert state.stages.count("ADD_USER_VERIFYING") == 3

    run_intercepted(user, exercise)


def test_reject_stale_form_and_missing_or_duplicate_team(sample_user, monkeypatch):
    user = sample_user
    monkeypatch.setattr(aws_add_user, "_TEAM_TIMEOUT", 1.0)

    async def exercise(page, state, flow):
        await page.locator("#fullName").fill(user.name)
        with pytest.raises(AwsAssignmentError, match="빈 사용자"):
            await flow.verify()
        await page.goto(FORM)
        await page.locator("#option").evaluate("el => el.remove()")
        with pytest.raises(AwsAssignmentError, match="팀"):
            await flow.add(FORM, user.email, user.name, user.team)
        await page.goto(FORM)
        await page.locator("#option").evaluate("el => el.after(el.cloneNode(true))")
        with pytest.raises(AwsAssignmentError, match="팀"):
            await flow.add(FORM, user.email, user.name, user.team)
        assert not state.submissions
        assert "ADD_USER_SUBMITTING" not in state.stages

    run_intercepted(user, exercise)


def test_guard_at_submit_boundaries(sample_user):
    user = sample_user

    async def exercise(page, state, flow):
        for fault in ("changed_org", "unchecked", "extra_team", "pause", "cancel"):
            await page.goto(FORM)

            async def on_stage(code, fault=fault):
                if code != "ADD_USER_SUBMITTING":
                    return
                if fault == "changed_org":
                    await page.evaluate("history.replaceState(null,'','?orgId=other')")
                elif fault == "unchecked":
                    await page.locator("#sub").uncheck()
                elif fault == "extra_team":
                    await page.locator("#selectedTeam").evaluate(
                        "el => el.after(el.cloneNode(true))"
                    )
                elif fault == "pause":
                    state.pause = True
                else:
                    state.cancelled = True

            state.on_stage = on_stage
            with pytest.raises(
                AwsAssignmentCancelled if fault == "cancel" else AwsAssignmentError
            ):
                await flow.add(FORM, user.email, user.name, user.team)
            assert not state.submissions

    run_intercepted(user, exercise)


def test_korean_labels_and_active_subscription(sample_user):
    user = sample_user

    def translate(html):
        for english, korean in (
            ("Email address", "이메일 주소"),
            ("Full name", "성명"),
            ("Role Choose a role", "역할 역할 선택"),
            ("Role Learner", "역할 학습자"),
            ("Team Choose team(s)", "팀 팀 선택"),
            ("Remove ", "제거 "),
            ("Assign subscription", "구독 할당"),
            (">Add<", ">추가<"),
            ("Roles &amp; permissions", "역할 및 권한"),
            ("Skill Builder Team Subscriptions", "Skill Builder 팀 구독"),
            (">Role<", ">역할<"),
            (">Team<", ">팀<"),
            (">Status<", ">상태<"),
            (">Active<", ">활성<"),
            (">Learner<", ">학습자<"),
        ):
            html = html.replace(english, korean)
        return html

    async def exercise(page, state, flow):
        state.form = translate(state.form)
        state.details = [translate(detail_html(user))]
        await page.goto(FORM)
        assert await flow.verify() == FORM
        await flow.add(FORM, user.email, user.name, user.team)
        assert state.submissions == [
            [user.email, user.name, "역할 학습자", user.team, True]
        ]
        assert state.reads == 1

    run_intercepted(user, exercise)


def test_missing_active_team_subscription_does_not_repeat_add(sample_user, monkeypatch):
    user = sample_user
    monkeypatch.setattr(aws_add_user, "_REFRESH_AFTER", 0.01)
    monkeypatch.setattr(aws_add_user, "_DETAIL_TIMEOUT", 2.0)

    async def exercise(page, state, flow):
        state.details = [detail_html(user, subscribed=False)] * 4
        with pytest.raises(AwsAssignmentError, match="결과 미확인"):
            await flow.add(FORM, user.email, user.name, user.team)
        assert len(state.submissions) == 1
        assert state.reads == 3

    run_intercepted(user, exercise)


def test_unrelated_email_does_not_confirm_user(sample_user, monkeypatch):
    user = sample_user
    monkeypatch.setattr(aws_add_user, "_DETAIL_TIMEOUT", 1.0)
    monkeypatch.setattr(aws_add_user, "_REFRESH_AFTER", 0.01)

    async def exercise(page, state, flow):
        state.details = [
            detail_html(user).replace(
                "<dt>Email address</dt>",
                "<dt>Email address</dt><dd></dd><dt>Contact</dt>",
            )
        ]
        with pytest.raises(AwsAssignmentError, match="결과 미확인"):
            await flow.add(FORM, user.email, user.name, user.team)
        assert len(state.submissions) == 1
        assert state.reads == 1

    run_intercepted(user, exercise)
