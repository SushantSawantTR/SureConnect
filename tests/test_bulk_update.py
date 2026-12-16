"""v2.15 Bulk updates: preview first, run only a previewed plan once, members kept on owner change, undo."""
import json
import sys

import httpx
from openpyxl import Workbook

import bulk_update

STATUSES = [{"Id": 0, "Name": "Completed"}, {"Id": 2, "Name": "In Verification"},
            {"Id": 101, "Name": "Ready for Review"}, {"Id": 102, "Name": "Final"}]
OFFICES = [{"Id": 11, "Name": "Irvine"}, {"Id": 12, "Name": "Mumbai"}]


def details_for(bid, **extra):
    base = {"BinderID": bid, "ClientID": f"C{bid}", "TaxYear": 2025, "BinderType": "1040", "Status": "",
            "Owner": "Old, Owner", "OwnerEmail": "old@firm.test", "OfficeLocation": "Irvine",
            "AssignedMembersList": ["ann@firm.test", "bob@firm.test"], "CustomField": "P-1"}
    base.update(extra)
    return base


class Fake:
    """Mutable SurePrep state for one test."""

    def __init__(self, fake_api):
        self.details = {701: details_for(701), 702: details_for(702), 703: details_for(703)}
        self.status = {701: (0, ""), 702: (2, "In Verification"), 703: (101, "Ready for Review")}
        self.drop_member_on_owner_change = False
        api = fake_api
        api.routes["/V7/Lookup/BinderStatusList"] = lambda r: httpx.Response(200, json=STATUSES)
        api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(200, json=OFFICES)
        api.routes["/V7/Binder/GetStatus"] = self.get_status
        for bid in (701, 702, 703, 799):
            api.routes[f"/V7/BinderInfo/GetBinderDetails/{bid}"] = (lambda r, bid=bid: httpx.Response(200, json=self.details.get(bid, {})))
        api.routes["/V7/Binder/ChangeBinderStatus"] = self.change_status
        api.routes["/V7/Binder/UpdateOwnerMember"] = self.owner
        api.routes["/V7/Binder/UpdateProjectID"] = self.project

    def get_status(self, r):
        bid = json.loads(r.content)["Binder_Id"]
        sid, name = self.status.get(bid, (0, ""))
        return httpx.Response(200, json={"Id": sid, "Name": name})

    def change_status(self, r):
        b = json.loads(r.content)
        self.status[b["Binder_Id"]] = (b["Status_Id"], {101: "Ready for Review", 102: "Final"}[b["Status_Id"]])
        return httpx.Response(200)

    def owner(self, r):
        b = json.loads(r.content)
        d = self.details[b["Binder_Id"]]
        out = []
        if b.get("OwnerEmail"):
            old = d["OwnerEmail"]
            d["OwnerEmail"] = b["OwnerEmail"]
            members = list(b.get("AssignMember") or []) + [old]  # SurePrep adds the old owner and REPLACES the list
            if self.drop_member_on_owner_change:
                members = members[1:]
            d["AssignedMembersList"] = members
            out.append({"ErrorCode": "", "ErrorDesc": "", "FieldName": b["OwnerEmail"], "Message": "Success"})
        if b.get("LocationID"):
            d["OfficeLocation"] = {11: "Irvine", 12: "Mumbai"}[b["LocationID"]]
            out.append({"ErrorCode": "", "ErrorDesc": "", "FieldName": str(b["LocationID"]), "Message": "Success"})
        return httpx.Response(200, json=out)

    def project(self, r):
        b = json.loads(r.content)
        self.details[b["BinderID"]]["CustomField"] = b["ProjectID"]
        return httpx.Response(200)


def load_srv(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    srv.settings.briefing_pause_seconds = 0
    return srv


async def test_preview_checks_rules_and_changes_nothing(tmp_path, monkeypatch, fake_api):
    Fake(fake_api)
    srv = load_srv(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        reply = (await srv.call_tool("bulk_update_binders", {"changes": [
            {"Binder_Id": 701, "action": "status", "value": "ready for review"},
            {"Binder_Id": 702, "action": "status", "value": "Final"},
            {"Binder_Id": 703, "action": "status", "value": "In Verification"},
            {"Binder_Id": 701, "action": "owner", "value": "new@firm.test"},
            {"Binder_Id": 701, "action": "project_id", "value": "P-2"},
            {"Binder_Id": 701, "action": "status", "value": "Final"},
            {"Binder_Id": 799, "action": "office", "value": "Mumbai"},
            {"Binder_Id": "x", "action": "status", "value": "Final"}]}))[0].text
        assert "Bulk update preview" in reply and "nothing was changed yet" in reply
        assert "✅ 701 · status: Completed by SurePrep - no firm status set yet → Ready for Review" in reply
        assert "print / delivery workflow" in reply and "cannot be set back to 'no firm status'" in reply
        assert "⛔ 702 · status" in reply and "only after its verification" in reply
        assert "⛔ 703 · status" in reply and "not one of this domain's statuses" in reply  # 2 is SurePrep's own, not settable
        assert "⛔ 701 · owner" in reply and "login email is needed" in reply  # never guessed
        assert "✅ 701 · project ID (custom field): P-1 → P-2" in reply
        assert "same kind of change twice" in reply and "no such binder" in reply and "'x' is not a binder ID" in reply
        for path in ("/ChangeBinderStatus", "/UpdateOwnerMember", "/UpdateProjectID"):
            assert not fake_api.calls(path)
    finally:
        sys.modules.pop("mcp_server", None)


async def test_run_only_a_previewed_plan_once_keeps_members_and_journals(tmp_path, monkeypatch, fake_api):
    fake = Fake(fake_api)
    srv = load_srv(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        preview = (await srv.call_tool("bulk_update_binders", {"login_email": "me@firm.test", "changes": [
            {"Binder_Id": 701, "action": "status", "value": "Ready for Review"},
            {"Binder_Id": 701, "action": "owner", "value": "ann@firm.test"},
            {"Binder_Id": 703, "action": "office", "value": "mumbai"},
            {"Binder_Id": 703, "action": "project_id", "value": "P-9"}]}))[0].text
        plan_id = list(bulk_update.PLANS)[-1]
        assert f"run_plan_id={plan_id}" in preview and "old owner old@firm.test stays on the binder" in preview
        assert "new owner is removed from the member list" in preview
        assert "No such preview" in (await srv.call_tool("bulk_update_binders", {"run_plan_id": "nope"}))[0].text
        result = (await srv.call_tool("bulk_update_binders", {"run_plan_id": plan_id}))[0].text
        assert "4 done, 0 failed" in result and f'undo bulk update {plan_id}' in result
        body = fake_api.body(fake_api.calls("/UpdateOwnerMember")[0])
        assert body == {"Binder_Id": 701, "LoginUserEmail": "me@firm.test", "LocationID": 0, "OwnerEmail": "ann@firm.test",
                        "AssignMember": ["bob@firm.test"]}  # current members kept, new owner left out
        assert fake.details[701]["AssignedMembersList"] == ["bob@firm.test", "old@firm.test"]
        assert fake_api.body(fake_api.calls("/UpdateOwnerMember")[1]) == {"Binder_Id": 703, "LoginUserEmail": "me@firm.test",
                                                                         "LocationID": 12}
        assert fake_api.body(fake_api.calls("/UpdateProjectID")[0]) == {"BinderID": 703, "ProjectID": "P-9", "ClientId": "C703",
                                                                       "BinderType": "1040", "TaxYear": 2025}
        again = (await srv.call_tool("bulk_update_binders", {"run_plan_id": plan_id}))[0].text
        assert "already run" in again and len(fake_api.calls("/ChangeBinderStatus")) == 1
        journal = [json.loads(x) for x in (srv.settings.data_dir / "bulk_updates.jsonl").read_text().splitlines()]
        assert [(j["binder_id"], j["action"], j["ok"]) for j in journal] == [
            (701, "status", True), (701, "owner", True), (703, "office", True), (703, "project_id", True)]
    finally:
        sys.modules.pop("mcp_server", None)


async def test_dropped_member_is_reported(tmp_path, fake_api, make_client):
    fake = Fake(fake_api)
    fake.drop_member_on_owner_change = True
    client = make_client()
    plan = await bulk_update.build_plan(client, [bulk_update.Change(1, 701, "owner", "new@firm.test")], "stage", "",
                                        "me@firm.test", pause=0)
    results = await bulk_update.run_plan(client, plan, "me@firm.test", tmp_path / "journal.jsonl", pause=0)
    assert results[0].ok and any("removed these members: ann@firm.test" in n for n in results[0].notes)


async def test_prod_needs_confirmation_and_preview_scope(tmp_path, monkeypatch, fake_api):
    Fake(fake_api)
    srv = load_srv(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Prod"})
        srv.settings.briefing_pause_seconds = 0
        preview = (await srv.call_tool("bulk_update_binders", {"changes": [
            {"Binder_Id": 703, "action": "project_id", "value": "P-5"}]}))[0].text
        plan_id = list(bulk_update.PLANS)[-1]
        assert "confirm_production=true" in preview
        refused = (await srv.call_tool("bulk_update_binders", {"run_plan_id": plan_id}))[0].text
        assert "REAL" in refused and not fake_api.calls("/UpdateProjectID")
        await srv.call_tool("select_environment", {"environment": "Stage"})
        other = (await srv.call_tool("bulk_update_binders", {"run_plan_id": plan_id}))[0].text
        assert "another environment" in other and not fake_api.calls("/UpdateProjectID")
    finally:
        sys.modules.pop("mcp_server", None)


async def test_undo_previews_old_values_where_surprep_allows(tmp_path, monkeypatch, fake_api):
    fake = Fake(fake_api)
    fake.status[703] = (101, "Ready for Review")
    srv = load_srv(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        await srv.call_tool("bulk_update_binders", {"login_email": "me@firm.test", "changes": [
            {"Binder_Id": 701, "action": "status", "value": "Final"},
            {"Binder_Id": 703, "action": "status", "value": "Final"},
            {"Binder_Id": 703, "action": "owner", "value": "new@firm.test"}]})
        plan_id = list(bulk_update.PLANS)[-1]
        await srv.call_tool("bulk_update_binders", {"run_plan_id": plan_id})
        undo = (await srv.call_tool("bulk_update_binders", {"undo_plan_id": plan_id, "login_email": "me@firm.test"}))[0].text
        assert "Undo preview" in undo
        assert "701: the status cannot be set back" in undo  # it was 'no firm status' (0)
        assert "✅ 703 · status: Final → Ready for Review" in undo and "✅ 703 · owner: new@firm.test → old@firm.test" in undo
        assert len(fake_api.calls("/ChangeBinderStatus")) == 2  # undo only previews
    finally:
        sys.modules.pop("mcp_server", None)


async def test_excel_input(tmp_path, monkeypatch, fake_api):
    Fake(fake_api)
    wb = Workbook()
    wb.active.append(["Binder ID", "Action", "New Value"])
    wb.active.append([703, "Project ID", "P-77"])
    wb.active.append([None, None, None])
    wb.active.append([701, "status", "Final"])
    path = tmp_path / "changes.xlsx"
    wb.save(path)
    srv = load_srv(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        reply = (await srv.call_tool("bulk_update_binders", {"excel_file": str(path)}))[0].text
        assert "2 change(s) ready" in reply and "P-1 → P-77" in reply
        assert "not an Excel file" in (await srv.call_tool("bulk_update_binders", {"excel_file": str(tmp_path / "x.csv")}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)


async def test_status_list_problems_are_told_apart(fake_api, make_client):
    Fake(fake_api)
    client = make_client()
    fake_api.routes["/V7/Lookup/BinderStatusList"] = lambda r: httpx.Response(200, json=STATUSES[:2])  # SurePrep's own only
    plan = await bulk_update.build_plan(client, [bulk_update.Change(1, 701, "status", "Final")], "stage", "", None, pause=0)
    assert "no statuses of its own" in plan.rows[0].problem
    fake_api.routes["/V7/Lookup/BinderStatusList"] = lambda r: httpx.Response(500, json={"Message": "boom"})
    plan = await bulk_update.build_plan(client, [bulk_update.Change(1, 701, "status", "Final")], "stage", "", None, pause=0)
    assert "could not read your domain's status list" in plan.rows[0].problem
    changes, _ = bulk_update.parse_changes([{"Binder_Id": 1, "action": "custom field", "value": "X"}])
    assert changes[0].action == "project_id"
