from binder_fields import build_binder

V5_ROW = {
    "unique_Identifier": 1234561,
    "email": "test@example.com",
    "locator_No": "APIVKK21",
    "service_Type_ID": 3,
    "template_ID": 577872.0,
    "office_Location_ID": "2456",
    "first_Name": "Jane",
    "spouse_First_Name": "John",
    "phone": 7021120385,
    "accountNumber": 152586.0,
    "has_Leadsheet": 1.0,
    "homeState": "CA",
    "assignMember": "a@x.com; b@x.com",
    "locator_Pwd": "pass123",
    "client_ID": None,
}


def test_v5_columns_map_to_v7_keys_and_types():
    engagement, submit, errors, warnings = build_binder(V5_ROW)
    assert errors == []
    assert engagement["Unique_Identifier"] == "1234561"
    assert engagement["Template_Id"] == 577872 and engagement["Office_Location_Id"] == 2456
    assert engagement["SpouseFirstName"] == "John"
    assert engagement["AccountNumber"] == "152586"  # not "152586.0"
    assert engagement["Has_Leadsheet"] == 1
    assert engagement["AssignMember"] == ["a@x.com", "b@x.com"]
    assert "Client_Id" not in engagement  # blank cells are omitted
    assert submit == {}
    assert any("phone" in w for w in warnings)


def test_v7_names_and_new_fields_accepted():
    engagement, submit, errors, _ = build_binder({
        "Unique_Identifier": "U1", "Email": "a@b.co", "Locator_No": "L1", "Service_Type_Id": 3,
        "Template_Id": 1, "Office_Location_Id": 2, "BinderTypeId": 4, "ExpediteProcessing": "yes",
        "IsProcessedByAdditive": 1,
    })
    assert errors == []
    assert engagement["BinderTypeId"] == 4 and engagement["ExpediteProcessing"] is True
    assert submit == {"IsProcessedByAdditive": 1}


def test_validation_errors():
    _, _, errors, _ = build_binder({"email": "not-an-email", "locator_No": "L1", "service_Type_ID": "three",
                                    "locator_Pwd": "toolongpassword"})
    text = " | ".join(errors)
    assert "Unique_Identifier is required" in text
    assert "Template_Id is required" in text
    assert "Service_Type_Id must be a number" in text
    assert "Locator_Pwd must be at most 9 characters" in text
    assert "does not look like an email" in text


def test_7216_consent_comes_from_configuration(tmp_path, settings):
    from processor import BinderProcessor

    row = {"unique_Identifier": "U1", "email": "a@b.co", "locator_No": "L1", "service_Type_ID": 3,
           "template_ID": 1, "office_Location_ID": 2}
    (tmp_path / "L1_W2.pdf").write_bytes(b"%PDF")
    proc = BinderProcessor(None, settings)
    plan = proc.plan(dict(row), tmp_path)
    assert plan.errors == [] and plan.engagement["Is7216ConsentReceived"] == 1  # default, no Excel column needed

    conflicting = proc.plan(dict(row, is7216ConsentReceived=0), tmp_path)
    assert "conflicts with the configured value 1" in conflicting.errors[0]  # never silently attest

    settings.consent_7216_default = None  # SUREPREP_7216_CONSENT=excel
    assert "is7216ConsentReceived is required" in proc.plan(dict(row), tmp_path).errors[0]
    assert proc.plan(dict(row, is7216ConsentReceived=1), tmp_path).errors == []


def test_template_has_no_7216_column(tmp_path):
    import excel_io

    path = excel_io.write_template(tmp_path / "t.xlsx")
    headers, _ = excel_io.read_rows(path)
    assert "is7216ConsentReceived" not in headers and "Is7216ConsentReceived" not in headers
