
import httpx

from sureprep_client import parse_error



async def test_get_token_uses_client_credentials(make_client, fake_api):
    client = make_client()
    result = await client.authenticate()
    assert result.success
    call = fake_api.calls("/Authenticate/GetToken")[0]
    assert str(call.url) == "https://apistage.sureprep.com/V7/Authenticate/GetToken"
    assert fake_api.body(call) == {"ClientID": "id-1", "ClientSecret": "secret-1"}
    assert client.is_authenticated
    assert result.data["token_expires_utc"].startswith("2099-01-01")


async def test_missing_credentials_gives_setup_instructions(make_client):
    result = await make_client(creds=None).authenticate()
    assert not result.success
    assert "store_credentials.py" in result.message


async def test_get_token_401(make_client, fake_api):
    fake_api.routes["/V7/Authenticate/GetToken"] = lambda r: httpx.Response(401, json={"Message": "Unauthorized"})
    result = await make_client().authenticate()
    assert not result.success
    assert result.http_status == 401
    assert "Unauthorized" in result.message


async def test_create_binder_sends_bearer_and_json(make_client, fake_api):
    client = make_client()
    result = await client.create_binder({"Locator_No": "APIVKK21", "Service_Type_Id": 3, "AssignMember": ["a@b.com"]})
    assert result.success and result.data == 41900001
    call = fake_api.calls("/Binder/CreateBinder")[0]
    assert call.headers["Authorization"] == "Bearer tok-123"
    assert call.headers["Content-Type"] == "application/json"
    assert fake_api.body(call) == {"Locator_No": "APIVKK21", "Service_Type_Id": 3, "AssignMember": ["a@b.com"]}


async def test_create_binder_400_reports_api_text(make_client, fake_api):
    fake_api.routes["/V7/Binder/CreateBinder"] = lambda r: httpx.Response(
        400, json={"BinderID": 0, "ErrorCode": "1000", "ErrorDesc": "The field Client Password must be a maximum length of 9."})
    result = await make_client().create_binder({"Locator_No": "X"})
    assert not result.success
    assert result.error_code == "1000"
    assert "maximum length of 9" in result.message  # the real reason, not "Invalid credentials"


async def test_create_binder_200_with_error_body_is_failure(make_client, fake_api):
    fake_api.routes["/V7/Binder/CreateBinder"] = lambda r: httpx.Response(200, json={"BinderID": 0, "ErrorCode": "1048", "ErrorDesc": "Template ID not found."})
    result = await make_client().create_binder({"Locator_No": "X"})
    assert not result.success and result.error_code == "1048"
    assert "Template ID" in result.message


async def test_upload_query_params_and_file(make_client, fake_api, tmp_path):
    doc = tmp_path / "APIVKK21_W2.pdf"
    doc.write_bytes(b"%PDF-1.4 test")
    result = await make_client().upload_document(41900001, doc, options={"documentType": 5})
    assert result.success
    call = fake_api.calls("/Binder/UploadBinderDocuments")[0]
    params = dict(call.url.params)
    assert params == {"binder_id": "41900001", "isK1Document": "0", "isBookmarkOnly": "0", "isOCR": "1", "documentType": "5"}
    assert call.headers["Content-Type"].startswith("multipart/form-data")
    assert b'name="file"; filename="APIVKK21_W2.pdf"' in call.content
    assert b"application/pdf" in call.content


async def test_submit_body_and_additive(make_client, fake_api):
    result = await make_client().submit_binder(41900001, is_processed_by_additive=1, additive_job_id="job-9")
    assert result.success
    call = fake_api.calls("/Binder/SubmitBinder")[0]
    assert fake_api.body(call) == {"Binder_Id": 41900001, "IsProcessedByAdditive": 1, "IsInHouseProcess": 0}
    assert call.headers["x-additive-jobid"] == "job-9"


async def test_submit_xml_error_is_parsed(make_client, fake_api):
    xml = ("<?xml version=\"1.0\"?><SurePrep.API.ErrorLogger.SPError><BinderID>0</BinderID>"
           "<ErrorCode>1059</ErrorCode><ErrorDesc>Default Account number not defined</ErrorDesc></SurePrep.API.ErrorLogger.SPError>")
    fake_api.routes["/V7/Binder/SubmitBinder"] = lambda r: httpx.Response(400, text=xml, headers={"Content-Type": "application/xml"})
    result = await make_client().submit_binder(1)
    assert not result.success and result.error_code == "1059"
    assert "Default Account number" in result.message and "FileRoom" in result.message


async def test_retries_on_503(make_client, fake_api):
    responses = iter([httpx.Response(503), httpx.Response(503), httpx.Response(200, json=41901234)])
    fake_api.routes["/V7/Binder/CreateBinder"] = lambda r: next(responses)
    result = await make_client().create_binder({"Locator_No": "X"})
    assert result.success and result.data == 41901234
    assert len(fake_api.calls("/Binder/CreateBinder")) == 3


async def test_reauthenticates_once_on_401(make_client, fake_api):
    responses = iter([httpx.Response(401, json={"Message": "Unauthorized"}), httpx.Response(200, json=41905555)])
    fake_api.routes["/V7/Binder/CreateBinder"] = lambda r: next(responses)
    result = await make_client().create_binder({"Locator_No": "X"})
    assert result.success
    assert len(fake_api.calls("/Authenticate/GetToken")) == 2


def test_parse_error_plain_text():
    response = httpx.Response(401, text="token not present in request")
    assert parse_error(response) == (None, "token not present in request")
