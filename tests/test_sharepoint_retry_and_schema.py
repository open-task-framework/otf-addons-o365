import json
from pathlib import Path
from typing import Any, cast
from unittest.mock import MagicMock, patch

import pytest
import requests
from jsonschema import validate
from jsonschema.exceptions import ValidationError
from opentaskpy.exceptions import RemoteTransferError

from opentaskpy.addons.o365.remotehandlers.sharepoint import SharepointTransfer


@pytest.fixture
def sharepoint_transfer_obj() -> SharepointTransfer:
    """Build a SharepointTransfer object without running network-heavy __init__."""
    obj = SharepointTransfer.__new__(SharepointTransfer)
    obj.logger = MagicMock()
    return obj


def test_request_get_retries_on_read_timeout_and_logs(
    sharepoint_transfer_obj: SharepointTransfer,
) -> None:
    response = MagicMock()
    response.status_code = 200

    with patch(
        "opentaskpy.addons.o365.remotehandlers.sharepoint.requests.get",
        side_effect=[requests.exceptions.ReadTimeout("timeout"), response],
    ) as mock_get:
        result = sharepoint_transfer_obj._request(
            "GET", "https://example.com/resource", timeout=1
        )

    assert result is response
    assert mock_get.call_count == 2
    assert sharepoint_transfer_obj.logger.warning.called

    warning_call = sharepoint_transfer_obj.logger.warning.call_args
    assert warning_call.args[0].startswith("Retrying SharePoint request")
    assert warning_call.args[1] == "GET"
    assert warning_call.args[2] == "https://example.com/resource"


def test_request_post_dispatches_to_requests_post(
    sharepoint_transfer_obj: SharepointTransfer,
) -> None:
    response = MagicMock()
    response.status_code = 201

    with patch(
        "opentaskpy.addons.o365.remotehandlers.sharepoint.requests.post",
        return_value=response,
    ) as mock_post:
        result = sharepoint_transfer_obj._request(
            "POST", "https://example.com/resource", json={"name": "folder"}
        )

    assert result is response
    mock_post.assert_called_once()


def test_request_unsupported_method_raises_value_error(
    sharepoint_transfer_obj: SharepointTransfer,
) -> None:
    with pytest.raises(ValueError, match="Unsupported HTTP method"):
        sharepoint_transfer_obj._request("TRACE", "https://example.com/resource")


def _load_sharepoint_destination_protocol_schema() -> dict:
    schema_path = (
        Path(__file__).resolve().parent.parent
        / "src"
        / "opentaskpy"
        / "addons"
        / "o365"
        / "remotehandlers"
        / "schemas"
        / "transfer"
        / "sharepoint_destination"
        / "protocol.json"
    )
    loaded = json.loads(schema_path.read_text(encoding="utf-8"))
    return cast(dict[Any, Any], loaded)


def _valid_protocol_payload() -> dict:
    return {
        "name": "opentaskpy.addons.o365.remotehandlers.sharepoint.SharepointTransfer",
        "refreshToken": "token",
        "clientId": "client-id",
        "tenantId": "tenant-id",
    }


def test_sharepoint_destination_protocol_timeout_is_optional() -> None:
    schema = _load_sharepoint_destination_protocol_schema()
    payload = _valid_protocol_payload()

    validate(instance=payload, schema=schema)


def test_sharepoint_destination_protocol_timeout_accepts_integer() -> None:
    schema = _load_sharepoint_destination_protocol_schema()
    payload = _valid_protocol_payload()
    payload["timeout"] = 45

    validate(instance=payload, schema=schema)


@pytest.mark.parametrize("bad_timeout", ["45", 4.5, True, None])
def test_sharepoint_destination_protocol_timeout_rejects_non_integer(
    bad_timeout: object,
) -> None:
    schema = _load_sharepoint_destination_protocol_schema()
    payload = _valid_protocol_payload()
    payload["timeout"] = bad_timeout

    with pytest.raises(ValidationError):
        validate(instance=payload, schema=schema)


@pytest.fixture
def configured_sharepoint(
    sharepoint_transfer_obj: SharepointTransfer,
) -> SharepointTransfer:
    sharepoint_transfer_obj.spec = {"siteName": "site"}
    sharepoint_transfer_obj.site_id = "site-id"
    sharepoint_transfer_obj.credentials = {"access_token": "token"}
    sharepoint_transfer_obj.timeout = 30
    return sharepoint_transfer_obj


def graph_response(status: int, payload: dict) -> requests.Response:
    response = requests.Response()
    response.status_code = status
    response._content = json.dumps(payload).encode()
    response.url = "https://graph.microsoft.com/"
    return response


def test_list_files_in_named_library_with_spaces_and_pagination(
    configured_sharepoint: SharepointTransfer,
) -> None:
    directory = "/Example Library/Test/OUT"
    next_page = "https://graph.microsoft.com/next"
    responses = [
        graph_response(200, {"value": [{"name": "Example Library", "id": "drive-id"}]}),
        graph_response(
            200,
            {
                "value": [
                    {
                        "name": "example_export.csv",
                        "lastModifiedDateTime": "2020-01-01T00:00:00Z",
                        "size": 42,
                    }
                ],
                "@odata.nextLink": next_page,
            },
        ),
        graph_response(200, {"value": []}),
    ]
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "_request", side_effect=responses
        ) as request,
    ):
        files = configured_sharepoint.list_files(directory, r"^example_.*\.csv$")

    assert files["example_export.csv"]["directory"] == directory
    assert files["example_export.csv"]["size"] == 42
    assert request.call_args_list[1].args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drives/drive-id"
        "/root:/Test/OUT:/children"
    )
    assert request.call_args_list[2].args[1] == next_page


@pytest.mark.parametrize(
    ("directory", "expected"),
    [
        (None, "/drive/root/children"),
        ("/", "/drive/root/children"),
        ("Test/OUT", "/drive/root:/Test/OUT:/children"),
    ],
)
def test_list_files_preserves_default_drive_paths(
    configured_sharepoint: SharepointTransfer, directory: str | None, expected: str
) -> None:
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint,
            "_request",
            return_value=graph_response(200, {"value": []}),
        ) as request,
    ):
        assert configured_sharepoint.list_files(directory) == {}
    assert (
        request.call_args.args[1]
        == f"https://graph.microsoft.com/v1.0/sites/site-id{expected}"
    )


def test_list_files_surfaces_graph_errors(
    configured_sharepoint: SharepointTransfer,
) -> None:
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint,
            "_request",
            return_value=graph_response(404, {"error": {"message": "not found"}}),
        ),
        pytest.raises((RemoteTransferError, requests.HTTPError)),
    ):
        configured_sharepoint.list_files("missing")


def test_list_named_library_root_from_second_drive_page(
    configured_sharepoint: SharepointTransfer,
) -> None:
    responses = [
        graph_response(
            200, {"value": [], "@odata.nextLink": "https://graph.microsoft.com/next"}
        ),
        graph_response(200, {"value": [{"name": "Example Library", "id": "drive-id"}]}),
        graph_response(200, {"value": []}),
    ]
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "_request", side_effect=responses
        ) as request,
    ):
        assert configured_sharepoint.list_files("/Example Library") == {}
    assert request.call_args_list[1].args[1] == "https://graph.microsoft.com/next"
    assert request.call_args_list[2].args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drives/drive-id/root/children"
    )


def test_missing_named_library_is_an_error(
    configured_sharepoint: SharepointTransfer,
) -> None:
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint,
            "_request",
            return_value=graph_response(200, {"value": []}),
        ),
        pytest.raises(RemoteTransferError, match="Example Library"),
    ):
        configured_sharepoint.list_files("/Example Library/Test")


def test_named_library_file_url_preserves_upload_support(
    configured_sharepoint: SharepointTransfer,
) -> None:
    with patch.object(
        configured_sharepoint,
        "_request",
        return_value=graph_response(
            200, {"value": [{"name": "Example Library", "id": "drive-id"}]}
        ),
    ):
        url = configured_sharepoint.get_file_url_from_path(
            "/Example Library/Test/file.csv"
        )
    assert url == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drives/drive-id/root:/Test/file.csv"
    )


def test_download_from_named_library(
    configured_sharepoint: SharepointTransfer, tmp_path: Path
) -> None:
    response = graph_response(200, {})
    response._content = b"example csv"
    responses = [
        graph_response(200, {"value": [{"name": "Example Library", "id": "drive-id"}]}),
        response,
    ]
    files = {"example_export.csv": {"directory": "/Example Library/Test/OUT"}}
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "_request", side_effect=responses
        ) as request,
    ):
        assert configured_sharepoint.pull_files_to_worker(files, str(tmp_path)) == 0
    assert (tmp_path / "example_export.csv").read_bytes() == b"example csv"
    assert request.call_args_list[1].args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drives/drive-id"
        "/root:/Test/OUT/example_export.csv:/content"
    )


@pytest.mark.parametrize("directory", ["", "/"])
def test_download_from_default_library_root(
    configured_sharepoint: SharepointTransfer, tmp_path: Path, directory: str
) -> None:
    response = graph_response(200, {})
    response._content = b"root file"
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "_request", return_value=response
        ) as request,
    ):
        assert (
            configured_sharepoint.pull_files_to_worker(
                {"test.txt": {"directory": directory}}, str(tmp_path)
            )
            == 0
        )
    assert (tmp_path / "test.txt").read_bytes() == b"root file"
    assert request.call_args.args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drive/root:/test.txt:/content"
    )


@pytest.mark.parametrize("action", ["delete", "move"])
def test_post_copy_action_for_default_library_root(
    configured_sharepoint: SharepointTransfer, action: str
) -> None:
    configured_sharepoint.spec["postCopyAction"] = {
        "action": action,
        "destination": "archive",
    }
    response = graph_response(204 if action == "delete" else 200, {})
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "create_or_get_folder", return_value="archive-id"
        ),
        patch.object(
            configured_sharepoint, "_request", return_value=response
        ) as request,
    ):
        assert (
            configured_sharepoint.handle_post_copy_action(
                {"test.txt": {"directory": ""}}
            )
            == 0
        )
    assert request.call_args.args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drive/root:/test.txt"
    )


def test_move_to_archive_in_named_library(
    configured_sharepoint: SharepointTransfer,
) -> None:
    configured_sharepoint.spec["postCopyAction"] = {
        "action": "move",
        "destination": "/Example Library/Test/OUT/archive/",
    }
    library = graph_response(
        200, {"value": [{"name": "Example Library", "id": "drive-id"}]}
    )
    responses = [
        library,
        library,
        graph_response(200, {"id": "test-id"}),
        graph_response(200, {"id": "out-id"}),
        graph_response(404, {"error": {"message": "not found"}}),
        graph_response(201, {"id": "archive-id"}),
        graph_response(200, {"id": "file-id"}),
    ]
    files = {"example_export.csv": {"directory": "/Example Library/Test/OUT"}}
    with (
        patch.object(configured_sharepoint, "validate_or_refresh_creds"),
        patch.object(
            configured_sharepoint, "_request", side_effect=responses
        ) as request,
    ):
        assert configured_sharepoint.handle_post_copy_action(files) == 0

    assert request.call_args_list[5].args == (
        "POST",
        "https://graph.microsoft.com/v1.0/sites/site-id/drives/drive-id/items/out-id/children",
    )
    assert request.call_args_list[6].kwargs["json"]["parentReference"] == {
        "id": "archive-id"
    }


def test_existing_archive_in_default_library(
    configured_sharepoint: SharepointTransfer,
) -> None:
    responses = [
        graph_response(200, {"id": "test-id"}),
        graph_response(200, {"id": "archive-id"}),
    ]
    with patch.object(
        configured_sharepoint, "_request", side_effect=responses
    ) as request:
        assert (
            configured_sharepoint.create_or_get_folder("Test/archive/") == "archive-id"
        )
    assert request.call_args_list[1].args[1] == (
        "https://graph.microsoft.com/v1.0/sites/site-id/drive/root:/Test/archive"
    )
