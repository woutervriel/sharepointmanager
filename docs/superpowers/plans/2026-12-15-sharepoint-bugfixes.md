# SharePointManager Bug Fixes Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Fix five correctness bugs in `sharepointer/sharepoint.py`: missing `FileInfo`/`FolderInfo` aliases, import-time `load_dotenv`, unfollowed Graph pagination, a token that is never refreshed, and HTTP calls with no timeout.

**Architecture:** All changes stay in the single `SharePointManager` module. One new private helper `_list_children` owns folder listing and pagination; `_get_headers` becomes the single place a token is obtained (MSAL's in-memory cache makes per-call acquisition cheap); a class constant `REQUEST_TIMEOUT` is passed to every `requests` call. Public API is unchanged.

**Tech Stack:** Python 3.13, `requests`, `msal`, pytest with `unittest.mock` (fixtures in `tests/conftest.py`), run via `uv`.

**Spec:** No separate spec doc. Source is the code review of 2026-12-15 (bugs 1–5); the Goal line above is the requirement list.

## Global Constraints

- No public method signature or return type changes.
- No new dependencies. Leave `pyproject.toml` dependencies untouched.
- Tests patch at `sharepointer.sharepoint.*` (existing conftest fixtures: `mock_sharepoint_manager`, `mock_requests_get/put/patch/delete`).
- Full suite (`uv run pytest`) must stay green after every task.

## Review Focus

1. A folder whose children span several pages *inside a recursive search*: every page of every subfolder is visited (test in Task 2).
2. A page that returns `"value": []` but still carries `@odata.nextLink`: listing continues instead of stopping (test in Task 2).
3. Token refresh failing mid-session (e.g. secret expired): a clear `Authentication failed: …` exception, not a 401 from Graph (test in Task 3).
4. Upload builds its own headers today: it must use the refreshed token, not the stale `self.access_token` (test in Task 3).
5. The pre-signed `@microsoft.graph.downloadUrl` GET is not a Graph URL but can hang just the same: it also gets the timeout (test in Task 4).

---

### Task 1: Module hygiene (aliases + no import-time dotenv)

**Files:**
- Modify: `sharepointer/sharepoint.py` (lines 8–10, after `ItemInfo`)
- Test: `tests/test_dataclasses.py`

**Interfaces:**
- Produces: `FileInfo` and `FolderInfo`, both the same object as `ItemInfo`, importable from `sharepointer.sharepoint`.

- [ ] **Step 1: Write the failing tests** (append to `tests/test_dataclasses.py`)

```python
import subprocess
import sys


def test_fileinfo_and_folderinfo_are_iteminfo_aliases():
    from sharepointer.sharepoint import FileInfo, FolderInfo, ItemInfo
    assert FileInfo is ItemInfo
    assert FolderInfo is ItemInfo


def test_import_does_not_load_dotenv():
    code = "import sys, sharepointer.sharepoint; assert 'dotenv' not in sys.modules"
    subprocess.run([sys.executable, "-c", code], check=True)
```

- [ ] **Step 2: Run to verify they fail**

Run: `uv run pytest tests/test_dataclasses.py -v`
Expected: alias test fails with `ImportError: cannot import name 'FileInfo'`; dotenv test fails with `CalledProcessError`.

- [ ] **Step 3: Implement**

Delete `from dotenv import load_dotenv` and `load_dotenv(dotenv_path='keys.env')`. Below the `ItemInfo` class add `FileInfo = ItemInfo` and `FolderInfo = ItemInfo`.

- [ ] **Step 4: Run full suite**

Run: `uv run pytest`
Expected: all pass.

- [ ] **Step 5: Commit**

```bash
git add sharepointer/sharepoint.py tests/test_dataclasses.py
git commit -m "Add FileInfo/FolderInfo aliases and drop import-time load_dotenv"
```

---

### Task 2: Follow Graph pagination when listing folders

**Files:**
- Modify: `sharepointer/sharepoint.py`
- Test: `tests/test_search_operations.py`

**Interfaces:**
- Produces: `SharePointManager._list_children(self, folder_path: str = "") -> list[dict]`, which returns every child item of the folder across all pages. Task 4 adds `timeout=` to its `requests.get`.

- [ ] **Step 1: Write the failing tests** (append to `tests/test_search_operations.py`; add `from unittest.mock import Mock` if missing)

```python
def _page(items, next_link=None):
    r = Mock()
    body = {"value": items}
    if next_link:
        body["@odata.nextLink"] = next_link
    r.json.return_value = body
    return r


def test_list_children_follows_next_link(mock_sharepoint_manager, mock_requests_get):
    mock_requests_get.side_effect = [
        _page([{"name": "a.csv", "file": {}}], "https://graph/next"),
        _page([{"name": "b.csv", "file": {}}]),
    ]
    items = mock_sharepoint_manager._list_children("Reports")
    assert [i["name"] for i in items] == ["a.csv", "b.csv"]
    assert mock_requests_get.call_args_list[1].args[0] == "https://graph/next"


def test_list_children_continues_past_empty_page(mock_sharepoint_manager, mock_requests_get):
    mock_requests_get.side_effect = [
        _page([], "https://graph/next"),
        _page([{"name": "a.csv", "file": {}}]),
    ]
    assert [i["name"] for i in mock_sharepoint_manager._list_children()] == ["a.csv"]


def test_search_files_by_suffix_returns_all_pages(mock_sharepoint_manager, mock_requests_get):
    mock_requests_get.side_effect = [
        _page([{"name": "a.csv", "file": {}}], "https://graph/next"),
        _page([{"name": "b.csv", "file": {}}]),
    ]
    assert len(mock_sharepoint_manager.search_files_by_suffix(".csv")) == 2


def test_recursive_search_follows_pages_in_subfolder(mock_sharepoint_manager, mock_requests_get):
    mock_requests_get.side_effect = [
        _page([{"name": "sub", "folder": {}}]),
        _page([{"name": "a.csv", "file": {}}], "https://graph/next"),
        _page([{"name": "b.csv", "file": {}}]),
    ]
    found = mock_sharepoint_manager.search_files_by_suffix_recursive(".csv")
    assert sorted(f.name for f in found) == ["a.csv", "b.csv"]
```

- [ ] **Step 2: Run to verify they fail**

Run: `uv run pytest tests/test_search_operations.py -v -k "list_children or all_pages or follows_pages"`
Expected: `AttributeError: ... '_list_children'` for the first two; the search tests return 1 item instead of 2.

- [ ] **Step 3: Implement `_list_children(self, folder_path="") -> list[dict]`**

Start at `self._get_drive_children_url(folder_path)`. Loop while there is a URL: GET with `self._get_headers()`, `raise_for_status()`, extend the result with `value`, set the URL to `body.get("@odata.nextLink")`. Then replace the five inline `url = self._get_drive_children_url(...)` / `requests.get` / `.get("value", [])` blocks with `items = self._list_children(<path>)`: in `_download_folder_internal`, `search_files_by_suffix`, `search_files_by_suffix_recursive`, `search_folders_by_suffix`, and `search_folders_by_suffix_recursive`.

- [ ] **Step 4: Run full suite and check no inline listing remains**

Run: `uv run pytest && grep -n '"value"' sharepointer/sharepoint.py`
Expected: all pass; `"value"` appears only in `_list_children` and `get_drive_id`.

- [ ] **Step 5: Commit**

```bash
git add sharepointer/sharepoint.py tests/test_search_operations.py
git commit -m "Follow @odata.nextLink when listing folder children"
```

---

### Task 3: Refresh the access token on every request

**Files:**
- Modify: `sharepointer/sharepoint.py` (`_authenticate`, `_get_headers`, `upload_file_from_memory`)
- Modify: `tests/test_authentication_and_init.py` (replace `test_headers_contain_access_token`)
- Test: `tests/test_authentication_and_init.py`, `tests/test_file_operations.py`

**Interfaces:**
- Produces: `self._app` (the `msal.ConfidentialClientApplication`, created once in `_authenticate`). `_get_headers()` acquires a token from `self._app` on each call, keeps `self.access_token` current, and raises `Exception(f"Authentication failed: {error_msg}")` with the same message format as `_authenticate`.

- [ ] **Step 1: Write the failing tests**

In `tests/test_authentication_and_init.py`, replace `test_headers_contain_access_token` (it pins the old stale-token behaviour) with:

```python
    def test_headers_fetch_fresh_token(self, mock_sharepoint_manager):
        mock_sharepoint_manager._app.acquire_token_for_client.return_value = {"access_token": "fresh"}
        assert mock_sharepoint_manager._get_headers()["Authorization"] == "Bearer fresh"

    def test_headers_raise_when_token_refresh_fails(self, mock_sharepoint_manager):
        mock_sharepoint_manager._app.acquire_token_for_client.return_value = {
            "error": "invalid_client", "error_description": "secret expired"}
        with pytest.raises(Exception, match="Authentication failed: secret expired"):
            mock_sharepoint_manager._get_headers()
```

Append to `tests/test_file_operations.py`:

```python
def test_upload_uses_fresh_token(mock_sharepoint_manager, mock_requests_put):
    mock_sharepoint_manager._app.acquire_token_for_client.return_value = {"access_token": "fresh"}
    mock_requests_put.return_value.json.return_value = {"id": "x"}
    mock_sharepoint_manager.upload_file_from_memory(b"data", "", "a.txt")
    assert mock_requests_put.call_args.kwargs["headers"] == {
        "Authorization": "Bearer fresh", "Content-Type": "application/octet-stream"}
```

- [ ] **Step 2: Run to verify they fail**

Run: `uv run pytest tests/test_authentication_and_init.py tests/test_file_operations.py -v -k "fresh or refresh"`
Expected: `AttributeError` on `_app`.

- [ ] **Step 3: Implement**

`_authenticate` stores the app as `self._app`, then gets the first token through the same acquisition code `_get_headers` uses (one private method, e.g. `_acquire_token() -> str`, so the error format lives in one place). `_get_headers` calls it instead of reading `self.access_token`. `upload_file_from_memory` uses `{**self._get_headers(), "Content-Type": "application/octet-stream"}`.

- [ ] **Step 4: Run full suite**

Run: `uv run pytest`
Expected: all pass.

- [ ] **Step 5: Commit**

```bash
git add sharepointer/sharepoint.py tests/test_authentication_and_init.py tests/test_file_operations.py
git commit -m "Acquire token per request so long sessions survive expiry"
```

---

### Task 4: Timeout on every HTTP call

**Files:**
- Modify: `sharepointer/sharepoint.py` (all `requests.*(...)` call sites)
- Test: `tests/test_file_operations.py`

**Interfaces:**
- Consumes: `_list_children` (Task 2).
- Produces: `SharePointManager.REQUEST_TIMEOUT = 60` (seconds), passed as `timeout=self.REQUEST_TIMEOUT` to every `requests` call, including the pre-signed `downloadUrl` GET.

- [ ] **Step 1: Write the failing test** (append to `tests/test_file_operations.py`)

```python
def test_every_request_has_timeout(mock_sharepoint_manager, mock_requests_get, mock_requests_put,
                                   mock_requests_patch, mock_requests_delete):
    from sharepointer.sharepoint import SharePointManager
    sp = mock_sharepoint_manager
    mock_requests_get.return_value.json.return_value = {
        "id": "x", "file": {}, "@microsoft.graph.downloadUrl": "https://dl/x", "value": []}
    mock_requests_get.return_value.content = b"x"
    mock_requests_put.return_value.json.return_value = {"id": "x"}

    sp.download_item("a.txt")                    # metadata GET + downloadUrl GET
    sp.search_files_by_suffix(".csv")             # _list_children GET
    sp.upload_file_from_memory(b"d", "", "a.txt")
    sp.delete_item("a.txt")
    sp.move_item("a.txt", "Archive")              # 2 GETs + PATCH

    calls = (mock_requests_get.call_args_list + mock_requests_put.call_args_list
             + mock_requests_patch.call_args_list + mock_requests_delete.call_args_list)
    assert any(c.args[0] == "https://dl/x" for c in calls)
    assert all(c.kwargs.get("timeout") == SharePointManager.REQUEST_TIMEOUT for c in calls)
```

- [ ] **Step 2: Run to verify it fails**

Run: `uv run pytest tests/test_file_operations.py::test_every_request_has_timeout -v`
Expected: FAIL with `AttributeError: ... 'REQUEST_TIMEOUT'`.

- [ ] **Step 3: Implement**

Add `REQUEST_TIMEOUT = 60` next to `GRAPH_API_BASE` and pass `timeout=self.REQUEST_TIMEOUT` to each `requests.get/put/patch/delete` call.

- [ ] **Step 4: Run full suite and check coverage of call sites**

Run: `uv run pytest && grep -nE 'requests\.(get|put|patch|delete)\(' sharepointer/sharepoint.py | grep -v timeout`
Expected: all pass; grep prints nothing.

- [ ] **Step 5: Commit**

```bash
git add sharepointer/sharepoint.py tests/test_file_operations.py
git commit -m "Add request timeout to all HTTP calls"
```
