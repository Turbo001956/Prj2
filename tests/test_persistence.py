"""Session persistence and TTL cleanup tests."""

from __future__ import annotations

import json

from test_api import upload_sample, uploaded_text


def test_state_rehydrates_after_restart(client, app_module, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    assert len(client.get("/api/state").get_json()["documents"]) == 1

    # Simulate a server restart: memory is gone, meta.json survives.
    app_module.app_state.clear()
    body = client.get("/api/state").get_json()
    assert body["loaded"] is True
    assert len(body["documents"]) == 1
    assert "Hello world paragraph." in uploaded_text(client)


def test_revision_survives_restart(client, app_module, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    client.post(
        "/api/chat",
        json={"message": 'change "Hello world paragraph." to "Edited text."'},
    )
    assert "rev=2" in client.get("/api/state").get_json()["preview_url"]

    app_module.app_state.clear()
    assert "rev=2" in client.get("/api/state").get_json()["preview_url"]


def test_gc_deletes_expired_sessions(app_module, tmp_path):
    old = tmp_path / "workspace" / "sessions" / "oldsid"
    old.mkdir(parents=True)
    (old / "meta.json").write_text(json.dumps({"updated": 1, "documents": []}))
    fresh = tmp_path / "workspace" / "sessions" / "freshsid"
    fresh.mkdir(parents=True)
    (fresh / "meta.json").write_text(
        json.dumps({"updated": __import__("time").time(), "documents": []})
    )

    app_module._cleanup_expired_sessions()
    assert not old.exists()
    assert fresh.exists()
