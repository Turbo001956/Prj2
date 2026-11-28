"""Security and hardening tests."""

from __future__ import annotations

import json

from test_api import upload_sample


def test_auth_gate_blocks_until_token_supplied(client, app_module, monkeypatch):
    monkeypatch.setattr(app_module.config, "APP_TOKEN", "s3cret")
    assert client.get("/api/state").status_code == 401
    assert client.post("/api/login", json={"token": "wrong"}).status_code == 401
    assert client.post("/api/login", json={"token": "s3cret"}).status_code == 200
    assert client.get("/api/state").status_code == 200


def test_rate_limit_returns_429(client, app_module, monkeypatch):
    monkeypatch.setattr(app_module, "_rate_limited", lambda *a, **k: True)
    assert client.post("/api/chat", json={"message": "hello"}).status_code == 429
    assert client.post("/api/generate-report", data={}).status_code == 429


def test_blocked_terminal_command(client, app_module, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    response = client.post("/api/chat", json={"message": "check legal document"})
    assert response.status_code == 200
    assert "disabled in the web editor" in response.get_json()["message"]


def test_member_count_is_capped(client):
    members = [{"name": f"Student {i}"} for i in range(11)]
    response = client.post("/api/generate-report", data={"topic": "T", "members": json.dumps(members)})
    assert response.status_code == 400
    assert "10 team members" in response.get_json()["error"]


def test_secret_key_is_random_and_persisted(client, app_module, tmp_path, monkeypatch):
    import os

    monkeypatch.delenv("FLASK_SECRET_KEY", raising=False)
    monkeypatch.setattr(app_module, "WORK_DIR", tmp_path / "workspace")
    key = app_module._secret_key()
    assert len(key) == 64
    assert app_module._secret_key() == key
    assert os.stat(tmp_path / "workspace" / ".secret_key").st_mode & 0o077 == 0


def test_preview_status_endpoint(client):
    body = client.get("/api/preview-status").get_json()
    assert isinstance(body["available"], bool)
