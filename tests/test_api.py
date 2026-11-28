"""End-to-end Flask API tests with a stubbed AI provider."""

from __future__ import annotations

import io
import json
import time

from conftest import chat_returning

FORM_BASE = {
    "topic": "Sentiment Analysis of Customer Reviews",
    "description": (
        "This micro project builds a sentiment pipeline that reads customer "
        "reviews and classifies them for a restaurant chain."
    ),
    "subject_name": "Data Analytics",
    "subject_code": "DA501",
    "department": "Computer Engineering (Aided)",
    "semester": "5",
    "academic_year": "2025-26",
    "guide_name": "Prof. Test Guide",
    "college_name": "Test Polytechnic",
}


def form_data(members=None):
    data = dict(FORM_BASE)
    data["members"] = json.dumps(members or [{"name": "Alpha Student", "roll_no": "1"}])
    return data


def uploaded_text(client):
    return "\n".join(item["text"] for item in client.get("/api/state").get_json()["preview"])


def wait_for_job(client, job_id):
    for _ in range(200):
        response = client.get(f"/api/jobs/{job_id}")
        if response.get_json()["status"] in {"done", "error"}:
            return response
        time.sleep(0.02)
    raise AssertionError("generation job did not finish")


def upload_sample(client, sample_docx_bytes):
    response = client.post(
        "/api/upload",
        data={"files": (io.BytesIO(sample_docx_bytes), "sample.docx")},
        content_type="multipart/form-data",
    )
    assert response.status_code == 200, response.get_json()
    assert response.get_json()["added"]


def test_index_and_empty_state(client):
    assert client.get("/").status_code == 200
    body = client.get("/api/state").get_json()
    assert body["documents"] == []
    assert body["loaded"] is False


def test_generate_report_requires_topic_and_member(client):
    response = client.post("/api/generate-report", data={"topic": "", "members": "[]"})
    assert response.status_code == 400
    assert "errors" in response.get_json()


def test_template_status_endpoint(client):
    body = client.get("/api/template-status").get_json()
    assert body["ok"] is True
    assert body["missing_anchors"] == []


def test_generate_report_refuses_broken_template(client, app_module, monkeypatch):
    monkeypatch.setattr(
        app_module, "validate_template", lambda: ["cover subject: 'SUBJECT NAME:'"]
    )
    response = client.post("/api/generate-report", data=form_data())
    assert response.status_code == 422
    assert response.get_json()["missing_anchors"] == ["cover subject: 'SUBJECT NAME:'"]


def test_upload_select_and_chat_command(client, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    response = client.post("/api/chat", json={"message": "inspect"})
    assert response.status_code == 200
    assert response.get_json()["type"] == "command"


def test_chat_without_document_returns_400(client):
    assert client.post("/api/chat", json={"message": "hello"}).status_code == 400


def test_action_rejects_unknown_name(client, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    response = client.post("/api/action", json={"action": "dance"})
    assert response.status_code == 400


def test_generate_report_success(client, app_module, monkeypatch, report_chat):
    monkeypatch.setattr(app_module.core, "chat_with_openrouter", report_chat)
    started = client.post("/api/generate-report", data=form_data())
    assert started.status_code == 202, started.get_json()
    response = wait_for_job(client, started.get_json()["job_id"])
    assert response.status_code == 200, response.get_json()
    body = response.get_json()["result"]
    assert body["ok"] is True
    assert len(body["documents"]) == 1
    assert body["description_used"].startswith("This micro project")
    assert len(body["course_outcomes"]) == 4
    assert len(uploaded_text(client)) > 0
    assert body["code_language"] == "Python"
    assert body["code_ok"] is True
    assert "Highest score" in body["code_output"]
    assert "Annexure-III" in body["message"]
    with client.session_transaction() as sess:
        sid = sess["sid"]
    uploads = app_module._session_dir(sid) / "uploads"
    assert (uploads / "Sentiment_Analysis_of_Customer_Reviews_output_1.png").exists()
    assert (uploads / "Sentiment_Analysis_of_Customer_Reviews_output_2.png").exists()


def test_generate_report_can_skip_code(client, app_module, monkeypatch, report_chat):
    monkeypatch.setattr(app_module.core, "chat_with_openrouter", report_chat)
    data = form_data()
    data["auto_code"] = "0"
    started = client.post("/api/generate-report", data=data)
    response = wait_for_job(client, started.get_json()["job_id"])
    assert response.status_code == 200
    body = response.get_json()["result"]
    assert body["code_language"] == ""
    assert "placeholders" in body["message"]


def test_generate_report_ai_failure_returns_502(client, app_module, monkeypatch):
    monkeypatch.setattr(
        app_module.core, "chat_with_openrouter",
        chat_returning("Error: AI request failed (429)"),
    )
    started = client.post("/api/generate-report", data=form_data())
    assert started.status_code == 202
    response = wait_for_job(client, started.get_json()["job_id"])
    assert response.status_code == 502
    assert "AI content generation failed" in response.get_json()["error"]


def test_improve_action_patches_input(client, app_module, monkeypatch, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)

    def fake_improve():
        answer = input("Apply? [y/N]: ")
        print(f"answer={answer}")

    monkeypatch.setattr(app_module.core, "improve_format", fake_improve)
    response = client.post("/api/action", json={"action": "improve"})
    assert response.status_code == 200, response.get_json()
    assert "answer=y" in response.get_json()["message"]


def test_preview_revision_is_stable_until_edit(client, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    first = client.get("/api/state").get_json()["preview_url"]
    assert "rev=1" in first
    assert client.get("/api/state").get_json()["preview_url"] == first
    client.post("/api/chat", json={"message": 'change "Hello world paragraph." to "Edited text."'})
    assert "rev=2" in client.get("/api/state").get_json()["preview_url"]


def test_preview_serves_cache_without_libreoffice(client, app_module, sample_docx_bytes, monkeypatch, tmp_path):
    upload_sample(client, sample_docx_bytes)
    cached = tmp_path / "cached.pdf"
    cached.write_bytes(b"%PDF-cached")
    monkeypatch.setattr(app_module, "_pdf_cache_path", lambda rev: cached)
    monkeypatch.setattr(app_module, "_render_pdf", lambda *a: (_ for _ in ()).throw(
        AssertionError("LibreOffice should not run for a cached revision")
    ))
    response = client.get("/api/preview.pdf?rev=1")
    assert response.status_code == 200
    assert response.data == b"%PDF-cached"


def test_export_pdf_route(client, app_module, sample_docx_bytes, monkeypatch, tmp_path):
    upload_sample(client, sample_docx_bytes)
    cached = tmp_path / "cached.pdf"
    cached.write_bytes(b"%PDF-export")
    monkeypatch.setattr(app_module, "_pdf_cache_path", lambda rev: cached)
    response = client.get("/api/export/pdf")
    assert response.status_code == 200
    assert response.data == b"%PDF-export"
    assert "attachment" in response.headers.get("Content-Disposition", "")


def generated_report(client, app_module, monkeypatch, report_chat):
    monkeypatch.setattr(app_module.core, "chat_with_openrouter", report_chat)
    started = client.post("/api/generate-report", data=form_data())
    response = wait_for_job(client, started.get_json()["job_id"])
    assert response.status_code == 200, response.get_json()
    return response.get_json()["result"]


def test_regeneration_replaces_previous_report(client, app_module, monkeypatch, report_chat):
    first = generated_report(client, app_module, monkeypatch, report_chat)
    first_name = first["documents"][0]["name"]
    second = generated_report(client, app_module, monkeypatch, report_chat)
    assert len(second["documents"]) == 1
    assert second["documents"][0]["name"] == first_name
    assert second["documents"][0]["generated"] is True
    with client.session_transaction() as sess:
        sid = sess["sid"]
    reports = list((app_module._session_dir(sid) / "uploads").glob("*_Report*.docx"))
    assert len(reports) == 1


def test_delete_document_removes_it(client, app_module, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    key = client.get("/api/state").get_json()["active"]
    with client.session_transaction() as sess:
        sid = sess["sid"]
    path = app_module._session_dir(sid) / "uploads" / "sample.docx"
    assert path.exists()

    response = client.post("/api/delete", json={"id": key})
    assert response.status_code == 200
    body = response.get_json()
    assert body["documents"] == []
    assert body["loaded"] is False
    assert not path.exists()
    assert client.get("/api/state").get_json()["documents"] == []


def test_clear_workspace(client, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    upload_sample(client, sample_docx_bytes)
    assert len(client.get("/api/state").get_json()["documents"]) == 2
    response = client.post("/api/clear")
    assert response.status_code == 200
    assert response.get_json()["documents"] == []
    assert client.get("/api/state").get_json()["loaded"] is False


def test_chat_rerun_program(client, app_module, monkeypatch, report_chat):
    generated_report(client, app_module, monkeypatch, report_chat)
    response = client.post("/api/chat", json={"message": "rerun the program"})
    assert response.status_code == 200
    body = response.get_json()
    assert body["type"] == "code"
    assert "Program run" in body["message"]
    assert body["changed"] is True


def test_chat_add_name_and_remove_output_images(client, app_module, monkeypatch, report_chat):
    generated_report(client, app_module, monkeypatch, report_chat)
    added = client.post("/api/chat", json={"message": "add 2 images in output"})
    assert added.status_code == 200
    assert "Added 2" in added.get_json()["message"]
    assert len(added.get_json()["files"]) == 2
    named = client.post("/api/chat", json={"message": "name the output image as My LRU output"})
    assert "My LRU output" in named.get_json()["message"]
    removed = client.post("/api/chat", json={"message": "remove the output images"})
    assert "removed" in removed.get_json()["message"]


def test_chat_translate_code(client, app_module, monkeypatch, report_chat):
    generated_report(client, app_module, monkeypatch, report_chat)
    response = client.post(
        "/api/chat", json={"message": "rewrite the code in Python and rerun"}
    )
    assert response.status_code == 200
    assert "rewritten in Python" in response.get_json()["message"]


def test_reset_action_pushes_undo(client, sample_docx_bytes):
    upload_sample(client, sample_docx_bytes)
    edited = client.post(
        "/api/chat", json={"message": 'change "Hello world paragraph." to "Edited text."'}
    )
    assert edited.status_code == 200
    assert "Edited text." in uploaded_text(client)

    reset = client.post("/api/action", json={"action": "reset"})
    assert reset.status_code == 200
    assert "Hello world paragraph." in uploaded_text(client)

    undo = client.post("/api/action", json={"action": "undo"})
    assert undo.status_code == 200
    assert "Edited text." in uploaded_text(client)
