"""The requests sent to the cloud LLMs, and what is read back."""

import json

from mediaorg import llm

ANSWER = [{"original": "a.mkv", "title": "A", "year": "1999", "quality": ""}]
CLEANED = {"a.mkv": {"title": "A", "year": "1999", "quality": ""}}


def _capture(monkeypatch, response):
    sent = {}

    def fake(url, data, headers, **_kw):
        sent.update(url=url, data=data, headers=headers)
        return response
    monkeypatch.setattr(llm, "_make_request", fake)
    return sent


def test_gemini_request(monkeypatch):
    monkeypatch.delenv("GEMINI_MODEL", raising=False)
    sent = _capture(monkeypatch, {"candidates": [
        {"content": {"parts": [{"text": json.dumps(ANSWER)}]}}]})
    assert llm.clean_titles_with_llm(["a.mkv"], "gemini", api_key="secret") == CLEANED
    assert "secret" not in sent["url"]
    assert sent["headers"]["x-goog-api-key"] == "secret"
    monkeypatch.setenv("GEMINI_MODEL", "some-newer-model")
    llm.clean_titles_with_llm(["a.mkv"], "gemini", api_key="secret")
    assert "/some-newer-model:" in sent["url"]


def test_openai_request(monkeypatch):
    monkeypatch.setenv("OPENAI_MODEL", "some-newer-model")
    sent = _capture(monkeypatch, {"choices": [
        {"message": {"content": json.dumps({"results": ANSWER})}}]})
    assert llm.clean_titles_with_llm(["a.mkv"], "openai", api_key="secret") == CLEANED
    assert sent["data"]["model"] == "some-newer-model"
    # Current reasoning models refuse both.
    assert not {"temperature", "max_tokens"} & set(sent["data"])
