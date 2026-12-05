"""Pytest fixtures isolating the moderation SQLite store per test."""

import pytest

import src.web.app as web_app
from src.web.moderation import ModerationStore


@pytest.fixture(autouse=True)
def isolated_moderation_store(tmp_path, monkeypatch):
    store = ModerationStore(tmp_path / "test_moderation.db")
    monkeypatch.setattr(web_app, "moderation_store", store)
    return store
