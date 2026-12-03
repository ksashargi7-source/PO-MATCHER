"""Unit tests for DatabaseStore persistence."""

from __future__ import annotations

from pathlib import Path

from src.database import DatabaseStore, hash_password, normalize_database_url, verify_password


def test_normalize_database_url() -> None:
    assert normalize_database_url("postgresql://u:p@host/db").startswith("postgresql+psycopg://")
    assert normalize_database_url("postgres://u:p@host/db").startswith("postgresql+psycopg://")
    assert normalize_database_url("sqlite:///./test.db") == "sqlite:///./test.db"


def test_save_list_and_fetch_output_file(tmp_path: Path) -> None:
    db_path = tmp_path / "test_runs.db"
    store = DatabaseStore(f"sqlite:///{db_path}")

    sample_bytes = b"PK\x03\x04fake-xlsx-content"
    run_id = store.save_run(
        original_filename="input.xlsx",
        output_filename="input_matched.xlsx",
        total_rows=10,
        matched_count=7,
        red_count=2,
        yellow_count=1,
        output_excel=sample_bytes,
    )
    assert run_id == 1

    runs = store.list_runs()
    assert len(runs) == 1
    assert runs[0].output_filename == "input_matched.xlsx"
    assert runs[0].matched_count == 7

    fetched = store.get_output_file(run_id)
    assert fetched is not None
    assert fetched[0] == "input_matched.xlsx"
    assert fetched[1] == sample_bytes


def test_user_auth_with_bcrypt(tmp_path: Path) -> None:
    hashed = hash_password("cleantech@123")
    assert hashed != "cleantech@123"
    assert verify_password("cleantech@123", hashed)
    assert not verify_password("wrong-password", hashed)

    db_path = tmp_path / "test_users.db"
    store = DatabaseStore(f"sqlite:///{db_path}")

    assert store.ensure_user("admin", "cleantech@123", role="admin") is True
    assert store.ensure_user("admin", "cleantech@123", role="admin") is False

    assert store.authenticate_user("admin", "cleantech@123") == ("admin", "admin")
    assert store.authenticate_user("admin", "wrong") is None
    assert store.authenticate_user("unknown", "cleantech@123") is None
