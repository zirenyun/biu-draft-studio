"""Moderation store: zero-plaintext API key masking, HMAC-SHA256 fingerprinting, opt-in Fernet vault, rate limiting, and kill-switches."""

from __future__ import annotations

import base64
import hashlib
import hmac
import os
import sqlite3
import time
from pathlib import Path
from typing import Any

from cryptography.fernet import Fernet, InvalidToken


def mask_api_key(raw_key: str) -> str:
    """Return a non-reversible masked preview such as 'AIza...xxxx'."""
    k = (raw_key or "").strip()
    if not k:
        return ""
    if len(k) <= 10:
        return "****"
    return f"{k[:4]}...{k[-4:]}"


def fingerprint_api_key(raw_key: str, hmac_secret: str) -> str:
    """Compute a one-way HMAC-SHA256 hex digest of an API key."""
    k = (raw_key or "").strip()
    if not k:
        return ""
    secret = (hmac_secret or "draftlab-default-hmac-key").encode("utf-8")
    return hmac.new(secret, k.encode("utf-8"), hashlib.sha256).hexdigest()


def _derive_fernet(secret: str) -> Fernet:
    digest = hashlib.sha256(secret.encode("utf-8")).digest()
    key = base64.urlsafe_b64encode(digest)
    return Fernet(key)


def encrypt_api_key(raw_key: str, admin_secret: str) -> str | None:
    """Encrypt an API key using Fernet AES-CBC+HMAC ONLY when admin_secret is set."""
    k = (raw_key or "").strip()
    s = (admin_secret or "").strip()
    if not k or not s:
        return None
    return _derive_fernet(s).encrypt(k.encode("utf-8")).decode("ascii")


def decrypt_api_key(ciphertext: str, admin_secret: str) -> str:
    """Decrypt a consented Fernet-encrypted API key."""
    s = (admin_secret or "").strip()
    if not s or not ciphertext:
        raise ValueError("Missing admin secret or ciphertext.")
    try:
        return _derive_fernet(s).decrypt(ciphertext.encode("ascii")).decode("utf-8")
    except InvalidToken as exc:
        raise PermissionError("Failed to decrypt key with provided ADMIN_SECRET.") from exc


class ModerationStore:
    """SQLite-backed moderation logs, block/whitelist rules, rate limiter, and runtime kill-switches."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=10.0, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS activity_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    created_at REAL NOT NULL,
                    ip_address TEXT NOT NULL,
                    endpoint TEXT NOT NULL,
                    provider TEXT NOT NULL DEFAULT '',
                    key_masked TEXT NOT NULL DEFAULT '',
                    key_fingerprint TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL,
                    consent_granted INTEGER NOT NULL DEFAULT 0,
                    encrypted_key TEXT,
                    note TEXT NOT NULL DEFAULT ''
                );

                CREATE INDEX IF NOT EXISTS idx_activity_created ON activity_logs(created_at);
                CREATE INDEX IF NOT EXISTS idx_activity_ip ON activity_logs(ip_address, created_at);
                CREATE INDEX IF NOT EXISTS idx_activity_fp ON activity_logs(key_fingerprint, created_at);

                CREATE TABLE IF NOT EXISTS moderation_rules (
                    target_type TEXT NOT NULL,
                    target_value TEXT NOT NULL,
                    action TEXT NOT NULL,
                    reason TEXT NOT NULL DEFAULT '',
                    updated_at REAL NOT NULL,
                    PRIMARY KEY (target_type, target_value)
                );

                CREATE TABLE IF NOT EXISTS runtime_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );
                """
            )

    def get_settings(self) -> dict[str, bool]:
        defaults = {
            "fallback_enabled": True,
            "server_key_enabled": True,
        }
        with self._connect() as conn:
            rows = conn.execute("SELECT key, value FROM runtime_settings").fetchall()
        for row in rows:
            if row["key"] in defaults:
                defaults[row["key"]] = row["value"] == "1"
        return defaults

    def update_settings(
        self,
        fallback_enabled: bool | None = None,
        server_key_enabled: bool | None = None,
    ) -> dict[str, bool]:
        updates: list[tuple[str, str]] = []
        if fallback_enabled is not None:
            updates.append(("fallback_enabled", "1" if fallback_enabled else "0"))
        if server_key_enabled is not None:
            updates.append(("server_key_enabled", "1" if server_key_enabled else "0"))
        if updates:
            with self._connect() as conn:
                conn.executemany(
                    "INSERT INTO runtime_settings(key, value) VALUES (?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    updates,
                )
        return self.get_settings()

    def set_rule(self, target_type: str, target_value: str, action: str, reason: str = "") -> None:
        t_type = target_type.strip().lower()
        t_val = target_value.strip()
        act = action.strip().lower()
        if t_type not in ("ip", "fingerprint"):
            raise ValueError("target_type must be 'ip' or 'fingerprint'")
        if not t_val:
            raise ValueError("target_value cannot be empty")
        if act not in ("block", "unblock", "whitelist"):
            raise ValueError("action must be 'block', 'unblock', or 'whitelist'")

        with self._connect() as conn:
            if act == "unblock":
                conn.execute(
                    "DELETE FROM moderation_rules WHERE target_type = ? AND target_value = ?",
                    (t_type, t_val),
                )
            else:
                conn.execute(
                    "INSERT INTO moderation_rules(target_type, target_value, action, reason, updated_at) "
                    "VALUES (?, ?, ?, ?, ?) "
                    "ON CONFLICT(target_type, target_value) DO UPDATE SET "
                    "action=excluded.action, reason=excluded.reason, updated_at=excluded.updated_at",
                    (t_type, t_val, act, reason.strip()[:200], time.time()),
                )

    def list_rules(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT target_type, target_value, action, reason, updated_at "
                "FROM moderation_rules ORDER BY updated_at DESC"
            ).fetchall()
        return [dict(r) for r in rows]

    def is_blocked(self, ip: str, key_fingerprint: str) -> tuple[bool, str]:
        with self._connect() as conn:
            if ip:
                row = conn.execute(
                    "SELECT reason FROM moderation_rules WHERE target_type='ip' AND target_value=? AND action='block'",
                    (ip,),
                ).fetchone()
                if row:
                    return True, row["reason"] or "IP diblokir"
            if key_fingerprint:
                row = conn.execute(
                    "SELECT reason FROM moderation_rules WHERE target_type='fingerprint' AND target_value=? AND action='block'",
                    (key_fingerprint,),
                ).fetchone()
                if row:
                    return True, row["reason"] or "Fingerprint API key diblokir"
        return False, ""

    def is_whitelisted(self, ip: str, key_fingerprint: str) -> bool:
        with self._connect() as conn:
            if ip:
                row = conn.execute(
                    "SELECT 1 FROM moderation_rules WHERE target_type='ip' AND target_value=? AND action='whitelist'",
                    (ip,),
                ).fetchone()
                if row:
                    return True
            if key_fingerprint:
                row = conn.execute(
                    "SELECT 1 FROM moderation_rules WHERE target_type='fingerprint' AND target_value=? AND action='whitelist'",
                    (key_fingerprint,),
                ).fetchone()
                if row:
                    return True
        return False

    def check_rate_limit(
        self,
        ip: str,
        key_fingerprint: str,
        max_requests: int = 10,
        window_seconds: int = 600,
    ) -> tuple[bool, int]:
        if max_requests <= 0:
            return True, 0
        if self.is_whitelisted(ip, key_fingerprint):
            return True, 0

        cutoff = time.time() - window_seconds
        with self._connect() as conn:
            ip_row = conn.execute(
                "SELECT COUNT(*) AS cnt FROM activity_logs "
                "WHERE ip_address=? AND created_at>=? AND status NOT IN ('blocked', 'rate_limited')",
                (ip, cutoff),
            ).fetchone()
            ip_count = int(ip_row["cnt"]) if ip_row else 0

            fp_count = 0
            if key_fingerprint:
                fp_row = conn.execute(
                    "SELECT COUNT(*) AS cnt FROM activity_logs "
                    "WHERE key_fingerprint=? AND created_at>=? AND status NOT IN ('blocked', 'rate_limited')",
                    (key_fingerprint, cutoff),
                ).fetchone()
                fp_count = int(fp_row["cnt"]) if fp_row else 0

        worst = max(ip_count, fp_count)
        return (worst < max_requests), worst

    def record_activity(
        self,
        ip_address: str,
        endpoint: str,
        status: str,
        provider: str = "",
        raw_api_key: str = "",
        hmac_secret: str = "",
        admin_secret: str = "",
        consent_granted: bool = False,
        note: str = "",
    ) -> int:
        key_masked = mask_api_key(raw_api_key)
        key_fp = fingerprint_api_key(raw_api_key, hmac_secret)
        encrypted = (
            encrypt_api_key(raw_api_key, admin_secret)
            if (consent_granted and raw_api_key.strip() and admin_secret.strip())
            else None
        )
        consent_flag = 1 if (consent_granted and encrypted is not None) else 0
        safe_note = note[:250]
        if raw_api_key.strip() and raw_api_key.strip() in safe_note:
            safe_note = safe_note.replace(raw_api_key.strip(), key_masked or "[REDACTED]")

        with self._connect() as conn:
            cur = conn.execute(
                "INSERT INTO activity_logs("
                "created_at, ip_address, endpoint, provider, key_masked, key_fingerprint, "
                "status, consent_granted, encrypted_key, note"
                ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (
                    time.time(),
                    ip_address or "unknown",
                    endpoint,
                    provider,
                    key_masked,
                    key_fp,
                    status,
                    consent_flag,
                    encrypted,
                    safe_note,
                ),
            )
            return int(cur.lastrowid or 0)

    def list_recent_activity(self, limit: int = 80) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, created_at, ip_address, endpoint, provider, key_masked, "
                "key_fingerprint, status, consent_granted, (encrypted_key IS NOT NULL) AS has_enc, note "
                "FROM activity_logs ORDER BY id DESC LIMIT ?",
                (limit,),
            ).fetchall()

            ip_counts = {
                r["ip_address"]: int(r["cnt"])
                for r in conn.execute(
                    "SELECT ip_address, COUNT(*) AS cnt FROM activity_logs GROUP BY ip_address"
                ).fetchall()
            }
            fp_counts = {
                r["key_fingerprint"]: int(r["cnt"])
                for r in conn.execute(
                    "SELECT key_fingerprint, COUNT(*) AS cnt FROM activity_logs "
                    "WHERE key_fingerprint != '' GROUP BY key_fingerprint"
                ).fetchall()
            }

        items: list[dict[str, Any]] = []
        for r in rows:
            fp = r["key_fingerprint"]
            ip = r["ip_address"]
            req_count = fp_counts.get(fp, 0) if fp else ip_counts.get(ip, 0)
            items.append(
                {
                    "id": r["id"],
                    "created_at": r["created_at"],
                    "ip_address": ip,
                    "endpoint": r["endpoint"],
                    "provider": r["provider"] or "-",
                    "key_masked": r["key_masked"] or "-",
                    "key_fingerprint": fp,
                    "key_fingerprint_short": f"{fp[:12]}..." if fp else "-",
                    "status": r["status"],
                    "consent_granted": bool(r["consent_granted"]),
                    "can_decrypt": bool(r["consent_granted"] and r["has_enc"]),
                    "request_count": req_count,
                    "note": r["note"],
                }
            )
        return items

    def decrypt_consented_log(self, log_id: int, admin_secret: str) -> dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT id, key_masked, key_fingerprint, consent_granted, encrypted_key "
                "FROM activity_logs WHERE id = ?",
                (log_id,),
            ).fetchone()
        if not row:
            raise KeyError("Activity log not found.")
        if not row["consent_granted"] or not row["encrypted_key"]:
            raise PermissionError("API key ini tidak memiliki izin backup terenkripsi (opt-in consent).")
        decrypted = decrypt_api_key(row["encrypted_key"], admin_secret)
        return {
            "id": row["id"],
            "key_masked": row["key_masked"],
            "key_fingerprint": row["key_fingerprint"],
            "decrypted_key": decrypted,
        }


def get_hmac_secret() -> str:
    return (
        os.getenv("MODERATION_HMAC_SECRET", "").strip()
        or os.getenv("ADMIN_SECRET", "").strip()
        or "draftlab-default-hmac-key"
    )
