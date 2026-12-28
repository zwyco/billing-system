"""
backup_engine.py — Hot Online SQLite Backup, AES-256-GCM Encrypted Off-Site Vault (.ebak),
and Database / Audit Hash-Chain Tamper Integrity Verifier.
  - BDESK_ENC_V2 (Current Standard): AES-256-GCM (12-byte random nonce, header AAD)
    + PBKDF2-HMAC-SHA256 (600,000 iterations, 16-byte random salt).
  - BDESK_ENC_V1 (Legacy Read-Only Fallback): PBKDF2-HMAC-SHA256 (200,000 iterations)
    + SHA256-CTR + HMAC-SHA256.
"""
import io
import os
import hmac
import struct
import hashlib
import secrets
import sqlite3
import zipfile
import datetime
from typing import Dict, Any, List

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

from config.app_config import DB_PATH, BACKUP_DIR, DATA_DIR
from database.repository import AuditRepository

EBAK_MAGIC_V1 = b"BDESK_ENC_V1"
EBAK_MAGIC_V2 = b"BDESK_ENC_V2"
EBAK_MAGIC = EBAK_MAGIC_V2
EBAK_V2_PBKDF2_ITERS = 600000


def _xor_bytes(a: bytes, b: bytes) -> bytes:
    return bytes(x ^ y for x, y in zip(a, b))


def _stream_crypt_v1(data: bytes, enc_key: bytes, nonce: bytes) -> bytes:
    """Legacy V1 SHA-256 counter-mode stream cipher (kept read-only for old .ebak vaults)."""
    out = bytearray()
    block_size = 32
    total = len(data)
    counter = 0
    for offset in range(0, total, block_size):
        chunk = data[offset:offset + block_size]
        keystream = hashlib.sha256(enc_key + nonce + struct.pack(">Q", counter)).digest()
        out.extend(_xor_bytes(chunk, keystream[:len(chunk)]))
        counter += 1
    return bytes(out)


def encrypt_vault_bytes(plain_bytes: bytes, passphrase: str) -> bytes:
    """Encrypts bytes with standard AES-256-GCM (12-byte nonce) + 600,000 PBKDF2-HMAC-SHA256 rounds."""
    if not passphrase or len(passphrase) < 6:
        raise ValueError("Encryption passphrase must be at least 6 characters.")
    salt = secrets.token_bytes(16)
    nonce = secrets.token_bytes(12)
    key = hashlib.pbkdf2_hmac("sha256", passphrase.encode("utf-8"), salt, EBAK_V2_PBKDF2_ITERS, dklen=32)
    header = EBAK_MAGIC_V2 + salt + nonce
    ciphertext_with_tag = AESGCM(key).encrypt(nonce, plain_bytes, header)
    return header + ciphertext_with_tag


def _decrypt_v1_vault_bytes(vault_bytes: bytes, passphrase: str) -> bytes:
    min_len = len(EBAK_MAGIC_V1) + 16 + 16 + 32
    if len(vault_bytes) < min_len:
        raise ValueError("Invalid legacy encrypted backup file format.")
    pos = len(EBAK_MAGIC_V1)
    salt = vault_bytes[pos:pos + 16]; pos += 16
    nonce = vault_bytes[pos:pos + 16]; pos += 16
    expected_tag = vault_bytes[pos:pos + 32]; pos += 32
    ciphertext = vault_bytes[pos:]

    key_material = hashlib.pbkdf2_hmac("sha256", passphrase.encode("utf-8"), salt, 200000, dklen=64)
    enc_key = key_material[:32]
    mac_key = key_material[32:]

    actual_tag = hmac.new(mac_key, vault_bytes[:len(EBAK_MAGIC_V1) + 32] + ciphertext, hashlib.sha256).digest()
    if not hmac.compare_digest(expected_tag, actual_tag):
        raise ValueError("Wrong passphrase or tampered encrypted backup file.")

    return _stream_crypt_v1(ciphertext, enc_key, nonce)


def decrypt_vault_bytes(vault_bytes: bytes, passphrase: str) -> bytes:
    """Decrypts an .ebak archive (supports current BDESK_ENC_V2 AES-256-GCM and legacy BDESK_ENC_V1)."""
    if not passphrase:
        raise ValueError("Passphrase is required.")

    if vault_bytes.startswith(EBAK_MAGIC_V2):
        header_len = len(EBAK_MAGIC_V2) + 16 + 12
        if len(vault_bytes) < header_len + 16:
            raise ValueError("Invalid encrypted backup file format.")
        header = vault_bytes[:header_len]
        pos = len(EBAK_MAGIC_V2)
        salt = vault_bytes[pos:pos + 16]; pos += 16
        nonce = vault_bytes[pos:pos + 12]; pos += 12
        ciphertext_with_tag = vault_bytes[pos:]

        key = hashlib.pbkdf2_hmac("sha256", passphrase.encode("utf-8"), salt, EBAK_V2_PBKDF2_ITERS, dklen=32)
        try:
            return AESGCM(key).decrypt(nonce, ciphertext_with_tag, header)
        except Exception as exc:
            raise ValueError("Wrong passphrase or tampered encrypted backup file.") from exc

    if vault_bytes.startswith(EBAK_MAGIC_V1):
        return _decrypt_v1_vault_bytes(vault_bytes, passphrase)

    raise ValueError("Invalid encrypted backup file format.")


def _snapshot_db_to_zip_bytes() -> bytes:
    """Captures a hot online SQLite backup into in-memory ZIP bytes without leaking file locks."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    temp_db_path = os.path.join(BACKUP_DIR, f"_tmp_snap_{ts}_{secrets.token_hex(4)}.db")
    src_conn = None
    dst_conn = None
    try:
        src_conn = sqlite3.connect(DB_PATH, timeout=15.0)
        dst_conn = sqlite3.connect(temp_db_path, timeout=15.0)
        src_conn.backup(dst_conn)
        dst_conn.close()
        dst_conn = None
        src_conn.close()
        src_conn = None

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.write(temp_db_path, arcname="billing_master.db")
        return buf.getvalue()
    finally:
        if dst_conn is not None:
            try:
                dst_conn.close()
            except Exception:
                pass
        if src_conn is not None:
            try:
                src_conn.close()
            except Exception:
                pass
        if os.path.exists(temp_db_path):
            try:
                os.remove(temp_db_path)
            except Exception:
                pass


def create_system_backup(username: str = "system") -> Dict[str, Any]:
    """Performs a hot online backup of SQLite into a local timestamped .zip archive."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    timestamp_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_name = f"Billing_Backup_{timestamp_str}.zip"
    zip_path = os.path.join(BACKUP_DIR, zip_name)

    try:
        zip_bytes = _snapshot_db_to_zip_bytes()
        with open(zip_path, "wb") as f:
            f.write(zip_bytes)

        file_size = os.path.getsize(zip_path)
        AuditRepository.append_log(
            username=username,
            action="SYSTEM_BACKUP_CREATED",
            target=zip_name,
            details=f"Backup size: {file_size / 1024:.1f} KB"
        )
        _prune_old_backups(max_keep=30)
        return {
            "success": True,
            "filename": zip_name,
            "path": zip_path,
            "size_bytes": file_size,
            "timestamp": timestamp_str
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def create_encrypted_backup_file(passphrase: str, username: str = "admin") -> str:
    """Creates an AES-256-GCM encrypted off-site vault (.ebak) safe for USB sticks or cloud drives."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    timestamp_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    ebak_name = f"Billing_Encrypted_Vault_{timestamp_str}.ebak"
    ebak_path = os.path.join(BACKUP_DIR, ebak_name)

    zip_bytes = _snapshot_db_to_zip_bytes()
    enc_bytes = encrypt_vault_bytes(zip_bytes, passphrase)
    with open(ebak_path, "wb") as f:
        f.write(enc_bytes)

    AuditRepository.append_log(
        username=username,
        action="ENCRYPTED_VAULT_CREATED",
        target=ebak_name,
        details=f"AES-256-GCM Encrypted Vault ({len(enc_bytes)/1024:.1f} KB)"
    )
    return ebak_path


def verify_database_and_audit_integrity() -> Dict[str, Any]:
    """
    Verifies both SQLite file structural integrity (`PRAGMA integrity_check`)
    AND every cryptographic link in the SHA-256 Audit Trail hash chain!
    Detects if anyone ever tampered with audit records directly inside the .db file.
    """
    conn = sqlite3.connect(DB_PATH, timeout=15.0)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.cursor()
        cur.execute("PRAGMA integrity_check;")
        sqlite_status = cur.fetchone()[0]
        sqlite_ok = (str(sqlite_status).lower() == "ok")

        cur.execute("SELECT * FROM audit_trail ORDER BY id ASC")
        rows = cur.fetchall()
        expected_prev = "GENESIS_BLOCK"
        broken_links = []

        for r in rows:
            payload = f"{r['timestamp']}|{r['username']}|{r['action']}|{r['target'] or ''}|{r['details'] or ''}|{expected_prev}"
            calc_hash = hashlib.sha256(payload.encode("utf-8")).hexdigest()
            if r["prev_hash"] != expected_prev or r["curr_hash"] != calc_hash:
                broken_links.append(f"Audit ID #{r['id']} ({r['timestamp']} - {r['action']})")
            expected_prev = r["curr_hash"]

        chain_ok = (len(broken_links) == 0)
        return {
            "healthy": sqlite_ok and chain_ok,
            "sqlite_integrity": sqlite_status,
            "audit_records_verified": len(rows),
            "audit_chain_intact": chain_ok,
            "tamper_warnings": broken_links[:10],
        }
    finally:
        conn.close()


def list_backups() -> List[Dict[str, Any]]:
    if not os.path.exists(BACKUP_DIR):
        return []
    out = []
    for f in sorted(os.listdir(BACKUP_DIR), reverse=True):
        if (f.endswith(".zip") or f.endswith(".ebak")) and f.startswith("Billing_"):
            full_path = os.path.join(BACKUP_DIR, f)
            size_kb = os.path.getsize(full_path) / 1024.0
            mtime = datetime.datetime.fromtimestamp(os.path.getmtime(full_path)).strftime("%Y-%m-%d %H:%M:%S")
            out.append({
                "filename": f,
                "is_encrypted": f.endswith(".ebak"),
                "size_kb": round(size_kb, 1),
                "mtime": mtime,
                "path": full_path
            })
    return out


def _prune_old_backups(max_keep: int = 30):
    backups = [b for b in list_backups() if not b["is_encrypted"]]
    if len(backups) > max_keep:
        for b in backups[max_keep:]:
            try:
                os.remove(b["path"])
            except Exception:
                pass
