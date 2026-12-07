import io
import logging
import os
import socket

from django.conf import settings


logger = logging.getLogger(__name__)


def _ensure_sftp_dir(sftp_client, remote_dir):
    """Create remote_dir recursively if it does not already exist."""
    if not remote_dir or remote_dir == "/":
        return
    parts = [p for p in remote_dir.strip("/").split("/") if p]
    current = ""
    prefix = "/" if remote_dir.startswith("/") else ""
    for part in parts:
        current = f"{prefix}{part}" if not current else f"{current}/{part}"
        try:
            sftp_client.stat(current)
        except IOError:
            sftp_client.mkdir(current)


def _load_sftp_pkey(paramiko_mod, key_path):
    """Try common SSH key types (RSA, Ed25519, ECDSA)."""
    for key_cls in (paramiko_mod.RSAKey, paramiko_mod.Ed25519Key, paramiko_mod.ECDSAKey):
        try:
            return key_cls.from_private_key_file(key_path)
        except Exception:
            continue
    raise ValueError(f"Unsupported or unreadable SSH private key: {key_path}")


def upload_to_gameft_sftp(files, clean_label, date_part):
    """
    Upload generated TRC CSV files to the GameFT SFTP server after deleting
    older same-day files for the same product (matching /Input behavior).

    Args:
        files: list of (filename, content) tuples
        clean_label: sanitized product label (e.g. 'Bulk_TD_Callable')
        date_part: YYYYMMDD string from eff_stamp()
    """
    if not getattr(settings, "GAMEFT_SFTP_ENABLED", False):
        logger.info("[GAMEFT SFTP] Disabled in settings. Skipping upload.")
        return False

    try:
        import paramiko
    except ImportError:
        logger.error("[GAMEFT SFTP ERROR] paramiko is not installed. Run: pip install paramiko")
        return False

    host = getattr(settings, "GAMEFT_SFTP_HOST", "").strip()
    port = int(getattr(settings, "GAMEFT_SFTP_PORT", 22))
    user = getattr(settings, "GAMEFT_SFTP_USER", "").strip()
    password = getattr(settings, "GAMEFT_SFTP_PASSWORD", "").strip()
    key_path = getattr(settings, "GAMEFT_SFTP_KEY_PATH", "").strip()
    remote_dir = getattr(settings, "GAMEFT_SFTP_REMOTE_DIR", "/").strip().rstrip("/") or "/"

    if not host or not user or (not password and not key_path):
        logger.error("[GAMEFT SFTP ERROR] Missing host, user, or credentials in settings.")
        return False

    ssh_client = None
    sftp_client = None

    try:
        logger.info("[GAMEFT SFTP] Connecting to %s:%s as '%s'...", host, port, user)
        ssh_client = paramiko.SSHClient()
        ssh_client.set_missing_host_key_policy(paramiko.AutoAddPolicy())

        pkey = _load_sftp_pkey(paramiko, key_path) if (key_path and os.path.isfile(key_path)) else None

        ssh_client.connect(
            hostname=host,
            port=port,
            username=user,
            password=password if not pkey else None,
            pkey=pkey,
            timeout=15,
            banner_timeout=30,
        )

        sftp_client = ssh_client.open_sftp()
        _ensure_sftp_dir(sftp_client, remote_dir)

        # Delete ONLY same-day old files for THIS specific product (same logic as /Input)
        for existing_file in sftp_client.listdir(remote_dir):
            is_same_product = (
                existing_file.startswith(f"{clean_label}_rates_")
                or existing_file.startswith(f"{clean_label}_Nominal_Monthly_Rates_")
            )
            if is_same_product and f"_{date_part}_" in existing_file:
                old_remote_path = f"{remote_dir}/{existing_file}" if remote_dir != "/" else f"/{existing_file}"
                try:
                    sftp_client.remove(old_remote_path)
                    logger.info("[GAMEFT SFTP REPLACE] Removed same-day old file: %s", old_remote_path)
                except Exception as rm_err:
                    logger.warning("[GAMEFT SFTP] Could not remove %s: %s", old_remote_path, rm_err)

        # Upload new files
        for filename, file_content in files:
            if isinstance(file_content, bytes):
                file_bytes = file_content
            else:
                file_bytes = str(file_content).encode("utf-8")

            remote_file_path = f"{remote_dir}/{filename}" if remote_dir != "/" else f"/{filename}"
            with io.BytesIO(file_bytes) as fl:
                sftp_client.putfo(fl, remote_file_path)

            logger.info("[GAMEFT SFTP SUCCESS] Uploaded %s to %s:%s", filename, host, remote_file_path)

        return True

    except paramiko.AuthenticationException as auth_err:
        logger.error("[GAMEFT SFTP ERROR] Authentication failed for %s: %s", user, auth_err)
        return False
    except (socket.timeout, TimeoutError) as to_err:
        logger.error("[GAMEFT SFTP ERROR] Connection timed out to %s:%s: %s", host, port, to_err)
        return False
    except Exception as exc:
        logger.exception("[GAMEFT SFTP ERROR] Upload failed: %s", exc)
        return False
    finally:
        for client in (sftp_client, ssh_client):
            if client:
                try:
                    client.close()
                except Exception:
                    pass

