import os
import sys
import base64
import ctypes
from pathlib import Path

if sys.platform == "win32":
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [('cbData', wintypes.DWORD), ('pbData', ctypes.POINTER(ctypes.c_char))]

# Sensitive keys to encrypt in .env
SENSITIVE_KEYS = {
    "M365_CLIENT_SECRET",
    "ONPREM_ADMIN_PASSWORD"
}

def is_sensitive_key(k: str) -> bool:
    """Checks if an environment variable key holds sensitive secrets requiring encryption."""
    return (
        k in SENSITIVE_KEYS or
        k.startswith("M365_CLIENT_SECRET") or
        k.endswith("_SECRET") or
        k.endswith("_PASSWORD")
    )

class SecretVault:
    """
    Cross-platform secret protection for .env files.
    - Windows: uses native Windows DPAPI (CryptProtectData -> ENC:DPAPI:<base64>).
    - Linux / macOS: uses Fernet symmetric encryption (ENC:FERNET:<token>) with a
      user-only (0600) key stored at ~/.exchange_migrator_key.
    - Backward-compatible: plaintext strings are read normally if not yet encrypted.
    """

    PREFIX = "ENC:DPAPI:"
    FERNET_PREFIX = "ENC:FERNET:"
    KEY_PATH = Path.home() / ".exchange_migrator_key"

    @classmethod
    def _is_encrypted(cls, val: str) -> bool:
        return bool(val) and (val.startswith(cls.PREFIX) or val.startswith(cls.FERNET_PREFIX))

    @classmethod
    def _get_fernet(cls):
        from cryptography.fernet import Fernet
        if cls.KEY_PATH.exists():
            key = cls.KEY_PATH.read_bytes().strip()
        else:
            key = Fernet.generate_key()
            cls.KEY_PATH.write_bytes(key)
            try:
                os.chmod(cls.KEY_PATH, 0o600)
            except OSError:
                pass
        return Fernet(key)

    @staticmethod
    def encrypt_string(plain_text: str) -> str:
        """Encrypts a string using Windows DPAPI (Windows) or Fernet (Linux/macOS)."""
        if not plain_text or SecretVault._is_encrypted(plain_text):
            return plain_text

        if sys.platform != "win32":
            token = SecretVault._get_fernet().encrypt(plain_text.encode('utf-8')).decode('ascii')
            return f"{SecretVault.FERNET_PREFIX}{token}"

        data = plain_text.encode('utf-8')
        blob_in = DATA_BLOB(len(data), ctypes.cast(ctypes.create_string_buffer(data), ctypes.POINTER(ctypes.c_char)))
        blob_out = DATA_BLOB()

        # CryptProtectData: flags=0 (bound to current Windows user)
        success = ctypes.windll.crypt32.CryptProtectData(
            ctypes.byref(blob_in),
            "MigratorSecret",
            None,
            None,
            None,
            0,
            ctypes.byref(blob_out)
        )
        if not success:
            raise RuntimeError("Windows DPAPI encryption failed (CryptProtectData).")

        cipher_bytes = ctypes.string_at(blob_out.pbData, blob_out.cbData)
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)
        b64_str = base64.b64encode(cipher_bytes).decode('ascii')
        return f"{SecretVault.PREFIX}{b64_str}"

    @staticmethod
    def decrypt_string(encrypted_token: str) -> str:
        """Decrypts a DPAPI or Fernet-armored token back to plaintext."""
        if not encrypted_token:
            return encrypted_token

        if encrypted_token.startswith(SecretVault.FERNET_PREFIX):
            token = encrypted_token[len(SecretVault.FERNET_PREFIX):].strip()
            return SecretVault._get_fernet().decrypt(token.encode('ascii')).decode('utf-8')

        if not encrypted_token.startswith(SecretVault.PREFIX):
            return encrypted_token

        if sys.platform != "win32":
            raise RuntimeError("ENC:DPAPI: tokens can only be decrypted on Windows. Use plaintext or --encrypt-env on Linux.")

        b64_cipher = encrypted_token[len(SecretVault.PREFIX):].strip()
        cipher_bytes = base64.b64decode(b64_cipher.encode('ascii'))

        blob_in = DATA_BLOB(len(cipher_bytes), ctypes.cast(ctypes.create_string_buffer(cipher_bytes), ctypes.POINTER(ctypes.c_char)))
        blob_out = DATA_BLOB()

        success = ctypes.windll.crypt32.CryptUnprotectData(
            ctypes.byref(blob_in),
            None,
            None,
            None,
            None,
            0,
            ctypes.byref(blob_out)
        )
        if not success:
            raise RuntimeError("Windows DPAPI decryption failed (CryptUnprotectData). Ensure you are logged into the same Windows user account.")

        plain_bytes = ctypes.string_at(blob_out.pbData, blob_out.cbData)
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)
        return plain_bytes.decode('utf-8')

    @classmethod
    def encrypt_env_file(cls, env_path: Path = None) -> list:
        """Encrypts all sensitive plaintext secrets in .env in-place."""
        target_path = env_path or (Path(__file__).resolve().parent.parent / ".env")
        if not target_path.exists():
            raise FileNotFoundError(f".env file not found at: {target_path}")

        lines = target_path.read_text(encoding='utf-8').splitlines()
        new_lines = []
        encrypted_keys = []

        for line in lines:
            stripped = line.strip()
            if stripped and not stripped.startswith('#') and '=' in line:
                k, v = line.split('=', 1)
                key = k.strip()
                val = v.strip().strip("'\"")
                if is_sensitive_key(key):
                    if not cls._is_encrypted(val) and val:
                        encrypted_val = cls.encrypt_string(val)
                        new_lines.append(f"{key}={encrypted_val}")
                        encrypted_keys.append(key)
                        continue
            new_lines.append(line)

        target_path.write_text("\n".join(new_lines) + "\n", encoding='utf-8')
        return encrypted_keys

    @classmethod
    def decrypt_env_file(cls, env_path: Path = None) -> list:
        """Decrypts encrypted tokens in .env back to plaintext in-place."""
        target_path = env_path or (Path(__file__).resolve().parent.parent / ".env")
        if not target_path.exists():
            raise FileNotFoundError(f".env file not found at: {target_path}")

        lines = target_path.read_text(encoding='utf-8').splitlines()
        new_lines = []
        decrypted_keys = []

        for line in lines:
            stripped = line.strip()
            if stripped and not stripped.startswith('#') and '=' in line:
                k, v = line.split('=', 1)
                key = k.strip()
                val = v.strip().strip("'\"")
                if is_sensitive_key(key) and cls._is_encrypted(val):
                    decrypted_val = cls.decrypt_string(val)
                    new_lines.append(f"{key}={decrypted_val}")
                    decrypted_keys.append(key)
                    continue
            new_lines.append(line)

        target_path.write_text("\n".join(new_lines) + "\n", encoding='utf-8')
        return decrypted_keys
