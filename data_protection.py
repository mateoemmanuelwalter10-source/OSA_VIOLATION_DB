import base64
import binascii
import ctypes
import os
from ctypes import wintypes

from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives.ciphers.aead import AESGCM


_BLOB_MAGIC = b"OSAENC1\x00"
_FIELD_PREFIX = "osaenc1:"
_KEY_LENGTH = 32
_NONCE_LENGTH = 12
_DPAPI_UI_FORBIDDEN = 0x1


def new_master_key() -> bytes:
    return AESGCM.generate_key(bit_length=256)


def encode_master_key(key: bytes) -> str:
    _validate_key(key)
    return base64.urlsafe_b64encode(key).decode("ascii").rstrip("=")


def decode_master_key(value: str) -> bytes:
    try:
        key = base64.urlsafe_b64decode(value.strip() + "=" * (-len(value.strip()) % 4))
    except (ValueError, UnicodeEncodeError) as error:
        raise ValueError("Enter the valid master key for this database.") from error
    _validate_key(key)
    return key


def encrypt_blob(key: bytes, plaintext: bytes, associated_data: bytes) -> bytes:
    _validate_key(key)
    nonce = os.urandom(_NONCE_LENGTH)
    return _BLOB_MAGIC + nonce + AESGCM(key).encrypt(nonce, plaintext, associated_data)


def is_encrypted_blob(blob: bytes) -> bool:
    return blob.startswith(_BLOB_MAGIC)


def decrypt_blob(key: bytes, blob: bytes, associated_data: bytes) -> bytes:
    _validate_key(key)
    if not blob.startswith(_BLOB_MAGIC):
        raise ValueError("Encrypted data has an unrecognized format.")
    nonce_start = len(_BLOB_MAGIC)
    nonce_end = nonce_start + _NONCE_LENGTH
    if len(blob) <= nonce_end:
        raise ValueError("Encrypted data is incomplete.")
    try:
        return AESGCM(key).decrypt(
            blob[nonce_start:nonce_end],
            blob[nonce_end:],
            associated_data,
        )
    except InvalidTag as error:
        raise ValueError("The master key is incorrect or encrypted data is damaged.") from error


def encrypt_text_field(key: bytes, value: str, associated_data: bytes) -> str:
    if not value:
        return value
    if value.startswith(_FIELD_PREFIX):
        return value
    encrypted = encrypt_blob(key, value.encode("utf-8"), associated_data)
    return _FIELD_PREFIX + base64.urlsafe_b64encode(encrypted).decode("ascii")


def is_encrypted_text_field(value: str) -> bool:
    return value.startswith(_FIELD_PREFIX)


def decrypt_text_field(key: bytes, value: str, associated_data: bytes) -> str:
    if not value.startswith(_FIELD_PREFIX):
        return value
    encoded = value[len(_FIELD_PREFIX):]
    try:
        encrypted = base64.urlsafe_b64decode(encoded.encode("ascii"))
        return decrypt_blob(key, encrypted, associated_data).decode("utf-8")
    except (
        ValueError,
        binascii.Error,
        UnicodeEncodeError,
        UnicodeDecodeError,
    ) as error:
        raise ValueError("The master key is incorrect or encrypted student data is damaged.") from error


def protect_key_for_current_windows_user(key: bytes) -> bytes:
    if os.name != "nt":
        raise OSError("Windows DPAPI is required to register this installation.")
    _validate_key(key)
    return _dpapi_transform(key, protect=True)


def unprotect_key_for_current_windows_user(blob: bytes) -> bytes:
    if os.name != "nt":
        raise OSError("Windows DPAPI is required to register this installation.")
    key = _dpapi_transform(blob, protect=False)
    _validate_key(key)
    return key


def _validate_key(key: bytes) -> None:
    if len(key) != _KEY_LENGTH:
        raise ValueError("The master key must contain 32 bytes.")


class _DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_ubyte)),
    ]


def _dpapi_transform(value: bytes, *, protect: bool) -> bytes:
    buffer = ctypes.create_string_buffer(value)
    input_blob = _DataBlob(
        len(value),
        ctypes.cast(buffer, ctypes.POINTER(ctypes.c_ubyte)),
    )
    output_blob = _DataBlob()
    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    if protect:
        transform = crypt32.CryptProtectData
        transform.argtypes = (
            ctypes.POINTER(_DataBlob),
            wintypes.LPCWSTR,
            ctypes.POINTER(_DataBlob),
            ctypes.c_void_p,
            ctypes.c_void_p,
            wintypes.DWORD,
            ctypes.POINTER(_DataBlob),
        )
        transform.restype = wintypes.BOOL
        succeeded = transform(
            ctypes.byref(input_blob),
            "OSA local database key",
            None,
            None,
            None,
            _DPAPI_UI_FORBIDDEN,
            ctypes.byref(output_blob),
        )
        description = None
    else:
        description = wintypes.LPWSTR()
        transform = crypt32.CryptUnprotectData
        transform.argtypes = (
            ctypes.POINTER(_DataBlob),
            ctypes.POINTER(wintypes.LPWSTR),
            ctypes.POINTER(_DataBlob),
            ctypes.c_void_p,
            ctypes.c_void_p,
            wintypes.DWORD,
            ctypes.POINTER(_DataBlob),
        )
        transform.restype = wintypes.BOOL
        succeeded = transform(
            ctypes.byref(input_blob),
            ctypes.byref(description),
            None,
            None,
            None,
            _DPAPI_UI_FORBIDDEN,
            ctypes.byref(output_blob),
        )
    if not succeeded:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        return ctypes.string_at(output_blob.pbData, output_blob.cbData)
    finally:
        kernel32.LocalFree.argtypes = (ctypes.c_void_p,)
        kernel32.LocalFree.restype = ctypes.c_void_p
        kernel32.LocalFree(output_blob.pbData)
        if description:
            kernel32.LocalFree(description)
