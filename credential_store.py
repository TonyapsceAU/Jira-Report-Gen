"""Windows Credential Manager storage for Jira API tokens (per Windows user)."""
import ctypes
import os
from ctypes import wintypes

TARGET = 'Jira Report Generator: Jira API Token'
CRED_TYPE_GENERIC = 1
CRED_PERSIST_LOCAL_MACHINE = 2
ERROR_NOT_FOUND = 1168

class CREDENTIAL_ATTRIBUTEW(ctypes.Structure):
    _fields_ = [('Keyword', wintypes.LPWSTR), ('Flags', wintypes.DWORD),
                ('ValueSize', wintypes.DWORD), ('Value', ctypes.POINTER(ctypes.c_ubyte))]

class CREDENTIALW(ctypes.Structure):
    _fields_ = [('Flags', wintypes.DWORD), ('Type', wintypes.DWORD),
                ('TargetName', wintypes.LPWSTR), ('Comment', wintypes.LPWSTR),
                ('LastWritten', wintypes.FILETIME), ('CredentialBlobSize', wintypes.DWORD),
                ('CredentialBlob', ctypes.POINTER(ctypes.c_ubyte)),
                ('Persist', wintypes.DWORD), ('AttributeCount', wintypes.DWORD),
                ('Attributes', ctypes.POINTER(CREDENTIAL_ATTRIBUTEW)),
                ('TargetAlias', wintypes.LPWSTR), ('UserName', wintypes.LPWSTR)]

def _api():
    if os.name != 'nt':
        raise RuntimeError('Windows Credential Manager is available only on Windows.')
    api = ctypes.WinDLL('Advapi32.dll', use_last_error=True)
    api.CredWriteW.argtypes = [ctypes.POINTER(CREDENTIALW), wintypes.DWORD]
    api.CredWriteW.restype = wintypes.BOOL
    api.CredReadW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                              ctypes.POINTER(ctypes.POINTER(CREDENTIALW))]
    api.CredReadW.restype = wintypes.BOOL
    api.CredFree.argtypes = [ctypes.c_void_p]
    api.CredFree.restype = None
    return api

def save_token(email, token):
    if not email or not token:
        raise ValueError('Jira email and API token are required.')
    api = _api()
    encoded = token.encode('utf-16-le')
    if len(encoded) > 2560:
        raise ValueError('API token exceeds Windows Credential Manager size limit.')
    blob = (ctypes.c_ubyte * len(encoded)).from_buffer_copy(encoded)
    credential = CREDENTIALW()
    credential.Type = CRED_TYPE_GENERIC
    credential.TargetName = TARGET
    credential.UserName = email
    credential.CredentialBlobSize = len(encoded)
    credential.CredentialBlob = ctypes.cast(blob, ctypes.POINTER(ctypes.c_ubyte))
    credential.Persist = CRED_PERSIST_LOCAL_MACHINE
    try:
        if not api.CredWriteW(ctypes.byref(credential), 0):
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        ctypes.memset(ctypes.addressof(blob), 0, ctypes.sizeof(blob))

def load_token():
    api = _api()
    result = ctypes.POINTER(CREDENTIALW)()
    if not api.CredReadW(TARGET, CRED_TYPE_GENERIC, 0, ctypes.byref(result)):
        error = ctypes.get_last_error()
        if error == ERROR_NOT_FOUND:
            return ''
        raise ctypes.WinError(error)
    try:
        cred = result.contents
        if not cred.CredentialBlobSize:
            return ''
        raw = ctypes.string_at(cred.CredentialBlob, cred.CredentialBlobSize)
        return raw.decode('utf-16-le')
    finally:
        api.CredFree(result)
