"""Windows Credential Manager storage for the Jira API token."""
import ctypes
import os
from ctypes import wintypes

TARGET = 'Jira Report Generator: Jira API Token'

class CREDENTIALW(ctypes.Structure):
    _fields_ = [('Flags', wintypes.DWORD), ('Type', wintypes.DWORD),
                ('TargetName', wintypes.LPWSTR), ('Comment', wintypes.LPWSTR),
                ('LastWritten', wintypes.FILETIME), ('CredentialBlobSize', wintypes.DWORD),
                ('CredentialBlob', ctypes.POINTER(ctypes.c_ubyte)),
                ('Persist', wintypes.DWORD), ('AttributeCount', wintypes.DWORD),
                ('Attributes', ctypes.c_void_p), ('TargetAlias', wintypes.LPWSTR),
                ('UserName', wintypes.LPWSTR)]

def _api():
    if os.name != 'nt':
        raise RuntimeError('Windows Credential Manager requires Windows.')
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
    data = token.encode('utf-16-le')
    if len(data) > 2560:
        raise ValueError('API token is too long for Windows Credential Manager.')
    blob = (ctypes.c_ubyte * len(data)).from_buffer_copy(data)
    cred = CREDENTIALW()
    cred.Type = 1
    cred.TargetName = TARGET
    cred.UserName = email
    cred.CredentialBlobSize = len(data)
    cred.CredentialBlob = ctypes.cast(blob, ctypes.POINTER(ctypes.c_ubyte))
    cred.Persist = 2
    try:
        if not api.CredWriteW(ctypes.byref(cred), 0):
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        ctypes.memset(ctypes.addressof(blob), 0, ctypes.sizeof(blob))

def load_token():
    api = _api()
    result = ctypes.POINTER(CREDENTIALW)()
    if not api.CredReadW(TARGET, 1, 0, ctypes.byref(result)):
        error = ctypes.get_last_error()
        if error == 1168:
            return ''
        raise ctypes.WinError(error)
    try:
        cred = result.contents
        return (ctypes.string_at(cred.CredentialBlob, cred.CredentialBlobSize)
                .decode('utf-16-le') if cred.CredentialBlobSize else '')
    finally:
        api.CredFree(result)
