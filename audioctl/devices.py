# audioctl/devices.py
#
# Low-level Windows audio engine (COM + registry)
# -----------------------------------------------
# This module contains the Windows-specific implementation behind the CLI/GUI.
# The CLI (audioctl/cli.py) is intentionally thin; it calls into this module for:
#   - Endpoint enumeration (Render/Playback and Capture/Recording)
#   - Setting default endpoints via PolicyConfig (SetDefaultEndpoint)
#   - Volume/mute via IAudioEndpointVolume (IAudioEndpointVolume::Set*/Get*)
#   - "Listen to this device" toggle:
#       * enable flag via endpoint IPropertyStore
#       * routing target via registry (HKLM Properties value; often requires admin)
#   - SysFX/Enhancements helpers used for diagnostics and learn workflows:
#       * read/write Disable_SysFx via PolicyConfigFx (COM) and PropertyStore
#       * registry snapshot/diff helpers under MMDevices for discovery
#
# Stability principles (why this code looks "defensive"):
#   1) Per-call COM initialization:
#      Every public helper enters _com_context(), which initializes COM on the current
#      thread and uninitializes it when the last nested call exits. This keeps COM
#      lifetime local and avoids long-lived apartment state in the GUI process.
#   2) Avoid long-lived COM singletons:
#      COM interfaces are apartment/thread-affine. Keeping singletons alive across GUI
#      operations interacts badly with comtypes finalizers and GC timing (Release on
#      unexpected threads), which can cause intermittent access violations.
#   3) Cache interface *definitions* (not instances):
#      Creating ctypes/comtypes vtable structures (COMMETHOD/CFUNCTYPE) repeatedly at
#      runtime can trigger GC at unsafe moments. We define and cache the interface class
#      definitions once and reuse them to reduce GC-sensitive construction.

import re
import time
import warnings
import ctypes
import winreg
from ctypes import POINTER, byref, wintypes

# Import compat BEFORE comtypes/pycaw
# compat.py installs small comtypes shims and forces import of comtypes post_coinit
# modules for PyInstaller bundling stability.
from .compat import (
    E_RENDER, E_CAPTURE,
    E_CONSOLE, E_MULTIMEDIA, E_COMMUNICATIONS,
    ROLES, DEVICE_STATE_ACTIVE, DEVICE_STATE_ALL, DEVICE_STATES,
    STGM_READ, STGM_WRITE, _guid_from_parts,
)
from comtypes import CLSCTX_ALL, CoCreateInstance, GUID, IUnknown, COMMETHOD, HRESULT
from pycaw.pycaw import AudioUtilities, IAudioEndpointVolume, IMMDeviceEnumerator
from pycaw.constants import CLSID_MMDeviceEnumerator
from .logging_setup import _log, _log_exc, _dbg

# Removed: from .vendor_db import ...
import comtypes.automation as automation
import copy
import threading
import comtypes
_com_tls = threading.local()

def _com_enter():
    # Thread-local COM reference count:
    # - Many helpers call other helpers. Nested calls should not repeatedly call
    #   CoInitialize/CoUninitialize because uninitializing early can invalidate
    #   COM objects still in use by inner frames.
    # - We track a per-thread counter and only CoInitialize on the first entry.
    #
    # We intentionally swallow exceptions here: COM init is best-effort and callers
    # determine success based on the actual operation result.
    try:
        cnt = getattr(_com_tls, "count", 0)
        if cnt == 0:
            comtypes.CoInitialize()
        _com_tls.count = cnt + 1
    except Exception:
        pass

def _com_exit():
    # Symmetric to _com_enter:
    # - Decrement thread-local counter
    # - Only call CoUninitialize when the last nested caller exits
    #
    # Exceptions are swallowed because COM teardown failure should not crash the
    # process; it typically just means cleanup is best-effort at that point.
    try:
        cnt = getattr(_com_tls, "count", 0) - 1
        if cnt <= 0:
            _com_tls.count = 0
            try:
                comtypes.CoUninitialize()
            except Exception:
                pass
        else:
            _com_tls.count = cnt
    except Exception:
        pass
from contextlib import contextmanager
@contextmanager

def _com_context():
    # Context manager wrapper so all call sites use the same COM lifecycle logic.
    _com_enter()
    try:
        yield
    finally:
        _com_exit()
# --- Cached PolicyConfigFx interface definitions (define once at import time) ---
# PolicyConfigFx is used to access endpoint properties with the bFxStore flag
# (required for reading/writing SysFX state on some Windows builds).
#
# Why we define it here instead of importing from pycaw:
#   - pycaw versions vary; some do not ship the Fx variant or the exact method signatures.
#   - We need the bFxStore argument for GetPropertyValue/SetPropertyValue when probing
#     enhancements state (Disable_SysFx).
#
# Why we cache these definitions at import time:
#   - Defining comtypes interfaces involves creating ctypes function prototypes
#     (COMMETHOD) and structures. Doing that repeatedly at runtime can trigger GC
#     at unsafe times and has historically caused access violations during shutdown.
_POLICY_CONFIG_FX_DEFS = None

def _init_policyconfig_fx_defs_once():
    global _POLICY_CONFIG_FX_DEFS
    if _POLICY_CONFIG_FX_DEFS is not None:
        return
    # PROPERTYKEY is the standard Windows pair (fmtid GUID + pid integer).
    # It identifies a property within a property store.
    class PROPERTYKEY(ctypes.Structure):
        _fields_ = (("fmtid", GUID), ("pid", wintypes.DWORD))
    # Prefer comtypes.automation PROPVARIANT. Some comtypes builds expose it under
    # tagPROPVARIANT. If neither exist, we fall back to a minimal union/struct shape
    # sufficient for bool/UI2/UI4/LPWSTR usage in this file.
    try:
        PROPVARIANT = getattr(automation, "PROPVARIANT", getattr(automation, "tagPROPVARIANT"))
    except Exception:
        class _PVU(ctypes.Union):
            _fields_ = [
                ("boolVal", ctypes.c_short),
                ("uiVal", ctypes.c_ushort),
                ("ulVal", ctypes.c_ulong),
                ("pwszVal", ctypes.c_wchar_p),
                # Full PROPVARIANT size (24 bytes on x64): Windows copies a whole
                # PROPVARIANT into the [out] buffer.
                ("_pad", ctypes.c_ubyte * 16),
            ]
        class PROPVARIANT(ctypes.Structure):
            _anonymous_ = ("data",)
            _fields_ = [
                ("vt", ctypes.c_ushort),
                ("wReserved1", ctypes.c_ushort),
                ("wReserved2", ctypes.c_ushort),
                ("wReserved3", ctypes.c_ushort),
                ("data", _PVU),
            ]
    # IID/CLSID notes:
    # - IID identifies the COM interface (IPolicyConfigFx).
    # - CLSID identifies the COM class used to instantiate the client.
    # We do not embed raw GUID literals directly in some cases; _guid_from_parts()
    # exists to reduce literal scanning/embedding.
    _IID_PolicyConfig = GUID(_guid_from_parts("F8679F50", "-850A-41CF-", "9C72-", "430F290290C8"))
    class IPolicyConfigFx(IUnknown):
        _iid_ = _IID_PolicyConfig
        _methods_ = (
            COMMETHOD([], HRESULT, 'GetMixFormat',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['out'], POINTER(ctypes.c_void_p), 'ppFormat')),
            COMMETHOD([], HRESULT, 'GetDeviceFormat',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], wintypes.BOOL, 'bDefault'),
                      (['out'], POINTER(ctypes.c_void_p), 'ppFormat')),
            # ResetDeviceFormat must be declared even though it is unused: without it
            # every later method is called through the wrong vtable slot.
            COMMETHOD([], HRESULT, 'ResetDeviceFormat',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId')),
            COMMETHOD([], HRESULT, 'SetDeviceFormat',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], ctypes.c_void_p, 'pEndpointFormat'),
                      (['in'], ctypes.c_void_p, 'mixFormat')),
            COMMETHOD([], HRESULT, 'GetProcessingPeriod',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], wintypes.BOOL, 'bDefault'),
                      (['out'], POINTER(ctypes.c_longlong), 'pmftDefaultPeriod'),
                      (['out'], POINTER(ctypes.c_longlong), 'pmftMinimumPeriod')),
            COMMETHOD([], HRESULT, 'SetProcessingPeriod',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], POINTER(ctypes.c_longlong), 'pmftPeriod')),
            COMMETHOD([], HRESULT, 'GetShareMode',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['out'], POINTER(ctypes.c_void_p), 'pMode')),
            COMMETHOD([], HRESULT, 'SetShareMode',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], ctypes.c_void_p, 'mode')),
            # NOTE: bFxStore variants we need:
            # - Some systems store Disable_SysFx under an "FX store" and require bFxStore=True.
            COMMETHOD([], HRESULT, 'GetPropertyValue',
                      (['in'], wintypes.LPCWSTR, 'pszDeviceName'),
                      (['in'], wintypes.BOOL, 'bFxStore'),
                      (['in'], POINTER(PROPERTYKEY), 'pKey'),
                      (['out'], POINTER(PROPVARIANT), 'pv')),
            COMMETHOD([], HRESULT, 'SetPropertyValue',
                      (['in'], wintypes.LPCWSTR, 'pszDeviceName'),
                      (['in'], wintypes.BOOL, 'bFxStore'),
                      (['in'], POINTER(PROPERTYKEY), 'pKey'),
                      (['in'], POINTER(PROPVARIANT), 'pv')),
            COMMETHOD([], HRESULT, 'SetDefaultEndpoint',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], wintypes.DWORD, 'role')),
            COMMETHOD([], HRESULT, 'SetEndpointVisibility',
                      (['in'], wintypes.LPCWSTR, 'wszDeviceId'),
                      (['in'], wintypes.BOOL, 'bVisible')),
        )
    CLSID_PolicyConfigClient = GUID(_guid_from_parts("870AF99C", "-171D-4F9E-", "AF0D-", "E63DF40C2BC9"))
    _POLICY_CONFIG_FX_DEFS = (IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT)
    
# Initialize once at import time (definition caching; no COM instance created here).
_init_policyconfig_fx_defs_once()

def _define_policyconfig_fx_interfaces():
    # Backward-compatible helper that now just returns the cached defs.
    _init_policyconfig_fx_defs_once()
    return _POLICY_CONFIG_FX_DEFS
# Global cache for PropertyStore interface definitions to avoid GC-related COM crashes
_PROPERTY_STORE_INTERFACES_CACHE = None

def _short_settle(sec=0.15):
    # Small helper for "let Windows/driver settle" delays during learn/discovery.
    try:
        time.sleep(float(sec))
    except Exception:
        pass

def _reemit_non_error_stderr(buf_text: str):
    """
    Re-emit only non-error lines (e.g., INFO) from captured stderr.
    Suppresses lines starting with 'ERROR:' (ignoring leading whitespace).
    Used by CLI when we capture stderr from COM-heavy calls:
      - Users still see useful INFO/WARNING output,
      - but we avoid duplicating error framing when we already print our own ERROR line.
    """
    try:
        import sys
        for line in buf_text.splitlines(True):
            if not line.lstrip().lower().startswith("error:"):
                sys.stderr.write(line)
    except Exception:
        pass

def _extract_endpoint_guid_from_device_id(device_id: str):
    """
    Extract the endpoint GUID (with braces) from a device id like:
      "{0.0.1.00000000}.{83a9be54-901e-4429-993b-c9088e3028a0}"
    Returns "{83a9be54-901e-4429-993b-c9088e3028a0}" or None.
    """
    try:
        # Use raw string literal for regex pattern to avoid SyntaxWarning
        m = re.search(r'\.\{([0-9A-Fa-f-]+)\}$', device_id)
        if not m:
            return None
        return "{" + m.group(1) + "}"
    except Exception:
        return None

def set_listen_to_device_ps(capture_device_id, enable, render_device_id=None):
    """
    Enable/disable 'Listen to this device'.
    Both values are first written through IPolicyConfig::SetPropertyValue, the call the
    Sound control panel uses, so Windows announces the change and an open Listen tab
    updates. If that call fails, the older paths run as before: IPropertyStore for the
    enable flag and the registry for the playback target (HKLM write requires Admin).
    Key details:
      - The "Listen enabled" checkbox is stored as a PropertyStore boolean:
          PROPERTYKEY fmtid "{24dbb0fc-9311-4b3d-9cf0-18ff155639d4}", pid 1
      - The playback routing target is stored as a REG_SZ under HKLM (driver/Windows expects this):
          key: SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\MMDevices\\Audio\\Capture\\{guid}\\Properties
          value: "{24dbb0fc-9311-4b3d-9cf0-18ff155639d4},0"
        Writes here often require Administrator privileges.
    render_device_id semantics:
      - None: do not change the routing target (preserve current selection)
      - "":  set to "Default Playback Device" (empty string is the Windows marker)
      - "<id>": route to the specified Render endpoint ID
    Return semantics:
      - Returns True if the PropertyStore enable write succeeded (authoritative).
      - Routing write is best-effort; failures are emitted as WARNING but do not fail the call.
    """
    with _com_context():
        import sys, gc
        # Get cached interface definitions (vtables are cached to avoid GC-sensitive redefinition).
        interfaces = _get_property_store_interfaces()
        PROPVARIANT = interfaces["PROPVARIANT"]
        PROPERTYKEY = interfaces["PROPERTYKEY"]
        IPropertyStoreRaw = interfaces["IPropertyStoreRaw"]
        PIPS = interfaces["PIPS"]
        VT_BOOL = interfaces["VT_BOOL"]
        HRESULT_T = interfaces["HRESULT_T"]
        VARIANT_TRUE = interfaces["VARIANT_TRUE"]
        VARIANT_FALSE = interfaces["VARIANT_FALSE"]
        
        def _hrx(hr): return f"0x{ctypes.c_uint(hr).value:08X}"
        
        def _raw_ptr(p): return ctypes.cast(p, ctypes.c_void_p).value
        propsys = ctypes.OleDLL("propsys.dll")
        ole32 = ctypes.OleDLL("ole32.dll")
        have_helpers = True
        try:
            InitPropVariantFromBoolean = propsys.InitPropVariantFromBoolean
            InitPropVariantFromBoolean.restype = HRESULT_T
            InitPropVariantFromBoolean.argtypes = (wintypes.BOOL, POINTER(PROPVARIANT))
        except (AttributeError, OSError):
            # Some Windows builds don't expose the helper in propsys.dll; in that case
            # we manually construct the PROPVARIANT (vt=VT_BOOL, boolVal=VARIANT_TRUE/FALSE).
            have_helpers = False
        PropVariantClear = ole32.PropVariantClear
        PropVariantClear.restype = HRESULT_T
        PropVariantClear.argtypes = (POINTER(PROPVARIANT),)
        
        def _pv_from_bool_local(value: bool):
            pv = PROPVARIANT()
            if have_helpers:
                hr = InitPropVariantFromBoolean(VARIANT_TRUE if value else VARIANT_FALSE, byref(pv))
                if hr != 0:
                    raise OSError(f"InitPropVariantFromBoolean failed: {_hrx(hr)}")
            else:
                pv.vt = VT_BOOL
                try:
                    pv.boolVal = VARIANT_TRUE if value else VARIANT_FALSE
                except AttributeError:
                    pass
            return pv
        PKEY_LISTEN_ENABLE = PROPERTYKEY(GUID("{24dbb0fc-9311-4b3d-9cf0-18ff155639d4}"), 1)
        pv_enable = None
        try:
            live_enable_ok = _policy_config_set_value(
                capture_device_id, False, _LISTEN_FMTID, 1,
                (_LIVE_VT_BOOL, b"\xff\xff" if enable else b"\x00\x00"))
            pv_enable = _pv_from_bool_local(bool(enable))
            # GC guard around raw vtable calls:
            # We disable the Python GC to prevent comtypes finalizers (__del__ -> Release)
            # from running while we hold raw COM interface pointers. This is a defensive
            # measure against intermittent access violations.
            if not live_enable_ok:
                gc_was_enabled = gc.isenabled()
                if gc_was_enabled:
                    gc.disable()
                # Fallback (live write failed): previous IPropertyStore path, unchanged.
                try:
                    enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator, clsctx=CLSCTX_ALL)
                    dev = enumerator.GetDevice(capture_device_id)
                    ps_unknown = dev.OpenPropertyStore(STGM_WRITE)
                    ps_ptr_val = _raw_ptr(ps_unknown)
                    if not ps_ptr_val:
                        raise OSError("OpenPropertyStore returned null pointer for IPropertyStore.")
                    ps_iface = ctypes.cast(ctypes.c_void_p(ps_ptr_val), PIPS)
                    hr = ps_iface.contents.lpVtbl.contents.SetValue(ps_iface, byref(PKEY_LISTEN_ENABLE), byref(pv_enable))
                    if hr != 0:
                        raise OSError(f"IPropertyStore::SetValue(enable) failed: {_hrx(hr)}")
                    hr = ps_iface.contents.lpVtbl.contents.Commit(ps_iface)
                    if hr != 0:
                        raise OSError(f"IPropertyStore::Commit failed: {_hrx(hr)}")
                finally:
                    if gc_was_enabled:
                        gc.enable()
            # Set playback target. First through IPolicyConfig (Windows announces the
            # change); if that fails, via registry as before. The registry write is
            # best-effort and may require admin if the driver stores this in HKLM.
            live_target_ok = False
            if render_device_id is not None:
                live_target_ok = _policy_config_set_value(
                    capture_device_id, False, _LISTEN_FMTID, 0,
                    (_LIVE_VT_LPWSTR, render_device_id if render_device_id else ""))
            if render_device_id is not None and not live_target_ok:
                guid = _extract_endpoint_guid_from_device_id(capture_device_id)
                if guid:
                    key_path = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\Capture\{guid}\Properties"
                    value_name = "{24dbb0fc-9311-4b3d-9cf0-18ff155639d4},0"
                    target_value = render_device_id if render_device_id else ""
                    try:
                        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_SET_VALUE)
                        try:
                            winreg.SetValueEx(key, value_name, 0, winreg.REG_SZ, target_value)
                        finally:
                            winreg.CloseKey(key)
                    except OSError as e:
                        print(f"WARNING: Failed to set playback target (requires Admin): {e}", file=sys.stderr)
            return True
        except Exception as e:
            print(f"ERROR: set_listen_to_device_ps failed for '{capture_device_id}': {e}", file=sys.stderr)
            return False
        finally:
            try:
                if pv_enable is not None:
                    PropVariantClear(byref(pv_enable))
            except Exception:
                pass

def _get_listen_to_device_status_ps(device_id):
    """
    Read the 'Listen to this device' enable flag using IPropertyStore::GetValue via raw vtable (ctypes).
    Returns True/False/None.
    """
    with _com_context():
        import sys, gc
        interfaces = _get_property_store_interfaces()
        PROPVARIANT = interfaces["PROPVARIANT"]
        PROPERTYKEY = interfaces["PROPERTYKEY"]
        PIPS = interfaces["PIPS"]
        VT_BOOL = interfaces["VT_BOOL"]
        HRESULT_T = interfaces["HRESULT_T"]
        VARIANT_FALSE = interfaces["VARIANT_FALSE"]
        ole32 = ctypes.OleDLL("ole32.dll")
        PropVariantClear = ole32.PropVariantClear
        PropVariantClear.restype = HRESULT_T
        PropVariantClear.argtypes = (POINTER(PROPVARIANT),)
        PKEY_LISTEN_ENABLE = PROPERTYKEY(GUID("{24dbb0fc-9311-4b3d-9cf0-18ff155639d4}"), 1)
        pv = PROPVARIANT()
        try:
            result = None
            gc_was_enabled = gc.isenabled()
            if gc_was_enabled:
                gc.disable()
            try:
                enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator, clsctx=CLSCTX_ALL)
                dev = enumerator.GetDevice(device_id)
                ps_unknown = dev.OpenPropertyStore(STGM_READ)
                ps_ptr_val = ctypes.cast(ps_unknown, ctypes.c_void_p).value
                if not ps_ptr_val:
                    result = None
                else:
                    ps_iface = ctypes.cast(ctypes.c_void_p(ps_ptr_val), PIPS)
                    hr = ps_iface.contents.lpVtbl.contents.GetValue(ps_iface, byref(PKEY_LISTEN_ENABLE), byref(pv))
                    if hr != 0:
                        result = None
                    else:
                        if getattr(pv, "vt", 0) == VT_BOOL:
                            try:
                                result = (pv.boolVal != VARIANT_FALSE)
                            except Exception:
                                result = None
                        else:
                            result = None
            finally:
                if gc_was_enabled:
                    gc.enable()
            return result
        except Exception as e:
            # Reduced to a log to keep CLI output clean
            return None
        finally:
            try:
                PropVariantClear(byref(pv))
            except Exception:
                pass

def _read_listen_enable_fast(device_id: str):
    """
    Primary engine for 'get-listen' CLI command.
    Ensures a boolean (True/False) is ALWAYS returned to the caller.
    """
    # 1. Try the direct COM PropertyStore method first (High Accuracy)
    state = _get_listen_to_device_status_ps(device_id)
    
    # 2. Fallback to Registry if COM reports None/Null (Ghost State check)
    if state is None:
        state = _read_listen_enable_from_registry(device_id)
    
    # 3. Final Fallback: If both fail, state is uninitialized (False)
    # This prevents 'null' results in your JSON CLI output.
    if state is None:
        return False
        
    return state

def _read_listen_enable_from_registry(device_id: str):
    r"""
    Robustly read the 'Listen to this device' enable state from MMDevices.
    Registry reality:
      Drivers/Windows may store the value in different formats:
        - REG_DWORD 0/1
        - REG_BINARY PROPVARIANT blob (VT_BOOL)
        - REG_SZ representations
      This reader tries to interpret all of them.
    Base path pattern (HKCU):
      SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\Capture\{guid}\{FxProperties|Properties}
    """
    try:
        import sys
    except Exception:
        return None
    guid = _extract_endpoint_guid_from_device_id(device_id)
    if not guid:
        return None
    base = r"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\Capture" + "\\" + guid
    guid_base = "{24dbb0fc-9311-4b3d-9cf0-18ff155639d4}".lower()
    
    def _parse_bool_from_reg(val, typ):
        if typ == winreg.REG_DWORD:
            try:
                return bool(int(val))
            except Exception:
                return None
        if typ == winreg.REG_BINARY:
            try:
                b = bytes(val)
                if len(b) >= 10:
                    vt = int.from_bytes(b[0:2], "little", signed=False)
                    if vt == 0x000B:
                        bool16 = int.from_bytes(b[8:10], "little", signed=True)
                        return bool16 != 0
            except Exception:
                return None
        if typ == winreg.REG_SZ:
            try:
                s = str(val).strip().lower()
                if s in ("1", "true", "yes", "on"):
                    return True
                if s in ("0", "false", "no", "off"):
                    return False
            except Exception:
                return None
        return None
    preferred = None
    fallback_any = None
    for sub in ("FxProperties", "Properties"):
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base + "\\" + sub, 0, winreg.KEY_READ)
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    name, val, typ = winreg.EnumValue(key, i)
                    i += 1
                except OSError:
                    break
                name_l = name.lower()
                if not name_l.startswith(guid_base):
                    continue
                pid = None
                if "," in name_l:
                    try:
                        pid = int(name_l.split(",", 1)[1])
                    except Exception:
                        pid = None
                parsed = _parse_bool_from_reg(val, typ)
                if parsed is None:
                    continue
                # pid 1 is the Listen enable property; if present, it's preferred.
                if pid == 1:
                    preferred = parsed
                    break
                if fallback_any is None:
                    fallback_any = parsed
            if preferred is not None:
                break
        finally:
            try:
                winreg.CloseKey(key)
            except Exception:
                pass
    if preferred is not None:
        return preferred
    if fallback_any is not None:
        return fallback_any
    return None

def _verify_listen_via_registry(device_id: str, expected_enabled: bool, timeout=2.0, interval=0.15):
    """
    Poll the registry until the 'Listen' checkbox matches expected_enabled or timeout.
    Why polling:
      UI toggles and driver propagation can be asynchronous; a single immediate read may
      return the old value briefly.
    """
    deadline = time.time() + timeout
    last_state = None
    while time.time() < deadline:
        state = _read_listen_enable_from_registry(device_id)
        last_state = state
        if state is not None and state == expected_enabled:
            return True, state
        time.sleep(interval)
    return False, last_state
    
# --- Enhancements Helpers (PropertyStore, Registry, COM helpers) ---

def _get_policy_config_fx():
    IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
    with _com_context():
        return CoCreateInstance(CLSID_PolicyConfigClient, interface=IPolicyConfigFx, clsctx=CLSCTX_ALL)

def _get_policy_config_fx_singleton():
    """
    Create a fresh PolicyConfig object each time - no singleton caching.
    The singleton pattern caused COM cleanup issues during garbage collection because
    COM objects must be cleaned up on the same thread they were created on. Holding a
    singleton across multiple GUI operations while GC runs intermittently can cause
    access violations when Python tries to Release() the interface at inopportune times.
    Creating fresh instances for each operation and letting them go out of scope naturally
    allows proper COM cleanup timing.
    """
    _dbg("Creating PolicyConfigFx COM object (fresh instance, not singleton)")
    try:
        IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
        with _com_context():
            pc = CoCreateInstance(CLSID_PolicyConfigClient, interface=IPolicyConfigFx, clsctx=CLSCTX_ALL)
        try:
            import ctypes
            ptr = ctypes.cast(pc, ctypes.c_void_p).value
            _dbg(f"PolicyConfigFx COM pointer = 0x{ptr:016X}")
        except Exception:
            pass
        return pc
    except Exception as e:
        _dbg(f"Failed to create PolicyConfigFx: {e}")
        return None
        
# Define PolicyConfig interfaces once at module load to avoid GC issues during dynamic class creation
_POLICY_CONFIG_INTERFACES_CACHE = None

def _get_policy_config_interfaces():
    """
    Get or create PolicyConfig interface definitions once and cache them.
    Compatibility note:
      pycaw may or may not ship policyconfig interfaces depending on version.
      We try importing from pycaw first; otherwise we define a compatible Vista
      interface locally.
    """
    global _POLICY_CONFIG_INTERFACES_CACHE
    
    if _POLICY_CONFIG_INTERFACES_CACHE is not None:
        return _POLICY_CONFIG_INTERFACES_CACHE
    
    # Try to import from pycaw first
    try:
        from pycaw.policyconfig import IPolicyConfig, IPolicyConfigVista, CLSID_PolicyConfigClient
        _POLICY_CONFIG_INTERFACES_CACHE = (IPolicyConfig, IPolicyConfigVista, CLSID_PolicyConfigClient)
        return _POLICY_CONFIG_INTERFACES_CACHE
    except Exception:
        pass
    
    # Define locally if pycaw doesn't have them
    CLSID_PolicyConfigClient = GUID(_guid_from_parts("294935CE", "-F637-4E7C-", "A41B-", "AB255460B862"))
    
    class IPolicyConfigVista(IUnknown):
        _iid_ = GUID("{568B9108-44BF-40B4-9006-86AFE5B5A620}")
        _methods_ = (
            COMMETHOD([], HRESULT, 'GetMixFormat', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['out'], ctypes.POINTER(ctypes.c_void_p), 'ppFormat')),
            COMMETHOD([], HRESULT, 'GetDeviceFormat', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], wintypes.BOOL, 'bDefault'), (['out'], ctypes.POINTER(ctypes.c_void_p), 'ppFormat')),
            COMMETHOD([], HRESULT, 'SetDeviceFormat', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], ctypes.c_void_p, 'pEndpointFormat'), (['in'], ctypes.c_void_p, 'mixFormat')),
            COMMETHOD([], HRESULT, 'GetProcessingPeriod', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], wintypes.BOOL, 'bDefault'), (['out'], ctypes.POINTER(ctypes.c_longlong), 'pmftDefaultPeriod'), (['out'], ctypes.POINTER(ctypes.c_longlong), 'pmftMinimumPeriod')),
            COMMETHOD([], HRESULT, 'SetProcessingPeriod', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], ctypes.POINTER(ctypes.c_longlong), 'pmftPeriod')),
            COMMETHOD([], HRESULT, 'GetShareMode', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['out'], ctypes.POINTER(ctypes.c_void_p), 'pMode')),
            COMMETHOD([], HRESULT, 'SetShareMode', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], ctypes.c_void_p, 'mode')),
            COMMETHOD([], HRESULT, 'GetPropertyValue', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], ctypes.POINTER(ctypes.c_void_p), 'key'), (['out'], ctypes.POINTER(ctypes.c_void_p), 'pv')),
            COMMETHOD([], HRESULT, 'SetPropertyValue', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], ctypes.POINTER(ctypes.c_void_p), 'key'), (['in'], ctypes.POINTER(ctypes.c_void_p), 'pv')),
            COMMETHOD([], HRESULT, 'SetDefaultEndpoint', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], wintypes.DWORD, 'role')),
            COMMETHOD([], HRESULT, 'SetEndpointVisibility', (['in'], wintypes.LPCWSTR, 'wszDeviceId'), (['in'], wintypes.BOOL, 'bVisible')),
        )
    
    # IPolicyConfig is typically the same as Vista for our purposes
    IPolicyConfig = IPolicyConfigVista
    
    _POLICY_CONFIG_INTERFACES_CACHE = (IPolicyConfig, IPolicyConfigVista, CLSID_PolicyConfigClient)
    return _POLICY_CONFIG_INTERFACES_CACHE

def _release_singletons_quiet():
    """
    No-op now since we don't keep singletons.
    Kept for backward compatibility in case it's called from cleanup code.
    """
    pass

def _get_property_store_interfaces():
    """
    Get or create IPropertyStore interface definitions once and cache them.
    Why raw vtable calls:
      - comtypes high-level wrappers for PropertyStore can vary across environments and
        can trigger destructor-time Release behavior that is sensitive to GC timing.
      - Using a raw vtable via ctypes gives predictable GetValue/SetValue/Commit calls.
    Why cache definitions:
      - Defining the vtable prototypes uses ctypes function factories. Doing this
        repeatedly at runtime can trigger GC at unsafe times and has been associated
        with intermittent COM Release crashes.
    Calling convention:
      - On 32-bit, COM methods use stdcall (WINFUNCTYPE).
      - On 64-bit, ctypes uses the default C calling convention (CFUNCTYPE) for
        function pointers in vtables.
    Returns a dict with all the interface components needed.
    """
    global _PROPERTY_STORE_INTERFACES_CACHE
    
    if _PROPERTY_STORE_INTERFACES_CACHE is not None:
        return _PROPERTY_STORE_INTERFACES_CACHE
    
    try:
        HRESULT_T = wintypes.HRESULT
    except Exception:
        HRESULT_T = ctypes.c_long
    
    CALL = ctypes.WINFUNCTYPE if ctypes.sizeof(ctypes.c_void_p) == 4 else ctypes.CFUNCTYPE
    
    # PROPVARIANT:
    # Prefer comtypes-provided structures when available to match its layout exactly.
    if hasattr(automation, "PROPVARIANT"):
        PROPVARIANT = automation.PROPVARIANT
    elif hasattr(automation, "tagPROPVARIANT"):
        PROPVARIANT = automation.tagPROPVARIANT
    else:
        class _PVU(ctypes.Union):
            _fields_ = [
                ("pwszVal", ctypes.c_wchar_p),
                ("boolVal", ctypes.c_short),
                ("punkVal", ctypes.c_void_p),
                ("ulVal", ctypes.c_ulong),
                ("uhVal", ctypes.c_ulonglong),
                # Full PROPVARIANT size (24 bytes on x64, 16 on x86): GetValue copies a
                # whole PROPVARIANT into the caller's buffer, so a smaller struct is
                # overrun on every read.
                ("_pad", ctypes.c_ubyte * 16),
            ]
        class PROPVARIANT(ctypes.Structure):
            _anonymous_ = ("data",)
            _fields_ = [
                ("vt", ctypes.c_ushort),
                ("wReserved1", ctypes.c_ushort),
                ("wReserved2", ctypes.c_ushort),
                ("wReserved3", ctypes.c_ushort),
                ("data", _PVU),
            ]
    
    # VT_* constants are used when decoding/encoding PROPVARIANT payloads.
    VT_BOOL = getattr(automation, "VT_BOOL", 11)
    VT_LPWSTR = getattr(automation, "VT_LPWSTR", 31)
    
    class PROPERTYKEY(ctypes.Structure):
        _fields_ = (("fmtid", GUID), ("pid", wintypes.DWORD))
    
    class IPropertyStoreRaw(ctypes.Structure):
        pass
    
    PIPS = POINTER(IPropertyStoreRaw)
    _POGUID_ = POINTER(GUID)
    _PPVoid_ = POINTER(ctypes.c_void_p)
    _PDWORD_ = POINTER(wintypes.DWORD)
    _PPROPERTYKEY_ = POINTER(PROPERTYKEY)
    _PPROPVARIANT_ = POINTER(PROPVARIANT)
    
    QueryInterfaceProto = CALL(HRESULT_T, PIPS, _POGUID_, _PPVoid_)
    AddRefProto         = CALL(ctypes.c_ulong, PIPS)
    ReleaseProto        = CALL(ctypes.c_ulong, PIPS)
    GetCountProto       = CALL(HRESULT_T, PIPS, _PDWORD_)
    GetAtProto          = CALL(HRESULT_T, PIPS, wintypes.DWORD, _PPROPERTYKEY_)
    GetValueProto       = CALL(HRESULT_T, PIPS, _PPROPERTYKEY_, _PPROPVARIANT_)
    SetValueProto       = CALL(HRESULT_T, PIPS, _PPROPERTYKEY_, _PPROPVARIANT_)
    CommitProto         = CALL(HRESULT_T, PIPS)
    
    class IPropertyStoreVTBL(ctypes.Structure):
        _fields_ = [
            ("QueryInterface", QueryInterfaceProto),
            ("AddRef", AddRefProto),
            ("Release", ReleaseProto),
            ("GetCount", GetCountProto),
            ("GetAt", GetAtProto),
            ("GetValue", GetValueProto),
            ("SetValue", SetValueProto),
            ("Commit", CommitProto),
        ]
    
    IPropertyStoreRaw._fields_ = [("lpVtbl", POINTER(IPropertyStoreVTBL))]
    
    # Returned dict is the compact "interface bundle" used by multiple helpers.
    _PROPERTY_STORE_INTERFACES_CACHE = {
        "PROPVARIANT": PROPVARIANT,
        "PROPERTYKEY": PROPERTYKEY,
        "IPropertyStoreRaw": IPropertyStoreRaw,
        "PIPS": PIPS,
        "VT_BOOL": VT_BOOL,
        "VT_LPWSTR": VT_LPWSTR,
        "HRESULT_T": HRESULT_T,
        "VARIANT_TRUE": -1,
        "VARIANT_FALSE": 0,
    }
    
    return _PROPERTY_STORE_INTERFACES_CACHE

# Registry value name of PKEY_AudioEndpoint_Disable_SysFx (lowercase).
_DISABLE_SYSFX_VALUE_NAME = "{1da5d803-d492-4edd-8c23-e0c0ffee7f0e},5"

def _pkey_disable_sysfx():
    # Disable_SysFx is the Windows enhancement switch:
    # - PKEY_AudioEndpoint_Disable_SysFx: fmtid 1DA5D803-..., pid 5 (mmdeviceapi.h)
    # - semantics: 0 => enhancements enabled, 1 => enhancements disabled
    # We use this for diagnostics/discovery. Runtime vendor toggling lives in vendor_db.py.
    IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
    g = _guid_from_parts("1DA5D803", "-D492-4EDD-", "8C23-", "E0C0FFEE7F0E")
    return PROPERTYKEY(GUID(g), wintypes.DWORD(5))

def _parse_boolish_from_propvariant(pv):
    # Helper to interpret PROPVARIANT values as a simple 0/1 integer where possible.
    # We accept several types because different stores/drivers expose this as VT_BOOL,
    # VT_UI2, or VT_UI4.
    VT_BOOL = getattr(automation, "VT_BOOL", 11)
    VT_UI2 = 18
    VT_UI4 = 19
    try:
        vt = getattr(pv, "vt", 0)
    except Exception:
        return None
    try:
        if vt == VT_BOOL:
            val = getattr(pv, "boolVal", 0)
            return 0 if int(val) == 0 else 1
        if vt == VT_UI2:
            if hasattr(pv, "uiVal"):
                return 1 if int(pv.uiVal) != 0 else 0
            if hasattr(pv, "value") and hasattr(pv.value, "uiVal"):
                return 1 if int(pv.value.uiVal) != 0 else 0
        if vt == VT_UI4:
            if hasattr(pv, "ulVal"):
                return 1 if int(pv.ulVal) != 0 else 0
            if hasattr(pv, "value") and hasattr(pv.value, "ulVal"):
                return 1 if int(pv.value.ulVal) != 0 else 0
    except Exception:
        return None
    return None

def _set_boolish_in_propvariant(pv, zero_or_one):
    # Inverse of _parse_boolish_from_propvariant: try to write a boolish 0/1 into an
    # existing PROPVARIANT while preserving its VT when possible.
    VT_BOOL = getattr(automation, "VT_BOOL", 11)
    VT_UI2 = 18
    VT_UI4 = 19
    v = 1 if bool(zero_or_one) else 0
    vt = getattr(pv, "vt", 0)
    try:
        if vt == VT_BOOL:
            setattr(pv, "boolVal", -1 if v else 0)
            return True
        if vt == VT_UI2:
            if hasattr(pv, "uiVal"):
                setattr(pv, "uiVal", v); return True
            if hasattr(pv, "value") and hasattr(pv.value, "uiVal"):
                setattr(pv.value, "uiVal", v); return True
        if vt == VT_UI4:
            if hasattr(pv, "ulVal"):
                setattr(pv, "ulVal", v); return True
            if hasattr(pv, "value") and hasattr(pv.value, "ulVal"):
                setattr(pv.value, "ulVal", v); return True
    except Exception:
        return False
    try:
        if hasattr(pv, "uiVal"):
            pv.uiVal = v; return True
    except Exception:
        pass
    try:
        if hasattr(pv, "ulVal"):
            pv.ulVal = v; return True
    except Exception:
        pass
    return False

def _get_enhancements_status_com(device_id):
    """
    Returns True if enhancements are enabled, False if disabled, or None if unknown.
    Tries both FX store (bFxStore=True) and normal store (bFxStore=False).
    bFxStore probing:
      Some Windows builds/drivers store Disable_SysFx in the FX store. We try both to
      avoid false "unknown" reads.
    """
    try:
        with _com_context():
            IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
            pkey = _pkey_disable_sysfx()
            pc = _get_policy_config_fx_singleton()
            if pc is None:  # ADD THIS CHECK
                return None
            for bfx in (True, False):
                pv = PROPVARIANT()
                try:
                    pv = pc.GetPropertyValue(device_id, bfx, byref(pkey))  # comtypes returns the [out] PROPVARIANT
                    raw = _parse_boolish_from_propvariant(pv)  # Disable_SysFx: 0=enh on, 1=off
                    if raw is None:
                        continue
                    return False if raw == 1 else True
                except Exception:
                    continue
            return None
    except Exception:
        return None

def _set_enhancements_com(device_id, enable):
    """
    Set Disable_SysFx to desired value in both stores (FX and normal).
    enable=True -> Disable_SysFx=0
    Returns True if any write succeeded.
    This is a diagnostics/learn-oriented path. Runtime toggling is vendor-only in vendor_db.py.
    """
    try:
        with _com_context():
            IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
            pkey = _pkey_disable_sysfx()
            pc = _get_policy_config_fx_singleton()
            if pc is None:  # ADD THIS CHECK
                return False
            desired_disable = 0 if enable else 1
            ok_any = False
            for bfx in (True, False):
                try:
                    pv = PROPVARIANT()
                    # Read current (to get correct VT), ignore errors
                    try:
                        pv = pc.GetPropertyValue(device_id, bfx, byref(pkey))  # comtypes returns the [out] PROPVARIANT
                    except Exception:
                        pass
                    if not _set_boolish_in_propvariant(pv, desired_disable):
                        try:
                            pv.vt = 19  # VT_UI4
                            pv.ulVal = desired_disable
                        except Exception:
                            pass
                    pc.SetPropertyValue(device_id, bfx, byref(pkey), byref(pv))
                    ok_any = True
                except Exception:
                    continue
            return ok_any
    except Exception:
        return False

def _read_enhancements_from_registry(device_id):
    r"""
    Read enhancements state (enabled/disabled) via registry.
    Returns True (enabled) / False (disabled) / None (unknown).
    We scan both hives and both subkeys because drivers differ:
      - HKCU vs HKLM (per-user vs per-machine)
      - FxProperties vs Properties (driver-dependent layout)
    Reads the exact Disable_SysFx value name ({1da5d803-...},5).
    """
    guid = _extract_endpoint_guid_from_device_id(device_id)
    if not guid:
        return None
    sysfx_name = _DISABLE_SYSFX_VALUE_NAME
    
    def _parse_bool_from_reg(val, typ):
        # Registry type variance:
        # - Some drivers store Disable_SysFx as REG_DWORD 0/1.
        # - Some store a PROPVARIANT as REG_BINARY (VT_BOOL or VT_UI4).
        # - Some use strings for legacy reasons.
        if typ == winreg.REG_DWORD:
            try:
                return bool(int(val))
            except Exception:
                return None
        if typ == winreg.REG_BINARY:
            try:
                b = bytes(val)
                if len(b) >= 12:
                    vt = int.from_bytes(b[0:2], "little", signed=False)
                    if vt == 0x000B:  # VT_BOOL
                        return int.from_bytes(b[8:10], "little", signed=True) != 0
                    if vt == 0x0013:  # VT_UI4
                        return int.from_bytes(b[8:12], "little", signed=False) != 0
            except Exception:
                return None
        if typ == winreg.REG_SZ:
            try:
                s = str(val).strip().lower()
                if s in ("1", "true", "yes", "on"):
                    return True
                if s in ("0", "false", "no", "off"):
                    return False
            except Exception:
                return None
        return None
    hive_list = [
        (winreg.HKEY_CURRENT_USER,  "HKCU"),
        (winreg.HKEY_LOCAL_MACHINE, "HKLM"),
    ]
    preferred = None
    fallback_any = None
    found_preferred = False
    for hive, _hn in hive_list:
        for flow in ("Render", "Capture"):
            for sub in ("FxProperties", "Properties"):
                key_path = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{flow}\{guid}\{sub}"
                try:
                    key = winreg.OpenKey(hive, key_path, 0, winreg.KEY_READ)
                except OSError:
                    continue
                try:
                    i = 0
                    while True:
                        try:
                            name, val, typ = winreg.EnumValue(key, i)
                            i += 1
                        except OSError:
                            break
                        nl = name.lower()
                        if nl != sysfx_name:
                            continue
                        parsed = _parse_bool_from_reg(val, typ)
                        if parsed is None:
                            continue
                        preferred = parsed
                        found_preferred = True
                        break
                finally:
                    try:
                        winreg.CloseKey(key)
                    except Exception:
                        pass
                if found_preferred:
                    break
            if found_preferred:
                break
        if found_preferred:
            break
    # Registry stores Disable_SysFx: True means DISABLED; we return 'enabled' boolean.
    if preferred is not None:
        return False if preferred else True
    if fallback_any is not None:
        return False if fallback_any else True
    return None

def _set_enhancements_registry(device_id, enable, prefer_hklm=False):
    """
    Fallback: write Disable_SysFx to registry (DWORD 0/1). Returns True if any write succeeded.
    Admin note:
      Writes to HKLM usually require Administrator privileges. prefer_hklm controls
      the hive write order when both are attempted.
    """
    guid = _extract_endpoint_guid_from_device_id(device_id)
    if not guid:
        return False
    # Value name: Disable_SysFx ({1da5d803-...},5)
    name = _DISABLE_SYSFX_VALUE_NAME
    desired_disable = 0 if enable else 1
    # Decide hive order
    hive_order = [
        (winreg.HKEY_CURRENT_USER,  "HKCU"),
        (winreg.HKEY_LOCAL_MACHINE, "HKLM"),
    ]
    if prefer_hklm:
        hive_order = [
            (winreg.HKEY_LOCAL_MACHINE, "HKLM"),
            (winreg.HKEY_CURRENT_USER,  "HKCU"),
        ]
    ok_any = False
    for hive, _hn in hive_order:
        for flow in ("Render", "Capture"):
            for sub in ("FxProperties", "Properties"):
                key_path = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{flow}\{guid}\{sub}"
                try:
                    key = winreg.OpenKey(hive, key_path, 0, winreg.KEY_SET_VALUE)
                except OSError:
                    continue
                try:
                    winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, int(desired_disable))
                    ok_any = True
                except OSError:
                    pass
                finally:
                    try: winreg.CloseKey(key)
                    except Exception: pass
    return ok_any

def _verify_enhancements_via_registry(device_id, expected_enabled, timeout=2.0, interval=0.15):
    # Registry updates can lag behind UI changes; we poll briefly when verification matters.
    deadline = time.time() + timeout
    last_state = None
    while time.time() < deadline:
        try:
            state = _read_enhancements_from_registry(device_id)
        except Exception:
            state = None
        last_state = state
        if state is not None and state == expected_enabled:
            return True, state
        time.sleep(interval)
    return False, last_state

def _dump_mmdevices_all_values(device_id):
    r"""
    Dump ALL values under BOTH hives for this endpoint.
    This is primarily used for discovery/learn workflows:
      - We dump both FxProperties and Properties under HKCU and HKLM.
      - We recurse into nested subkeys so vendor effects stored under plugin GUIDs
        are included.
      - dataRaw contains exact payload bytes (hex) for REG_BINARY so learn can
        replay values precisely.
    Returns a list of records with: hive, flow, subkey (relative), name, type,
    dataPreview (human-oriented), dataRaw (exact).
    """
    guid = _extract_endpoint_guid_from_device_id(device_id)
    if not guid:
        return {"error": "bad endpoint id, cannot extract guid"}
    items = []
    roots = [
        (winreg.HKEY_CURRENT_USER,  "HKCU"),
        (winreg.HKEY_LOCAL_MACHINE, "HKLM"),
    ]
    
    def _enum_key_recursive(hive, hive_name, root_path, rel_subkey, flow):
        """
        Enumerate values at root_path and recurse into subkeys.
        rel_subkey is the relative path under the endpoint GUID, e.g.:
          - 'FxProperties'
          - 'FxProperties\\{plugin-guid}\\User'
        """
        # Enumerate values in current key
        try:
            key = winreg.OpenKey(hive, root_path, 0, winreg.KEY_READ)
        except OSError:
            return
        try:
            i = 0
            while True:
                try:
                    name, val, typ = winreg.EnumValue(key, i)
                    i += 1
                except OSError:
                    break
                rec = {
                    "hive": hive_name,
                    "flow": flow,
                    "subkey": rel_subkey,    # relative path under endpoint GUID
                    "name": name,
                    "type": typ,
                }
                # dataPreview (compat)
                try:
                    if typ == winreg.REG_DWORD:
                        rec["dataPreview"] = int(val)
                    elif typ == winreg.REG_SZ:
                        rec["dataPreview"] = str(val)
                    elif typ == winreg.REG_BINARY:
                        b = bytes(val)
                        rec["dataPreview"] = "hex:" + b[:16].hex() + (f"...({len(b)})" if len(b) > 16 else "")
                    else:
                        rec["dataPreview"] = f"<type {typ}>"
                except Exception:
                    rec["dataPreview"] = "<unreadable>"
                # dataRaw (exact payload)
                try:
                    if typ == winreg.REG_DWORD:
                        rec["dataRaw"] = int(val)
                    elif typ == winreg.REG_SZ:
                        rec["dataRaw"] = str(val)
                    elif typ == winreg.REG_BINARY:
                        rec["dataRaw"] = bytes(val).hex()
                    else:
                        rec["dataRaw"] = None
                except Exception:
                    rec["dataRaw"] = None
                items.append(rec)
        finally:
            try:
                winreg.CloseKey(key)
            except Exception:
                pass
        # Recurse into subkeys
        try:
            key = winreg.OpenKey(hive, root_path, 0, winreg.KEY_READ)
        except OSError:
            return
        try:
            i = 0
            while True:
                try:
                    subname = winreg.EnumKey(key, i)
                    i += 1
                except OSError:
                    break
                next_rel = rel_subkey + "\\" + subname if rel_subkey else subname
                next_path = root_path + "\\" + subname
                _enum_key_recursive(hive, hive_name, next_path, next_rel, flow)
        finally:
            try:
                winreg.CloseKey(key)
            except Exception:
                pass
    for hive, hive_name in roots:
        for flow in ("Render", "Capture"):
            # Start recursion from the two well-known roots
            for first in ("FxProperties", "Properties"):
                base = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{flow}\{guid}\{first}"
                _enum_key_recursive(hive, hive_name, base, first, flow)
    return items
    
def _mmdev_key_of(rec):
    # Stable identity for diffing registry dumps: hive|flow|subkey|name
    return f"{rec.get('hive','?')}|{rec.get('flow','?')}|{rec.get('subkey','?')}|{rec.get('name','?')}"

def _normalize_preview(v):
    try:
        return (v if isinstance(v, (int, float)) else str(v)).strip() if isinstance(v, str) else v
    except Exception:
        return v

def _diff_mmdevices_lists(before_list, after_list):
    """
    Diff two mmdevices lists.
    This is used by discovery/learn logic to locate candidate toggles:
      - "dword_flips" (0<->1) are highlighted because they are the simplest and most
        reliable vendor toggle candidates.
      - "disable_sysfx_hits" collects keys under the Disable_SysFx fmtid so we can
        see if the Windows switch itself changed.
    """
    idxA = {_mmdev_key_of(e): e for e in (before_list or [])}
    idxB = {_mmdev_key_of(e): e for e in (after_list or [])}
    all_keys = set(idxA.keys()) | set(idxB.keys())
    added = []
    removed = []
    changed = []
    flips = []
    hits = []
    sysfx_name = _DISABLE_SYSFX_VALUE_NAME
    for k in sorted(all_keys):
        a = idxA.get(k)
        b = idxB.get(k)
        
        if a is None:
            added.append(b)
            if str(b.get("name", "")).lower() == sysfx_name:
                hits.append(b)
            continue
        if b is None:
            removed.append(a)
            if str(a.get("name", "")).lower() == sysfx_name:
                hits.append(a)
            continue
            
        try:
            tA = a.get("type")
            tB = b.get("type")
            vA = _normalize_preview(a.get("dataPreview"))
            vB = _normalize_preview(b.get("dataPreview"))
            
            if (tA != tB) or (vA != vB):
                row = copy.deepcopy(a)
                row["typeAfter"] = tB
                row["dataPreviewAfter"] = vB
                changed.append(row)
            
            try:
                # winreg.REG_DWORD is 4; we treat 0<->1 flips as strong candidates.
                if tA == 4 and tB == 4:
                    ia = int(a.get("dataPreview"))
                    ib = int(b.get("dataPreview"))
                    if (ia == 0 and ib == 1) or (ia == 1 and ib == 0):
                        parts = k.split("|", 3)
                        flips.append({
                            "hive": parts[0], "flow": parts[1], "subkey": parts[2], "name": parts[3],
                            "before": ia, "after": ib
                        })
            except Exception:
                pass
            
            if str(a.get("name", "")).lower() == sysfx_name or str(b.get("name","")).lower() == sysfx_name:
                hits.append(b)
        except Exception:
            continue
            
    return {
        "added": added,
        "removed": removed,
        "changed": changed,
        "dword_flips": flips,
        "disable_sysfx_hits": hits,
    }

def _get_enhancements_status_propstore(device_id):
    """
    Read Disable_SysFx directly from the endpoint's IPropertyStore.
    This is a "Windows live" read (not vendor INI). It's used primarily for diagnostics
    and snapshot tooling.
    GC-guarded to avoid Release races while using raw vtable pointers.
    """
    import sys, gc
    try:
        if not sys.platform.startswith("win"):
            return None
        with _com_context():
            # Get cached interface definitions
            interfaces = _get_property_store_interfaces()
            PROPVARIANT = interfaces["PROPVARIANT"]
            PROPERTYKEY = interfaces["PROPERTYKEY"]
            PIPS = interfaces["PIPS"]
            HRESULT_T = interfaces["HRESULT_T"]
            # Prepare structures and result holder outside the GC-guarded block
            pkey = PROPERTYKEY(GUID("{1DA5D803-D492-4EDD-8C23-E0C0FFEE7F0E}"), wintypes.DWORD(5))
            pv = PROPVARIANT()
            result = None
            gc_was_enabled = gc.isenabled()
            if gc_was_enabled:
                # GC guard: prevent comtypes finalizers from calling Release while
                # we hold raw vtable pointers.
                gc.disable()
            try:
                enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator, clsctx=CLSCTX_ALL)
                dev = enumerator.GetDevice(device_id)
                ps_unknown = dev.OpenPropertyStore(STGM_READ)
                ps_ptr_val = ctypes.cast(ps_unknown, ctypes.c_void_p).value
                if not ps_ptr_val:
                    result = None
                else:
                    ps_iface = ctypes.cast(ctypes.c_void_p(ps_ptr_val), PIPS)
                    hr = ps_iface.contents.lpVtbl.contents.GetValue(ps_iface, byref(pkey), byref(pv))
                    if hr == 0:
                        raw = _parse_boolish_from_propvariant(pv)  # 0 = enh ON, 1 = OFF
                        if raw is None:
                            result = None
                        else:
                            result = (False if raw == 1 else True)
                    else:
                        result = None
            finally:
                if gc_was_enabled:
                    gc.enable()
            # Clear PROPVARIANT after GC is re-enabled
            try:
                ole32 = ctypes.OleDLL("ole32.dll")
                PropVariantClear = getattr(ole32, "PropVariantClear", None)
                if PropVariantClear:
                    PropVariantClear.restype = HRESULT_T
                    PropVariantClear.argtypes = (ctypes.POINTER(PROPVARIANT),)
                    PropVariantClear(byref(pv))
            except Exception:
                pass
            return result
    except Exception:
        return None
        
def _set_enhancements_propstore(device_id, enable):
    """
    Write Disable_SysFx directly via IPropertyStore::SetValue + Commit.
    This is a "Windows switch" setter used for diagnostics/learn workflows, not the
    vendor-only runtime toggling.
    GC-guarded to avoid Release races while using raw vtable pointers.
    """
    import sys, gc
    try:
        if not sys.platform.startswith("win"):
            return False
        with _com_context():
            # Get cached interface definitions
            interfaces = _get_property_store_interfaces()
            PROPVARIANT = interfaces["PROPVARIANT"]
            PROPERTYKEY = interfaces["PROPERTYKEY"]
            PIPS = interfaces["PIPS"]
            HRESULT_T = interfaces["HRESULT_T"]
            pkey = PROPERTYKEY(GUID("{1DA5D803-D492-4EDD-8C23-E0C0FFEE7F0E}"), wintypes.DWORD(5))
            desired_disable = 0 if enable else 1
            pv = PROPVARIANT()
            ok = False
            gc_was_enabled = gc.isenabled()
            if gc_was_enabled:
                # GC guard: prevent comtypes finalizers from running while raw pointers are live.
                gc.disable()
            try:
                enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator, clsctx=CLSCTX_ALL)
                dev = enumerator.GetDevice(device_id)
                ps_unknown = dev.OpenPropertyStore(STGM_WRITE)
                ps_ptr_val = ctypes.cast(ps_unknown, ctypes.c_void_p).value
                if not ps_ptr_val:
                    ok = False
                else:
                    ps_iface = ctypes.cast(ctypes.c_void_p(ps_ptr_val), PIPS)
                    # Try to read the existing pv to preserve VT where possible
                    try:
                        ps_iface.contents.lpVtbl.contents.GetValue(ps_iface, byref(pkey), byref(pv))
                        if not _set_boolish_in_propvariant(pv, desired_disable):
                            pv.vt = 19  # VT_UI4
                            try:
                                pv.ulVal = desired_disable
                            except Exception:
                                pass
                    except Exception:
                        # Build a fresh PV if GetValue failed
                        pv = PROPVARIANT()
                        pv.vt = 19  # VT_UI4
                        try:
                            pv.ulVal = desired_disable
                        except Exception:
                            pass
                    hr = ps_iface.contents.lpVtbl.contents.SetValue(ps_iface, byref(pkey), byref(pv))
                    if hr == 0:
                        hr = ps_iface.contents.lpVtbl.contents.Commit(ps_iface)
                        ok = (hr == 0)
                    else:
                        ok = False
            finally:
                if gc_was_enabled:
                    gc.enable()
            # Clear PROPVARIANT after GC is re-enabled
            try:
                ole32 = ctypes.OleDLL("ole32.dll")
                PropVariantClear = getattr(ole32, "PropVariantClear", None)
                if PropVariantClear:
                    PropVariantClear.restype = HRESULT_T
                    PropVariantClear.argtypes = (ctypes.POINTER(PROPVARIANT),)
                    PropVariantClear(byref(pv))
            except Exception:
                pass
            return ok
    except Exception:
        return False

def _wait_for_propstore_sysfx(device_id, expected_enabled, timeout=1.5, interval=0.12):
    """
    Poll the endpoint's IPropertyStore for Disable_SysFx until it matches expected_enabled
    or timeout.
    Used when we need to verify a change and Windows/driver propagation may be delayed.
    """
    last = None
    end = time.time() + float(timeout)
    while time.time() < end:
        state = _get_enhancements_status_propstore(device_id)
        last = state
        if state is not None and state == expected_enabled:
            return True, state
        time.sleep(interval)
    return False, last

def _collect_sysfx_snapshot(device_id):
    """
    Collects a full snapshot for discovering how 'Audio Enhancements' toggles on this device.
    This is used by discover-enhancements and learn flows:
      - COM view (PolicyConfigFx; both bFxStore variants)
      - PropertyStore live view (endpoint store)
      - Full MMDevices registry dump (HKCU/HKLM, FxProperties/Properties)
    """
    import datetime
    snap = {
        "time": datetime.datetime.now().isoformat(timespec="seconds"),
        "com": {},
        "propStore": {},
        "registry": [],
    }
    # COM (both stores) - wrap in a GC guard to avoid Release races while using COM
    try:
        import gc
        gc_was_enabled = gc.isenabled()
        if gc_was_enabled:
            # GC guard: prevents comtypes finalizers from releasing COM objects mid-call.
            gc.disable()
        try:
            with _com_context():
                IPolicyConfigFx, CLSID_PolicyConfigClient, PROPERTYKEY, PROPVARIANT = _define_policyconfig_fx_interfaces()
                pkey = _pkey_disable_sysfx()
                pc = _get_policy_config_fx()
                for bfx, label in ((True, "fxStore"), (False, "normalStore")):
                    pv = PROPVARIANT()
                    rec = {}
                    try:
                        pv = pc.GetPropertyValue(device_id, bfx, byref(pkey))  # comtypes returns the [out] PROPVARIANT
                        raw = _parse_boolish_from_propvariant(pv)  # Disable_SysFx: 0=enh on, 1=off
                        rec["rawDisable"] = raw
                        rec["enhEnabled"] = (False if raw == 1 else True) if raw is not None else None
                    except Exception as e:
                        rec["error"] = str(e)
                    snap["com"][label] = rec
                del pc
        finally:
            if gc_was_enabled:
                gc.enable()
    except Exception as e:
        snap["com"] = {"error": str(e)}
        
    # Property store (live)
    try:
        enh = _get_enhancements_status_propstore(device_id)
        snap["propStore"] = {"enhEnabled": enh}
    except Exception as e:
        snap["propStore"] = {"error": str(e)}
        
    # Registry (all values under MMDevices for this endpoint)
    try:
        snap["registry"] = _dump_mmdevices_all_values(device_id)
    except Exception as e:
        snap["registry"] = [{"error": str(e)}]
        
    return snap

def _generate_enh_discovery_report(target, snapA, snapB, diffs):
    """
    Build a human-readable text report string from snapshots and diff.
    This is the textual output for discover-enhancements:
      - summarizes COM and PropertyStore views of Disable_SysFx
      - summarizes registry changes and highlights candidate DWORD flips
    """
    import datetime
    lines = []
    lines.append("Audio Enhancements (SysFx) Discovery Report")
    lines.append("=" * 60)
    lines.append(f"Generated: {datetime.datetime.now().isoformat(timespec='seconds')}")
    lines.append(f"Device:    {target.get('name')} [{target.get('id')}]")
    lines.append(f"Flow:      {target.get('flow')}")
    lines.append("")
    
    def _fmt_bool(x):
        return "True" if x is True else ("False" if x is False else "None")
    # COM summary
    lines.append("COM (PolicyConfig) - Disable_SysFx (0=Enh ON, 1=OFF)")
    for label in ("fxStore", "normalStore"):
        A = snapA.get("com", {}).get(label, {})
        B = snapB.get("com", {}).get(label, {})
        lines.append(f"  {label:12} A: rawDisable={A.get('rawDisable')} -> enhEnabled={_fmt_bool(A.get('enhEnabled'))} "
                     f"| B: rawDisable={B.get('rawDisable')} -> enhEnabled={_fmt_bool(B.get('enhEnabled'))}")
    # PropStore summary
    Aps = snapA.get("propStore", {}).get("enhEnabled")
    Bps = snapB.get("propStore", {}).get("enhEnabled")
    lines.append(f"PropertyStore live: A.enhEnabled={_fmt_bool(Aps)}  |  B.enhEnabled={_fmt_bool(Bps)}")
    lines.append("")
    lines.append("Registry (MMDevices) diff summary")
    lines.append(f"  Added:   {len(diffs.get('added', []))}")
    lines.append(f"  Removed: {len(diffs.get('removed', []))}")
    lines.append(f"  Changed: {len(diffs.get('changed', []))}")
    lines.append(f"  DWORD flips (0<->1): {len(diffs.get('dword_flips', []))}")
    lines.append("")
    # Highlight Disable_SysFx entries if present
    ds_hits = [e for e in diffs.get("changed", []) if str(e.get('name','')).lower() == _DISABLE_SYSFX_VALUE_NAME]
    if ds_hits:
        lines.append("Disable_SysFx registry entries that changed:")
        for e in ds_hits:
            lines.append(f"  {e.get('hive')}\\{e.get('flow')}\\{e.get('subkey')}\\{e.get('name')} "
                         f"{e.get('dataPreview')} -> {e.get('dataPreviewAfter')} (type {e.get('type')} -> {e.get('typeAfter')})")
        lines.append("")
    # Show boolean-like flips (strong candidates)
    flips = diffs.get("dword_flips", [])
    if flips:
        lines.append("Candidate toggle keys (REG_DWORD flips 0<->1):")
        for f in flips:
            lines.append(f"  {f['hive']}\\{f['flow']}\\{f['subkey']}\\{f['name']}  {f['before']} -> {f['after']}")
        lines.append("")
    else:
        lines.append("No DWORD 0/1 flips detected. Vendor may use non-DWORD or a different location.")
        lines.append("")
    # Next steps suggestion
    lines.append("Notes:")
    lines.append("- If COM/PropertyStore show A!=B, Windows honored Disable_SysFx and the existing setter is correct.")
    lines.append("- If COM/PropertyStore stay the same but a vendor REG_DWORD flips, that key is likely the real toggle.")
    lines.append("- If only REG_BINARY blobs changed, we may need to write that vendor-specific property.")
    lines.append("")
    return "\n".join(lines)

def _get_policy_config():
    """
    Obtain a PolicyConfig COM interface that supports SetDefaultEndpoint.
    Compatibility strategy:
      - Prefer any helper exposed by pycaw.AudioUtilities (varies by version).
      - Otherwise use our cached local interface definitions (Vista-compatible fallback).
    """
    # 1) Try any helper exposed by the installed pycaw AudioUtilities
    for name in ("GetPolicyConfig", "_get_policy_config", "get_policy_config"):
        try:
            getter = getattr(AudioUtilities, name, None)
            if getter:
                with _com_context():
                    return getter()
        except Exception:
            pass
    
    # 2) Use cached interface definitions (either from pycaw or our fallback)
    try:
        IPolicyConfig, IPolicyConfigVista, CLSID_PolicyConfigClient = _get_policy_config_interfaces()
        try:
            with _com_context():
                return CoCreateInstance(CLSID_PolicyConfigClient, interface=IPolicyConfig, clsctx=CLSCTX_ALL)
        except Exception:
            with _com_context():
                return CoCreateInstance(CLSID_PolicyConfigClient, interface=IPolicyConfigVista, clsctx=CLSCTX_ALL)
    except Exception as e:
        raise AttributeError("Audio policy config interface not available in this environment") from e

def set_default_endpoint(device_id, role):
    """
    role in ROLES keys or 'all'. Requires the device to be active.
    Safety:
      We refuse to set defaults for inactive endpoints to avoid selecting disabled
      or not-present devices (which can lead to confusing Windows behavior).
    """
    _dbg(f"SetDefaultEndpoint start: id={device_id} role={role}")
    if not _is_device_active(device_id):
        _dbg("SetDefaultEndpoint abort: device not active")
        raise RuntimeError("Target device is not active; refusing to set default.")
    with _com_context():
        policy = _get_policy_config()
        
        def _call(rname, rval):
            try:
                policy.SetDefaultEndpoint(device_id, rval)
                return True, None
            except Exception as e:
                return False, e
        if role == "all":
            # "all" means set console + multimedia + communications.
            results = {}
            ok_all = True
            last_err = None
            for rname, rval in (("console", E_CONSOLE), ("multimedia", E_MULTIMEDIA), ("communications", E_COMMUNICATIONS)):
                ok, err = _call(rname, rval)
                results[rname] = ok
                if not ok:
                    ok_all = False
                    last_err = err
            if not ok_all:
                _dbg(f"SetDefaultEndpoint failed for some roles: {results}")
                details = ", ".join([f"{k}={'ok' if v else 'fail'}" for k, v in results.items()])
                raise RuntimeError(f"SetDefaultEndpoint failed for roles: {details}. Underlying error: {last_err}")
        else:
            policy.SetDefaultEndpoint(device_id, ROLES[role])
    _dbg("SetDefaultEndpoint done")
    
def _is_device_active(device_id):
    with _com_context():
        for flow in (E_RENDER, E_CAPTURE):
            try:
                _, coll = enum_endpoints(flow, DEVICE_STATE_ACTIVE)
                for i in range(coll.GetCount()):
                    if coll.Item(i).GetId() == device_id:
                        return True
            except Exception:
                pass
    return False
    
def enum_endpoints(flow, state_mask):
    with _com_context():
        enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, IMMDeviceEnumerator, CLSCTX_ALL)
        collection = enumerator.EnumAudioEndpoints(flow, state_mask)
        return enumerator, collection
        
def get_default_ids(enumerator):
    defaults = {"Render": {}, "Capture": {}}
    for flow_name, flow in [("Render", E_RENDER), ("Capture", E_CAPTURE)]:
        for role_name, role_val in [
            ("console", E_CONSOLE),
            ("multimedia", E_MULTIMEDIA),
            ("communications", E_COMMUNICATIONS),
        ]:
            try:
                dev = enumerator.GetDefaultAudioEndpoint(flow, role_val)
                defaults[flow_name][role_name] = dev.GetId()
            except Exception:
                defaults[flow_name][role_name] = None
    return defaults
    
def _friendly_names_by_id():
    """
    Build {device_id: FriendlyName} using pycaw objects.
    Why this is preferred:
      AudioUtilities.GetAllDevices() is typically safe and avoids the raw PropertyStore
      path, which is more sensitive to COM Release timing and GC edge cases.
    """
    names = {}
    try:
        with _com_context():
            for dev in AudioUtilities.GetAllDevices():
                try:
                    dev_id = getattr(dev, "id", None) or dev.GetId()
                except Exception:
                    continue
                try:
                    fn = getattr(dev, "FriendlyName", None)
                except Exception:
                    fn = None
                if dev_id and fn:
                    names[dev_id] = fn
    except Exception:
        pass
    return names
    
def _safe_friendly_name_from_device(dev):
    """
    Read PKEY_Device_FriendlyName from an IMMDevice via IPropertyStore using cached interfaces.
    Why this exists (fallback path):
      - Some environments may not provide FriendlyName via pycaw objects.
      - Raw PropertyStore reads are more direct and can work even when higher-level
        wrappers fail, but they must be done carefully due to COM/GC interactions.
    Key stability tricks used here:
      - Temporarily disable GC to avoid comtypes finalizers running Release() while
        raw pointers are live.
      - Explicit AddRef/Release around the IPropertyStore pointer to ensure refcount
        remains correct regardless of GC timing.
      - Robust string extraction from PROPVARIANT because comtypes can expose pwszVal
        in different shapes (pointer vs Python string).
    """
    _dbg("FriendlyName: enter (_safe_friendly_name_from_device)")
    try:
        import sys, gc
        if not sys.platform.startswith("win"):
            return None
        
        # Get cached interface definitions
        interfaces = _get_property_store_interfaces()
        PROPVARIANT = interfaces["PROPVARIANT"]
        PROPERTYKEY = interfaces["PROPERTYKEY"]
        PIPS = interfaces["PIPS"]
        VT_LPWSTR = interfaces["VT_LPWSTR"]
        HRESULT_T = interfaces["HRESULT_T"]
        
        # Pause GC so comtypes __del__ won't run Release while we hold raw pointers
        gc_was_enabled = gc.isenabled()
        if gc_was_enabled:
            try:
                gc.disable()
            except Exception:
                gc_was_enabled = False
        try:
            ps_unknown = dev.OpenPropertyStore(STGM_READ)
            # Balance COM refcount explicitly while we use the raw vtable
            did_addref = False
            try:
                try:
                    ps_unknown.AddRef()
                    did_addref = True
                except Exception:
                    pass
                ps_ptr_val = ctypes.cast(ps_unknown, ctypes.c_void_p).value
                if not ps_ptr_val:
                    return None
                
                _dbg(f"FriendlyName: IPropertyStore raw=0x{ps_ptr_val:016X} (AddRef before use)")
                
                ps_iface = ctypes.cast(ctypes.c_void_p(ps_ptr_val), PIPS)
                PKEY_Device_FriendlyName = PROPERTYKEY(GUID("{a45c254e-df1c-4efd-8020-67d146a850e0}"), 14)
                PKEY_Device_DeviceDesc   = PROPERTYKEY(GUID("{a45c254e-df1c-4efd-8020-67d146a850e0}"), 2)
                
                ole32 = ctypes.OleDLL("ole32.dll")
                PropVariantClear = ole32.PropVariantClear
                PropVariantClear.restype = HRESULT_T
                PropVariantClear.argtypes = (ctypes.POINTER(PROPVARIANT),)
                
                def _read_ptr_or_str(val):
                    if isinstance(val, str):
                        return val
                    if val:
                        try:
                            return ctypes.wstring_at(val)
                        except Exception:
                            return None
                    return None
                
                def _pv_read_lpwstr(pv):
                    try:
                        s = _read_ptr_or_str(getattr(pv, "pwszVal", None))
                        if s: return s
                    except Exception: pass
                    try:
                        val = getattr(pv, "value", None)
                        if val is not None:
                            s = _read_ptr_or_str(getattr(val, "pwszVal", None))
                            if s: return s
                    except Exception: pass
                    try:
                        data = getattr(pv, "data", None)
                        if data is not None:
                            s = _read_ptr_or_str(getattr(data, "pwszVal", None))
                            if s: return s
                    except Exception: pass
                    return None
                
                def _get_string_prop(pkey):
                    pv = PROPVARIANT()
                    try:
                        hr = ps_iface.contents.lpVtbl.contents.GetValue(ps_iface, byref(pkey), byref(pv))
                        if hr == 0 and getattr(pv, "vt", 0) == VT_LPWSTR:
                            s = _pv_read_lpwstr(pv)
                            if s:
                                return s.strip("\x00 ").strip()
                    finally:
                        try:
                            PropVariantClear(byref(pv))
                        except Exception:
                            pass
                    return None
                
                name = _get_string_prop(PKEY_Device_FriendlyName)
                if not name:
                    name = _get_string_prop(PKEY_Device_DeviceDesc)
                if name:
                    _dbg(f"FriendlyName: got='{name}'")
                    return name
            finally:
                # Balance the AddRef we did above so refcount is correct no matter when GC runs
                if did_addref:
                    try:
                        ps_unknown.Release()
                    except Exception:
                        pass
        except Exception:
            pass
        finally:
            # Re-enable GC if it was enabled initially
            if gc_was_enabled:
                try:
                    gc.enable()
                except Exception:
                    pass
            _dbg("FriendlyName: leave (released, GC re-enabled)")
    except Exception:
        pass
    # Fallbacks: ID or None
    try:
        return dev.GetId()
    except Exception:
        return None
        
def list_devices(include_all=False):
    """
    Returns list of devices with fields: id, name, flow, state, isDefault flags.
    Naming strategy:
      We build a name map via AudioUtilities.GetAllDevices() and use it for device names.
      This is typically safer than opening PropertyStore per-device (raw vtable path),
      which is more sensitive to COM/GC edge cases.
    """
    _dbg(f"list_devices: include_all={include_all}")
    with _com_context():
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            
            enumerator_for_defaults = CoCreateInstance(CLSID_MMDeviceEnumerator, IMMDeviceEnumerator, CLSCTX_ALL)
            defaults = get_default_ids(enumerator_for_defaults)
            state_mask = DEVICE_STATE_ALL if include_all else DEVICE_STATE_ACTIVE
            
            out = []
            
            for flow_name, flow in [("Render", E_RENDER), ("Capture", E_CAPTURE)]:
                _dbg(f"Enum flow={flow_name}")
                enumerator, coll = enum_endpoints(flow, state_mask)
                for i in range(coll.GetCount()):
                    dev = coll.Item(i)
                    dev_id = dev.GetId()
                    
                    # Use safe friendly name directly to avoid enumerating inactive devices
                    name = _safe_friendly_name_from_device(dev) or dev_id
                    
                    state_str = "active"
                    
                    # If include_all is enabled, decode Windows device state flags.
                    if include_all:
                        try:
                            st = dev.GetState()
                            if st != DEVICE_STATE_ACTIVE:
                                parts = [label for bit, label in DEVICE_STATES.items() if st & bit]
                                state_str = ",".join(parts) if parts else "unknown"
                        except Exception:
                            state_str = "unknown"
                            
                    is_default = {
                        "console": dev_id == defaults[flow_name]["console"],
                        "multimedia": dev_id == defaults[flow_name]["multimedia"],
                        "communications": dev_id == defaults[flow_name]["communications"],
                    }
                    out.append({
                        "id": dev_id,
                        "name": name,
                        "flow": flow_name,
                        "state": state_str,
                        "isDefault": is_default,
                    })
            _dbg(f"list_devices: total={len(out)}")
            return out
            
def find_devices_by_selector(devices, dev_id=None, name_substr=None, flow=None, regex=False):
    """
    Returns list of devices matching selector.
    """
    if not dev_id and not name_substr:
        return []
        
    def match(d):
        if flow and d["flow"].lower() != flow.lower():
            return False
        if dev_id:
            return d["id"] == dev_id
        if name_substr:
            if regex:
                return re.search(name_substr, d["name"], re.IGNORECASE) is not None
            return name_substr.lower() in d["name"].lower()
        return False
        
    return [d for d in devices if match(d)]
    
def _sort_and_tag_gui_indices(devices):
    """
    Sort devices by name within each flow exactly like the GUI, and tag each
    item with d['guiIndex'] (0-based within its flow).
    Returns {'Render': [list], 'Capture': [list]} and also mutates 'devices'
    to include 'guiIndex' for convenience.
    """
    buckets = {"Render": [], "Capture": []}
    for d in devices:
        buckets[d["flow"]].append(d)
        
    for flow in buckets:
        buckets[flow].sort(key=lambda x: x["name"].lower())
        for i, d in enumerate(buckets[flow]):
            d["guiIndex"] = i
            
    return buckets
    
def _pretty_matches_msg(label, matches):
    """
    Print a small list of candidates in GUI order to help the user pick
    """
    # Do not re-tag indices here; use the global guiIndex that must already be set.
    buckets = {"Render": [], "Capture": []}
    for d in matches:
        if d["flow"] in buckets:
            buckets[d["flow"]].append(d)
            
    lines = []
    for flow in ("Render", "Capture"):
        for d in sorted(buckets[flow], key=lambda x: x.get("guiIndex", -1)):
            flags = [k for k, v in d["isDefault"].items() if v]
            lines.append(f"  [{flow} idx {d.get('guiIndex', '?')}] {d['name']}  id={d['id']}  defaults={','.join(flags) if flags else '-'}")
    return f"Multiple {label} matches:\n" + "\n".join(lines)
    
def _select_by_name_active_only(flow_name, name_text, index, regex):
    """
    Interpret --index using the same GUI order (sorted by name within flow).
    Only considers active devices. Returns (device_dict, None) or (None, error).
    This ensures CLI selection matches the GUI ordering so users can share the same index.
    """
    label = "playback" if flow_name == "Render" else "recording"
    active_devices = list_devices(include_all=False)
    
    candidates = [d for d in active_devices if d["flow"] == flow_name]
    
    buckets = _sort_and_tag_gui_indices(candidates)
    ordered = buckets[flow_name]
    
    if name_text:
        if regex:
            pat = re.compile(name_text, re.IGNORECASE)
            ordered = [d for d in ordered if pat.search(d["name"])]
        else:
            ordered = [d for d in ordered if name_text.lower() in d["name"].lower()]
            
    if not ordered:
        return None, f"ERROR: {label} device not found (active only)"
        
    if index is None and len(ordered) > 1:
        return None, _pretty_matches_msg(label, ordered) + "\nUse --index to disambiguate."
        
    if index is not None:
        for d in ordered:
            if d.get("guiIndex") == index:
                return d, None
        return None, f"ERROR: --index {index} does not match any active {label} device in GUI order."
        
    return ordered[0], None
    
def set_endpoint_mute(device_id, mute_state):
    # Mute/unmute via IAudioEndpointVolume.
    # Some COM wrappers return tuples; setters generally throw on failure.
    with _com_context():
        for flow in (E_RENDER, E_CAPTURE):
            _, coll = enum_endpoints(flow, DEVICE_STATE_ACTIVE)
            for i in range(coll.GetCount()):
                dev = coll.Item(i)
                if dev.GetId() == device_id:
                    try:
                        vol_iface = dev.Activate(IAudioEndpointVolume._iid_, CLSCTX_ALL, None)
                        vol = ctypes.cast(vol_iface, ctypes.POINTER(IAudioEndpointVolume))
                        vol.SetMute(mute_state, None)
                        return True
                    except Exception:
                        return False
    return False
    
def get_endpoint_mute(device_id):
    # Read mute state via IAudioEndpointVolume.
    # Depending on comtypes/pycaw version, GetMute may return:
    #   - a bool/int directly, or
    #   - a one-element tuple, or
    #   - require an out-parameter BOOL pointer.
    with _com_context():
        for flow in (E_RENDER, E_CAPTURE):
            _, coll = enum_endpoints(flow, DEVICE_STATE_ACTIVE)
            for i in range(coll.GetCount()):
                dev = coll.Item(i)
                if dev.GetId() == device_id:
                    vol_iface = dev.Activate(IAudioEndpointVolume._iid_, CLSCTX_ALL, None)
                    vol = ctypes.cast(vol_iface, ctypes.POINTER(IAudioEndpointVolume))
                    try:
                        ret = vol.GetMute()
                        if isinstance(ret, tuple):
                            ret = ret[0]
                        return bool(ret)
                    except Exception:
                        try:
                            from ctypes import wintypes
                            b = wintypes.BOOL()
                            vol.GetMute(ctypes.byref(b))
                            return bool(b.value)
                        except Exception:
                            return None
    return None
    
def get_endpoint_volume(device_id):
    # Read master volume scalar via IAudioEndpointVolume.
    # Return normalized integer 0..100 for stable CLI/GUI JSON.
    # Similar to GetMute, GetMasterVolumeLevelScalar may return tuple or require out param.
    with _com_context():
        for flow in (E_RENDER, E_CAPTURE):
            _, coll = enum_endpoints(flow, DEVICE_STATE_ACTIVE)
            for i in range(coll.GetCount()):
                dev = coll.Item(i)
                if dev.GetId() == device_id:
                    vol_iface = dev.Activate(IAudioEndpointVolume._iid_, CLSCTX_ALL, None)
                    vol = ctypes.cast(vol_iface, ctypes.POINTER(IAudioEndpointVolume))
                    try:
                        ret = vol.GetMasterVolumeLevelScalar()
                        if isinstance(ret, tuple):
                            ret = ret[0]
                        return max(0, min(100, int(round(float(ret) * 100.0))))
                    except Exception:
                        try:
                            f = ctypes.c_float()
                            vol.GetMasterVolumeLevelScalar(ctypes.byref(f))
                            return max(0, min(100, int(round(float(f.value) * 100.0))))
                        except Exception:
                            return None
    return None
    
def set_endpoint_volume(device_id, level_percent):
    # Set master volume scalar via IAudioEndpointVolume.
    # We convert 0..100 into 0.0..1.0 scalar and clamp for safety.
    level = max(0.0, min(1.0, float(level_percent) / 100.0))
    with _com_context():
        for flow in (E_RENDER, E_CAPTURE):
            _, coll = enum_endpoints(flow, DEVICE_STATE_ACTIVE)
            for i in range(coll.GetCount()):
                dev = coll.Item(i)
                if dev.GetId() == device_id:
                    try:
                        vol_iface = dev.Activate(IAudioEndpointVolume._iid_, CLSCTX_ALL, None)
                        vol = ctypes.cast(vol_iface, ctypes.POINTER(IAudioEndpointVolume))
                        vol.SetMasterVolumeLevelScalar(level, None)
                        return True
                    except Exception:
                        return False
    return False
    
def _verify_effect_only(device_id, flow, expected_enabled, timeout=2.5, interval=0.2, consecutive=2):
    """
    Windows-only verification for fallback paths: require PropertyStore Disable_SysFx match expected.
    Returns (ok, verifiedBy, finalState).
    verifiedBy meaning:
      - "windows-live(ps)" indicates the result was verified by reading the live
        Windows PropertyStore Disable_SysFx value (not vendor INI state).
    """
    import time as _time
    want = True if expected_enabled else False
    ok_streak = 0
    last_state = None
    end = _time.time() + float(timeout)
    while _time.time() < end:
        cur = _get_enhancements_status_propstore(device_id)
        src = "windows-live(ps)"
        last_state = cur
        if cur is not None and cur == want:
            ok_streak += 1
            if ok_streak >= consecutive:
                return True, src, cur
        else:
            ok_streak = 0
        _time.sleep(interval)
    return False, None, last_state

# --- Live endpoint property writes (Windows audio service notified) ---
# A registry write alone changes the stored value but not the audio: the
# AudioEndpointBuilder service keeps its own copy of the endpoint properties
# and the audio engine only reloads its effects (APOs) when a change arrives
# through the Windows property APIs. These helpers push a learned value through
# the same APIs the Sound control panel uses:
#   - Properties / FxProperties:      IPolicyConfig::SetPropertyValue (bFxStore)
#   - FxProperties\{context}\User etc: IAudioSystemEffectsPropertyStore (Windows 11)
# A write is only made when the value Windows reports right now encodes exactly
# like the value in the registry, so the PROPVARIANT encoding is confirmed for
# that value before anything is changed. Otherwise nothing is written here and
# the caller's registry write runs as before.
_LIVE_PKEY_NAME_RE = re.compile(r'^\{([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\},(\d+)$')
_LIVE_CTX_SUBKEY_RE = re.compile(r'^FxProperties\\(\{[0-9a-fA-F-]{36}\})\\(Default|User|Volatile)$', re.IGNORECASE)
_LIVE_VT_I2, _LIVE_VT_I4, _LIVE_VT_BOOL, _LIVE_VT_UI2, _LIVE_VT_UI4, _LIVE_VT_LPWSTR, _LIVE_VT_CLSID = 2, 3, 11, 18, 19, 31, 72
_LIVE_VT_SIZES = {_LIVE_VT_I2: 2, _LIVE_VT_I4: 4, _LIVE_VT_BOOL: 2, _LIVE_VT_UI2: 2, _LIVE_VT_UI4: 4}
_LIVE_IID_POLICY_CONFIG = "{F8679F50-850A-41CF-9C72-430F290290C8}"
_LIVE_CLSID_POLICY_CONFIG = "{870AF99C-171D-4F9E-AF0D-E63DF40C2BC9}"
_LIVE_IID_SFX_PROPERTY_STORE = "{302AE7F9-D7E0-43E4-971B-1F8293613D2A}"
_LIVE_DEFS = None

def _live_defs():
    """Cached raw ctypes definitions (defined once; see stability principle 3)."""
    global _LIVE_DEFS
    if _LIVE_DEFS is not None:
        return _LIVE_DEFS
    CALL = ctypes.WINFUNCTYPE if ctypes.sizeof(ctypes.c_void_p) == 4 else ctypes.CFUNCTYPE
    class PROPERTYKEY(ctypes.Structure):
        _fields_ = (("fmtid", GUID), ("pid", wintypes.DWORD))
    class PV(ctypes.Structure):
        # Full-size PROPVARIANT buffer (header + 16 bytes covers x86 and x64).
        _fields_ = (("vt", ctypes.c_ushort), ("r1", ctypes.c_ushort), ("r2", ctypes.c_ushort),
                    ("r3", ctypes.c_ushort), ("data", ctypes.c_ubyte * 16))
    vp = ctypes.c_void_p
    _LIVE_DEFS = {
        "PROPERTYKEY": PROPERTYKEY,
        "PV": PV,
        "QueryInterface": CALL(ctypes.c_long, vp, POINTER(GUID), POINTER(vp)),
        "Release": CALL(ctypes.c_ulong, vp),
        # IPolicyConfig (Win7+): slot 11 GetPropertyValue, slot 12 SetPropertyValue
        "PC_Get": CALL(ctypes.c_long, vp, wintypes.LPCWSTR, wintypes.BOOL, POINTER(PROPERTYKEY), POINTER(PV)),
        "PC_Set": CALL(ctypes.c_long, vp, wintypes.LPCWSTR, wintypes.BOOL, POINTER(PROPERTYKEY), POINTER(PV)),
        # IMMDevice slot 3 Activate
        "Activate": CALL(ctypes.c_long, vp, POINTER(GUID), wintypes.DWORD, POINTER(PV), POINTER(vp)),
        # IAudioSystemEffectsPropertyStore slots 3/4/5 Open{Default,User,Volatile}PropertyStore
        "OpenStore": CALL(ctypes.c_long, vp, wintypes.DWORD, POINTER(vp)),
        # IPropertyStore slots 5 GetValue, 6 SetValue, 7 Commit
        "PS_Get": CALL(ctypes.c_long, vp, POINTER(PROPERTYKEY), POINTER(PV)),
        "PS_Set": CALL(ctypes.c_long, vp, POINTER(PROPERTYKEY), POINTER(PV)),
        "PS_Commit": CALL(ctypes.c_long, vp),
    }
    return _LIVE_DEFS

def _live_vtbl(ptr_value):
    return ctypes.cast(ctypes.c_void_p(ptr_value), POINTER(POINTER(ctypes.c_void_p))).contents

def _live_release(ptr_value):
    if ptr_value:
        try:
            d = _live_defs()
            d["Release"](_live_vtbl(ptr_value)[2])(ptr_value)
        except Exception:
            pass

def _live_pv_clear(pv):
    try:
        ole32 = ctypes.OleDLL("ole32.dll")
        ole32.PropVariantClear(ctypes.byref(pv))
    except Exception:
        pass

def _live_encode(reg_type, data):
    """
    Registry value -> (vt, payload) as Windows stores endpoint properties:
      REG_DWORD  -> VT_UI4
      REG_SZ     -> VT_LPWSTR (payload is the str)
      REG_BINARY -> serialized PROPVARIANT: VARTYPE in the first 2 bytes, value from byte 8
                    (only fixed-size integer/bool types are handled)
    Returns None if the value cannot be encoded safely.
    """
    import struct
    try:
        if reg_type == winreg.REG_DWORD:
            return _LIVE_VT_UI4, struct.pack("<I", int(data) & 0xFFFFFFFF)
        if reg_type == winreg.REG_SZ:
            return _LIVE_VT_LPWSTR, str(data)
        if reg_type == winreg.REG_BINARY:
            b = bytes(data or b"")
            if len(b) < 8:
                return None
            vt = struct.unpack_from("<H", b, 0)[0]
            size = _LIVE_VT_SIZES.get(vt)
            if size is None or len(b) < 8 + size:
                return None
            return vt, b[8:8 + size]
    except Exception:
        return None
    return None

def _live_pv_matches(pv, enc):
    vt, payload = enc
    if int(pv.vt) != vt:
        return False
    if vt == _LIVE_VT_LPWSTR:
        import struct
        ptr = struct.unpack_from("P", bytes(pv.data), 0)[0]
        return bool(ptr) and ctypes.wstring_at(ptr) == payload
    return bytes(pv.data[:len(payload)]) == payload

def _live_fill_pv(pv, enc, keep):
    """Write an encoded value into a zeroed PV. keep holds buffers that must outlive the call."""
    import struct
    vt, payload = enc
    pv.vt = vt
    if vt == _LIVE_VT_LPWSTR:
        buf = ctypes.create_unicode_buffer(payload)
        keep.append(buf)
        ctypes.memmove(ctypes.addressof(pv.data), struct.pack("P", ctypes.addressof(buf)), ctypes.sizeof(ctypes.c_void_p))
    else:
        ctypes.memmove(ctypes.addressof(pv.data), payload, len(payload))

def _live_read_registry(hives, base, value_name):
    for h in hives:
        hive = winreg.HKEY_LOCAL_MACHINE if str(h).upper() == "HKLM" else winreg.HKEY_CURRENT_USER
        try:
            with winreg.OpenKey(hive, base, 0, winreg.KEY_READ) as key:
                val, typ = winreg.QueryValueEx(key, value_name)
                return val, typ
        except OSError:
            continue
    return None, None

def _push_endpoint_property_live(device_id, flow, subkey, value_name, reg_type, data, hives=("HKLM", "HKCU")):
    """
    Push one learned endpoint property value through the Windows audio APIs so the
    audio service and the effects (APOs) see the change. Returns True only if
    Windows accepted the write. Never raises; on any failure the caller's registry
    write is the only write, as before.
    """
    import sys, gc
    if not sys.platform.startswith("win"):
        return False
    try:
        m = _LIVE_PKEY_NAME_RE.match((value_name or "").strip())
        if not m:
            return False
        sub = (subkey or "").strip().strip("\\")
        ctx_m = _LIVE_CTX_SUBKEY_RE.match(sub)
        if sub.lower() == "fxproperties":
            mode = "policy"
            bfx = True
        elif sub.lower() == "properties":
            mode = "policy"
            bfx = False
        elif ctx_m:
            mode = "sfx"
            bfx = None
        else:
            _dbg(f"live write skipped (unsupported subkey): {subkey}")
            return False
        enc_new = _live_encode(reg_type, data)
        if enc_new is None:
            _dbg(f"live write skipped (unsupported value type): {value_name}")
            return False
        flow_name = "Render" if str(flow).lower().startswith("r") else "Capture"
        guid = _extract_endpoint_guid_from_device_id(device_id)
        if not guid:
            return False
        base = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{flow_name}\{guid}\{sub}"
        cur_val, cur_typ = _live_read_registry(hives or ("HKLM", "HKCU"), base, value_name)
        if cur_typ is None:
            _dbg(f"live write skipped (value not in registry): {sub}\\{value_name}")
            return False
        enc_cur = _live_encode(cur_typ, cur_val)
        if enc_cur is None or enc_cur[0] != enc_new[0]:
            _dbg(f"live write skipped (type mismatch): {sub}\\{value_name}")
            return False

        d = _live_defs()
        pkey = d["PROPERTYKEY"](GUID("{" + m.group(1) + "}"), wintypes.DWORD(int(m.group(2))))
        keep = []
        ok = False
        with _com_context():
            gc_was_enabled = gc.isenabled()
            if gc_was_enabled:
                gc.disable()
            iface = None   # raw interface pointer we own
            store = None   # raw IPropertyStore pointer we own (sfx mode)
            pv_cur = d["PV"]()
            try:
                if mode == "policy":
                    punk = CoCreateInstance(GUID(_LIVE_CLSID_POLICY_CONFIG), interface=IUnknown, clsctx=CLSCTX_ALL)
                    punk_val = ctypes.cast(punk, ctypes.c_void_p).value
                    out = ctypes.c_void_p()
                    iid = GUID(_LIVE_IID_POLICY_CONFIG)
                    hr = d["QueryInterface"](_live_vtbl(punk_val)[0])(punk_val, byref(iid), byref(out))
                    if hr != 0 or not out.value:
                        _dbg(f"live write: IPolicyConfig QI failed hr=0x{hr & 0xFFFFFFFF:08X}")
                        return False
                    iface = out.value
                    vt = _live_vtbl(iface)
                    hr = d["PC_Get"](vt[11])(iface, device_id, bfx, byref(pkey), byref(pv_cur))
                    if hr != 0 or not _live_pv_matches(pv_cur, enc_cur):
                        _dbg(f"live write skipped (Windows value differs from registry) hr=0x{hr & 0xFFFFFFFF:08X} vt={pv_cur.vt}: {sub}\\{value_name}")
                        return False
                    pv_new = d["PV"]()
                    _live_fill_pv(pv_new, enc_new, keep)
                    hr = d["PC_Set"](vt[12])(iface, device_id, bfx, byref(pkey), byref(pv_new))
                    ok = (hr == 0)
                    _dbg(f"live write IPolicyConfig.SetPropertyValue(bFxStore={bfx}) {sub}\\{value_name} hr=0x{hr & 0xFFFFFFFF:08X}")
                else:
                    ctx_guid = GUID(ctx_m.group(1))
                    which = ctx_m.group(2).lower()
                    slot = {"default": 3, "user": 4, "volatile": 5}[which]
                    enumerator = CoCreateInstance(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator, clsctx=CLSCTX_ALL)
                    dev = enumerator.GetDevice(device_id)
                    dev_val = ctypes.cast(dev, ctypes.c_void_p).value
                    act = d["PV"]()
                    act.vt = _LIVE_VT_CLSID
                    import struct
                    keep.append(ctx_guid)
                    ctypes.memmove(ctypes.addressof(act.data), struct.pack("P", ctypes.addressof(ctx_guid)), ctypes.sizeof(ctypes.c_void_p))
                    iid = GUID(_LIVE_IID_SFX_PROPERTY_STORE)
                    out = ctypes.c_void_p()
                    hr = d["Activate"](_live_vtbl(dev_val)[3])(dev_val, byref(iid), 1, byref(act), byref(out))  # CLSCTX_INPROC_SERVER
                    if hr != 0 or not out.value:
                        _dbg(f"live write: IAudioSystemEffectsPropertyStore activate failed hr=0x{hr & 0xFFFFFFFF:08X}")
                        return False
                    iface = out.value
                    ps = ctypes.c_void_p()
                    hr = d["OpenStore"](_live_vtbl(iface)[slot])(iface, 2, byref(ps))  # STGM_READWRITE
                    if hr != 0 or not ps.value:
                        _dbg(f"live write: Open{which}PropertyStore failed hr=0x{hr & 0xFFFFFFFF:08X}")
                        return False
                    store = ps.value
                    vt = _live_vtbl(store)
                    hr = d["PS_Get"](vt[5])(store, byref(pkey), byref(pv_cur))
                    if hr != 0 or not _live_pv_matches(pv_cur, enc_cur):
                        _dbg(f"live write skipped (Windows value differs from registry) hr=0x{hr & 0xFFFFFFFF:08X} vt={pv_cur.vt}: {sub}\\{value_name}")
                        return False
                    pv_new = d["PV"]()
                    _live_fill_pv(pv_new, enc_new, keep)
                    hr = d["PS_Set"](vt[6])(store, byref(pkey), byref(pv_new))
                    if hr == 0:
                        hr = d["PS_Commit"](vt[7])(store)
                    ok = (hr == 0)
                    _dbg(f"live write IAudioSystemEffectsPropertyStore({which}) {sub}\\{value_name} hr=0x{hr & 0xFFFFFFFF:08X}")
            finally:
                _live_pv_clear(pv_cur)
                _live_release(store)
                _live_release(iface)
                if gc_was_enabled:
                    gc.enable()
        return ok
    except Exception as e:
        _dbg(f"live write error: {e}")
        return False

_LISTEN_FMTID = "{24dbb0fc-9311-4b3d-9cf0-18ff155639d4}"

def _policy_config_set_value(device_id, bfx_store, fmtid, pid, enc):
    """
    Set one endpoint property through IPolicyConfig::SetPropertyValue.
    enc is (vt, payload) as produced by _live_encode. Returns True on S_OK.
    Never raises; callers fall back to their older write path on False.
    """
    import gc
    try:
        d = _live_defs()
        pkey = d["PROPERTYKEY"](GUID(fmtid), wintypes.DWORD(int(pid)))
        keep = []
        with _com_context():
            gc_was_enabled = gc.isenabled()
            if gc_was_enabled:
                gc.disable()
            iface = None
            try:
                punk = CoCreateInstance(GUID(_LIVE_CLSID_POLICY_CONFIG), interface=IUnknown, clsctx=CLSCTX_ALL)
                punk_val = ctypes.cast(punk, ctypes.c_void_p).value
                out = ctypes.c_void_p()
                iid = GUID(_LIVE_IID_POLICY_CONFIG)
                hr = d["QueryInterface"](_live_vtbl(punk_val)[0])(punk_val, byref(iid), byref(out))
                if hr != 0 or not out.value:
                    _dbg(f"IPolicyConfig QI failed hr=0x{hr & 0xFFFFFFFF:08X}")
                    return False
                iface = out.value
                pv = d["PV"]()
                _live_fill_pv(pv, enc, keep)
                hr = d["PC_Set"](_live_vtbl(iface)[12])(iface, device_id, bool(bfx_store), byref(pkey), byref(pv))
                _dbg(f"IPolicyConfig.SetPropertyValue {fmtid},{pid} bFxStore={bool(bfx_store)} hr=0x{hr & 0xFFFFFFFF:08X}")
                return hr == 0
            finally:
                _live_release(iface)
                if gc_was_enabled:
                    gc.enable()
    except Exception as e:
        _dbg(f"IPolicyConfig.SetPropertyValue error: {e}")
        return False
