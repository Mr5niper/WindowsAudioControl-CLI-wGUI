# ENGINEERING GUIDE
**audioctl - Windows Audio Control CLI + GUI (PyInstaller EXE)**
**Audience:** Engineers debugging, maintaining, or extending the codebase  
**Platforms:** Windows 10/11  
**Version:** see `version.txt` (single source of truth)
**Build contract:** **Python 3.13.12 required**, **PyInstaller required**

This document is intentionally **not** a usage manual. The README covers commands, examples, and screenshots.  
This file focuses on how the program is built, how it works internally, where it breaks, and how to extend it safely.

---

## 1) Build & runtime contract (non-negotiable)

### 1.1 Python version
- Development/build is pinned to **Python 3.13.12**.
- `BUILD_EXE.bat` performs a hard preflight check:
  - Python is resolved through the `py -3.13` launcher (not the `python` on PATH).
  - build fails if that interpreter is not exactly `3.13.12`.

### 1.2 PyInstaller is required
This project is shipped/tested as a **frozen EXE**. Source-mode runs exist for development parity, but the supported artifact is:
- `dist\audioctl.exe`

Packaging concerns that are *part of the engineering contract*:
- COM-related dynamic imports must be bundled reliably.
- `comtypes._post_coinit*` modules must be present in the frozen app to avoid shutdown/finalization instability.
- `pycaw` and `comtypes` must be collected with PyInstaller (hooks miss things otherwise).

### 1.3 Entry targets and parity
There are three entry paths; they must behave the same:
- **Frozen EXE**: `audioctl.exe` (from `audioctl.py` as PyInstaller script target)
- **Module run**: `python -m audioctl` (via `audioctl/__main__.py`)
- **Direct**: `python audioctl.py`

The *real* entrypoint is always:
- `audioctl.cli.main()`

### 1.4 Build artifacts / metadata
- Windows version info (filevers/prodvers) is defined in version.txt.
- Icon `audio.ico` is embedded and also shipped as data.

---

## 2) Architecture: who owns what (and why)

### 2.1 CLI-first, GUI-as-client
The core design decision:
- **GUI never performs COM/registry operations directly.**
- GUI shells out to the CLI and consumes JSON.

Reason: COM object lifetime + GC timing + thread affinity is a real stability hazard in long-lived GUI processes.  
CLI calls are short-lived and wrap COM init/cleanup per operation.

### 2.2 File breakdown & responsibilities
Logic is strictly partitioned to prevent COM threading deadlock and maintain JSON output integrity.

* **audioctl.py**
    This script is the main entry point that performs environment pre-flight checks (console attachment) and version verification before executing the CLI or GUI modules.

* **audioctl/cli.py**
    This module manages argument parsing, exit code logic, and JSON serialization. It is the "backend" for the GUI.
    *   **New Starting in v1.5.1.2:** Handles conditional JSON payload generation for `listen` commands to preserve backward compatibility while exposing routing info.

* **audioctl/gui.py**
  This Tkinter interface operates as a pure client that executes the CLI via subprocess and parses JSON output.
    *   **Update v1.5.4.0:** Updated "Print CLI commands" logic to use device Names and Indices for echoed text to improve human-readability.
    *   **Console Mirror:** Implements a `Tee` to redirect stdout/stderr into an embedded `ScrolledText` widget.
    *   **Window Logic:** Manages auto-minimization of the external console on launch to reduce clutter.

* **audioctl/cmdline_fmt.py**
    This utility translates GUI state changes into PowerShell-compatible (`.\audioctl.exe`) strings for the console mirroring feature.
    *   **Crucial:** Handles Windows quoting rules and regex-based escaping of `{GUID}` tokens to ensure commands are copy/paste safe in both CMD and PowerShell (Issue #36).

* **audioctl/devices.py**
    This file contains the low-level `pycaw`, `comtypes`, `IPolicyConfig` and `PropertyStore` operations required to manipulate volume, mute, and "Listen to" states.
    *   **Stability:** Implements per-operation `_com_context()` and interface definition caching.
    *   **Live writes:** `_push_endpoint_property_live()` and `_policy_config_set_value()` send endpoint property changes through the Windows audio APIs so the audio engine and the Sound control panel see them (section 6.5).

* **audioctl/vendor_db.py**
    This module handles the `vendor_toggles.ini` database lifecycle and applies learned enhancement/FX toggles: each value goes through the Windows audio API first (via `devices.py`), then the registry write runs as before.

* **audioctl/compat.py**
    This bootstrap shim sets the required COM threading models and must be imported before any audio libraries are loaded to prevent PyInstaller crashes.

* **audioctl/logging_setup.py**
    This configuration directs all log output to `stderr` (or file) to ensure that the CLI's standard output remains a parseable JSON object.

### 2.3 Data flow (canonical)
GUI action → spawn CLI subprocess → CLI resolves device → devices/vendor_db performs operation → CLI prints JSON → GUI parses JSON → updates UI + cache

This is intentional “backend boundary” design. If you bypass it, you will reintroduce COM lifetime instability.

---

## 3) CLI/GUI compatibility contracts (things you must not casually break)

### 3.1 JSON shapes are API
The GUI depends on these commands and expects these keys (minimum):
- `list --json` → `{"devices":[...]}` and devices include `id,name,flow,state,isDefault` plus `guiIndex` tagging behavior.
- `get-device-state` → includes `volume,muted,listenEnabled,enhancementsEnabled,availableFX`.
- `enhancements --list-fx --json` shape (GUI uses it for menus in some paths).
- `listen` payload contract:
    - Standard keys: `id`, `name`, `enabled`.
    - **Conditional keys:** `playbackTargetId` and `playbackTargetName` are ONLY present if requested via arguments (`--playback-target-id` etc).
    - If you add keys unconditionally, you risk breaking parsers expecting the legacy shape.

If you change JSON keys, you must update GUI parsing and any external scripting users.

### 3.2 Prompt strings are API (learn flows)
The GUI has code that matches CLI output text during learn workflows.
If you change the CLI prompt lines, the GUI can stop progressing.
Prompts the GUI relies on (representative):
- MAIN learn:
  - `set 'Audio Enhancements' to ENABLED`
  - `set 'Audio Enhancements' to DISABLED`
- FX learn:
  - `Set the '<fx>' effect to ENABLED`
  - `Now set the '<fx>' effect to DISABLED`
  - `Enable the '<fx>' effect again (second pass)`
  - `Disable the '<fx>' effect again (second pass)`

Rule: if you edit learn text, update the GUI matcher patterns at the same time.

### 3.3 `--index` ordering must match GUI ordering
The CLI uses “GUI order” as:
- sort by `name.lower()` **within each flow bucket**
- assign `guiIndex` 0..N per flow

Commands that accept `--index` use this same ordering to disambiguate. This is why “index N” is stable between CLI and GUI.

---

## 4) GUI internals (what actually happens)

### 4.1 How device list is built
On Refresh:
1. GUI runs:
   - `audioctl list --json` (the GUI shows active devices only; the "Show disabled/disconnected" toggle was removed in v1.5.0.0, so `--all` is never added)
2. GUI splits devices by `flow` into:
   - Render group
   - Capture group
3. GUI inserts group header rows + device rows into the Treeview.
4. GUI does *not* trust internal COM state-everything comes from CLI output.

Important: the GUI currently displays its own per-group index in the Treeview, but the CLI also tags `guiIndex`. The contract that matters for CLI disambiguation is the CLI’s GUI-order index semantics (name-sorted per flow).

### 4.2 device_state_cache: why it exists
The context menu labels depend on state:
- Mute vs Unmute
- Enable vs Disable Listen (Capture only)
- Enable vs Disable Enhancements (vendor-only)
- FX menu entries (Enable/Disable per FX)

Querying each of these by spawning a CLI process on every right click is slow and sometimes blocks on drivers.  
So the GUI maintains:
- `device_state_cache[device_id] = (get-device-state JSON)`

### 4.3 Incremental state population (non-blocking)
After refresh builds the Treeview:
- GUI schedules repeated calls (one device per tick):
  - `audioctl get-device-state --id <id> --flow <flow>`
This is intentionally incremental so the UI doesn’t freeze.

### 4.4 Context menu build logic (stale-cache resistant)
When you right-click:
1. Build menu immediately using cached state if present.
2. Then do a **single quick probe** before showing the menu:
   - `run_audioctl_quick_json(["get-device-state", ...], timeout=0.75)`
3. Update menu labels with that “just-in-time” state.

This is the compromise between:
- responsiveness (don’t block UI)
- correctness (reduce stale labels)

### 4.5 GUI actions: how state is kept consistent
After GUI performs a mutating action (mute/listen/enhancements/fx):
- It updates the relevant portion of the cached state immediately via `_ensure_device_state_entry`
- It does **not** wait for the background refresh to catch up before showing the updated label next time

This is why you must keep `get-device-state` shape stable: the cache is treated as the canonical model.

### 4.6 Learn workflows (what the GUI really does)
There are two mechanisms in the codebase:

**A) Messagebox-driven interactive runner (currently used for main learn + FX learn)**
- `run_audioctl_interactive(...)` spawns CLI with stdin/stdout pipes
- reads stdout line-by-line
- when a prompt substring appears, shows a dialog
- when user clicks OK, writes `\n` to CLI stdin to continue

**B) LearnRunner (non-blocking, char-wise streaming)**
- `LearnRunner` reads stdout/stderr character-by-character
- detects prompt text even if it does not end with newline
- can auto-confirm the CLI confirmation prompt by sending `I UNDERSTAND\n` once
- designed to avoid freezing the Tk thread

Engineering note:
- If learn prompts ever stop ending in newlines, mechanism (A) becomes unreliable and you should move learn flows to (B).

### 4.7 “Print CLI commands” suppression during learn
During learn workflows, GUI disables “Print CLI commands” to avoid spamming stdout while the CLI is also running interactive output.

### 4.8 Embedded Console Mirroring
The GUI contains a `ScrolledText` widget docked at the bottom.
- **Teeing:** On startup, `gui.py` installs a `_Tee` object that wraps `sys.stdout` and `sys.stderr`.
- **Thread Safety:** The Tee writes to the original stream (console) immediately, but queues writes to the Tkinter widget via `root.after_idle`. This prevents threading violations in Tkinter.
- **Context Menu:** The console has a specialized Right-Click menu ("Copy") that only appears/enables when text is actually selected.

### 4.9 Console Window Management (Auto-Hide)
When built as a console app (to support CLI usage), Windows spawns a cmd window.
- **Behavior:** `gui.py` calls `_minimize_console_window_best_effort` on launch.
- **Mechanism:** It uses `GetConsoleWindow` and `ShowWindow(hwnd, SW_HIDE)` (changed from `SW_MINIMIZE` in v1.5.3.0, which left a small floating block on the desktop).
- **Goal:** Keep the process alive (for CLI/logging) but hide the visual clutter from the user unless they explicitly look for it.

---

## 5) COM and GC safety rules (the part that prevents crashes)

### 5.1 Never do long-lived COM in the GUI
GUI must stay “pure Tk” + subprocess calls.  
If you add a GUI feature and you import `devices.py` for direct COM calls, you will eventually get:
- hard crashes (access violations)
- unraisable exceptions at shutdown
- COM apartment/thread mismatch issues

### 5.2 `_com_context()` is the correct COM lifetime model
`devices.py` uses:
- thread-local refcounted `CoInitialize()` / `CoUninitialize()`

Rules:
- Every COM entrypoint should run inside `_com_context()`
- Nested helpers must not `CoUninitialize` early
- Errors are best-effort; return values indicate success/failure

### 5.3 Raw PropertyStore vtable calls must be GC-guarded
Several operations use raw COM vtables via ctypes for stability and layout control:
- Listen enable flag read (and the fallback write)
- Disable_SysFx PropertyStore read/write
- Friendly name fallback reads
- Live property writes through `IPolicyConfig` and `IAudioSystemEffectsPropertyStore`

These operations:
- temporarily disable the Python GC while raw pointers are in use
- clear PROPVARIANTs using `PropVariantClear`
- release every raw interface pointer they obtain

If you touch these paths:
- keep the GC guard pattern
- keep interface definitions cached (see below)
- **any locally defined PROPVARIANT must be full size** (24 bytes on x64, 16 on x86). Windows copies a whole PROPVARIANT into the caller's buffer, so a smaller struct is overrun on every read. comtypes 1.4.x has no `PROPVARIANT`, so the local fallback definitions are the ones actually used.

### 5.3.1 Hand-written COM definitions must match the SDK
`IPolicyConfig` and `IAudioSystemEffectsPropertyStore` are not wrapped by comtypes/pycaw in a usable form. Check every local definition against the Windows SDK headers (`mmdeviceapi.h`) or a probe before relying on it:
- `IPolicyConfig` (Win7+ layout, IID `{F8679F50-...}`) has `ResetDeviceFormat` after `GetDeviceFormat`. `GetPropertyValue` is vtable slot 11 and `SetPropertyValue` slot 12, both with a `BOOL bFxStore` argument (TRUE = `FxProperties`, FALSE = `Properties`).
- pycaw's `IPolicyConfig` omits `bFxStore`; it is only safe for `SetDefaultEndpoint`.
- comtypes returns `[out]` parameters; do not pass them explicitly.

### 5.4 Interface definition caching is mandatory
`devices.py` caches:
- PolicyConfigFx interface definitions
- PropertyStore interface bundle (`_PROPERTY_STORE_INTERFACES_CACHE`)
- PolicyConfig fallback interface definitions
- Live-write vtable prototypes (`_LIVE_DEFS`, via `_live_defs()`)

The reason is not micro-optimization; it is crash prevention:
- repeatedly defining ctypes function prototypes and comtypes interfaces can trigger GC/finalizers at unsafe times in frozen builds.

---

## 6) Registry model (what you should know when debugging)

### 6.1 Endpoint ID vs endpoint GUID
Windows endpoints are identified by a full IMMDevice ID, but MMDevices registry paths are keyed by the GUID embedded in that ID.

Example:
- Endpoint ID:
  - `{0.0.0.00000000}.{83a9be54-901e-4429-993b-c9088e3028a0}`
- Endpoint GUID used in registry paths / INI:
  - `{83a9be54-901e-4429-993b-c9088e3028a0}`

`devices.py` extracts this via:
- `_extract_endpoint_guid_from_device_id()`

### 6.2 MMDevices base paths
Conceptual:
- `HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{Render|Capture}\{GUID}\{FxProperties|Properties}`
- `HKLM\...` same structure

Drivers may store toggles under either:
- `FxProperties`
- `Properties`
- nested plugin keys under FxProperties

### 6.3 Listen toggle touchpoints
- Enable flag: property key `{24dbb0fc-9311-4b3d-9cf0-18ff155639d4},1` (`VT_BOOL`)
- Playback routing target: property key `{24dbb0fc-...},0` (`VT_LPWSTR`), stored under **HKLM Capture ... Properties**
  - empty string means “Default Playback Device”
- Both are written through `IPolicyConfig::SetPropertyValue` (bFxStore = FALSE), so an open Listen tab in the Sound control panel updates live and no Admin rights are needed.
- If that call fails, the older paths run: `IPropertyStore::SetValue` + `Commit` for the enable flag, and a direct HKLM registry write for the target (may require Admin).

### 6.4 Disable_SysFx (diagnostic tooling)
- `PKEY_AudioEndpoint_Disable_SysFx`: fmtid `{1DA5D803-D492-4EDD-8C23-E0C0FFEE7F0E}`, pid `5` (from `mmdeviceapi.h`); stored under `FxProperties`
- Semantics: 0 enhancements ON, 1 enhancements OFF
- Other endpoint properties share this fmtid (e.g. pid 0 = FormFactor), so match the exact value name `{1da5d803-...},5`, never the fmtid prefix.

Runtime toggling does not use these diagnostic helpers. It applies the learned vendor entry; when that entry is Disable_SysFx itself, the value is pushed through `IPolicyConfig` like any other learned value (6.5).

### 6.5 Why registry writes alone do not change audio
The AudioEndpointBuilder service caches endpoint properties, and the audio engine reloads APOs only when a change arrives through the property APIs. A direct registry write changes the stored value (so a registry readback "verifies") but the audio and any open Sound control panel window stay unchanged. Every toggle therefore goes through the Windows API first; see `VENDOR_TOGGLES.md` section 5 for the routing table and skip rules.

When verifying a toggle, measure the audio (e.g. an analyzer) or read through the Windows API; a readback of your own registry write proves nothing.

---

## 7) Vendor toggle engine (how the “real toggles” work)

You have a dedicated Vendor Toggles guide; this section only covers code-level “what matters when extending/debugging”.

### 7.1 Vendor-only runtime policy
For MAIN enhancements toggling:
- if no applicable vendor method matches this endpoint, runtime returns failure (no Windows fallback)

This behavior lives in:
- `vendor_db._apply_enhancements()`

"Vendor-only" means a learned INI entry is required. The write itself goes through the Windows API first and then the registry (`_set_vendor_entry_state()` / `_perform_multi_writes()`).

Registry writes follow the `hives` order stored in the INI entry. `--prefer-hklm` only applies to `--learn-fx`, where it records HKLM before HKCU in the new rule. `--enable/--disable` no longer pass it on (it never had an effect there); it is still accepted on the command line so existing scripts do not break.

### 7.2 “Registry truth” applicability (critical v1.5 behavior)
MAIN selection is based on signature match:
- value exists at the learned `subkey`
- value equals either enable or disable payload

The code path:
- `_find_first_vendor_entry()` → `_main_entry_signature_applies()`

This matters because:
- INI “devices = ...” lists are not sufficient to guarantee correctness at runtime
- entries are treated as a rule library; the registry decides what applies

### 7.3 FX discovery is not only “devices list”
FX listing does:
1. include FX where endpoint GUID is explicitly listed in the section `devices = ...`
2. also include FX whose live registry signature matches (even if GUID not listed)

This is why FX can appear “magically” after driver changes even before the INI is updated.

### 7.4 Multi-write FX verification model
Multi-write FX state isn’t always readable from one value.
`_read_decider_state()` attempts:
- quorum voting across write blocks
- fallback “best signal” (prefers FxProperties + DWORD-like toggles)

The GUI uses a **fast** read variant for responsiveness:
- `_fast_read_vendor_entry_state()`

### 7.5 FX delete behavior (bucket-safe)
`--delete-fx` removes this device’s association from a bucket without deleting the bucket section (buckets may be shared across devices).  
This logic is in:
- `_delete_fx_for_guid()`

---

## 8) Logging & diagnostics (how to debug real bugs)

### 8.1 Logging model
Logging is lazy and best-effort:
- importing logging module must not do file I/O
- logging must not crash the program even if the filesystem is locked down

Log file name:
- `audioctl_gui.log`

Location:
- prefers EXE directory if writable
- else falls back to a temp directory (`%TEMP%\audioctl\audioctl_gui.log` style behavior)

### 8.2 Enable debug logs
Set:
- `AUDIOCTL_DEBUG=1`

This turns on `_dbg(...)` breadcrumbs especially useful for:
- COM pointer creation timing
- enumeration sequences
- suspicious failures that disappear when run under a debugger

### 8.3 Use discovery tools for vendor issues
If “Enhancements toggle failed” or “no vendor method”:
- `diag-mmdevices` to dump current registry reality for the endpoint
- `discover-enhancements` to produce A/B snapshots + diff report + JSON bundle

These tools are designed to create sharable artifacts when debugging user machines.

---

## 9) Extending audioctl safely (engineering checklists)

### 9.1 Adding a new CLI command
- Implement selection using the standard active-only path and GUI-order indices.
- Output a stable JSON object (single top-level key).
- Use exit codes consistently (0/1/3/4).
- Do not introduce global `CoInitialize` in `cli.py`.
- **Formatting:** If you add flags, ensure `cmdline_fmt.py` handles any new quoting requirements (e.g., if you add a flag that takes a GUID).

### 9.2 Adding a new GUI feature
- Must call the CLI via subprocess (`run_audioctl` / `run_audioctl_quick_json`).
- Must be tolerant of timeouts and failures (do not freeze UI).
- If action changes state, update `device_state_cache` immediately (don’t rely on background refresh).

### 9.3 Changing learn workflows
- Treat CLI prompt strings as API. If changed:
  - update GUI match patterns
  - prefer `LearnRunner` if prompts might not end in newlines

### 9.4 Vendor DB schema changes
- Keep INI parsing backward compatible:
  - tolerate missing keys
  - default conservatively
- Update both:
  - “full read/verify” path
  - “fast read” path used by GUI

---

## 10) Common engineering failure modes (and what to do)

### 10.1 Frozen EXE works in source but fails when frozen
Likely cause:
- missing dynamic imports / hiddenimports for comtypes/pycaw modules

Fix:
- ensure `collect_all('pycaw')` and `collect_all('comtypes')` remain in build
- ensure `comtypes._post_coinit*` hiddenimports remain

### 10.2 Random crashes on exit / unraisable exceptions
Likely cause:
- COM Release during GC finalization with raw pointers in play
- late import of comtypes cleanup modules in frozen build

Fix:
- preserve compat forced imports (`comtypes._post_coinit*`)
- preserve GC guards around vtable calls
- keep interface definitions cached

### 10.3 GUI labels wrong (Mute/Listen/Enhancements/FX)
Likely cause:
- stale `device_state_cache` or quick probe timed out

Debug:
- run `get-device-state` manually for that endpoint
- increase quick probe timeout only if you accept UI lag
- confirm device ID stability and that you’re querying the correct flow

### 10.4 Check box / state changes but the audio does not
Likely cause:
- the value was written to the registry only; the Windows API write was skipped or failed

Debug:
- run with `AUDIOCTL_DEBUG=1` and read the `live write` lines in `audioctl_gui.log` (`VENDOR_TOGGLES.md` 5.2)
- `skipped (value not in registry)`: toggle the setting once in the Windows UI so the driver creates the value, then retry
- confirm with an audio measurement, not a registry readback

### 10.5 “Enhancements shows enabled when unknown”
This is an intentional UI policy in `get-device-state`/`get-enhancements`:
- if a vendor method exists but read is inconclusive, default-assume enabled (`true`)

If you change this, you must update GUI expectations (and you may make UI feel wrong on drivers that only store “disabled” markers).

---
