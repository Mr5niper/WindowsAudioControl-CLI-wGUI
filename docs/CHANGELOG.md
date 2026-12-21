# AUDIOCTL.PY CHANGELOG
## Unreleased
### Fixes
- **Enhancements and FX toggles now change the audio:** Learned toggles were written straight into the MMDevices registry. The AudioEndpointBuilder service and the audio engine never saw those writes, so the state reported by audioctl changed while the audio did not (confirmed on an APx515). Each learned value is now sent through the Windows audio API first, then the registry is written as before:
  - `Properties` / `FxProperties` → `IPolicyConfig::SetPropertyValue`.
  - `FxProperties\{context}\User|Default|Volatile` → `IAudioSystemEffectsPropertyStore` (Windows 11).
  - The API write only happens when the value Windows reports matches the registry value, so the encoding is confirmed first; otherwise only the registry is written, as before. See `VENDOR_TOGGLES.md` section 5.
  - An open Sound control panel window now updates live when Enhancements are toggled.
- **Listen to this device updates the Sound control panel live:** The Listen check box and playback target are now set through `IPolicyConfig::SetPropertyValue`, so an open Listen tab updates while you watch, and setting the playback target does not normally need Administrator rights. The previous property store / registry writes remain as a fallback.
- **Diagnostics read the real Disable_SysFx value:** `diag-sysfx`, `discover-enhancements` and learn snapshots used the wrong property key (`{e4870e26-...},2`). They now use `PKEY_AudioEndpoint_Disable_SysFx` (`{1da5d803-d492-4edd-8c23-e0c0ffee7f0e},5`) and match the exact value name.
- **PolicyConfigFx diagnostic reads fixed:** The local `IPolicyConfigFx` definition was missing `ResetDeviceFormat`, so later methods were called through the wrong vtable slot, and `GetPropertyValue` was called in a way comtypes rejects. `enhancementsEnabled_live_com` in `diag-sysfx` now returns a real value instead of always `null`.
- **PROPVARIANT buffer overrun:** The locally defined PROPVARIANT used for property store reads (Listen state, device names, diagnostics) was 16 bytes on 64-bit Windows instead of 24, so every read wrote 8 bytes past the buffer. Both local definitions are now full size.
- **`--vendor-ini` is honored for the main Enhancements toggle:** `enhancements --enable/--disable` checked the default INI to decide whether a toggle exists, so pointing `--vendor-ini` at another INI failed with "No vendor toggle available". `get-device-state --vendor-ini` likewise read `enhancementsEnabled` from the default INI. Both now use the given INI; without `--vendor-ini` nothing changes.

### Changes
- **`--prefer-hklm` is now documented for `--learn-fx` only:** It never had an effect on `enhancements --enable/--disable` (registry writes follow the `hives` order in the learned entry). It is no longer passed on there and was removed from those command templates and the help text. It is still accepted so existing scripts do not break.
- **Dark title bar in Dark theme:** In Dark mode the GUI asks Windows to draw the window title bar dark (`DWMWA_USE_IMMERSIVE_DARK_MODE`, Windows 10 1809+ / 11), for the main window and its dialogs. Light and System keep the standard title bar. Switching themes updates it immediately.
- **GUI opens at its final size:** The main window used to appear narrow and then widen once the device list loaded, which left a partial 1px line under the title bar on scaled displays. The window now stays hidden until it is sized to the device list, then appears.
- **Dark popups and messages:** The Set Volume, Learn Enhancements chooser and Learn windows now keep their dark title bar (Tk rebuilt the window frame after it was set, which dropped it). In Dark mode every message (info, warning, error, Yes/No, OK/Cancel) is shown in a dark dialog with a dark title bar, the same buttons, default button, Enter/Esc keys, sound and answer as the Windows message box. Light and System still use the standard Windows message box.

### Documentation
- README, Engineering Guide and Vendor Toggles guide updated for the Windows-API write path, the corrected Disable_SysFx key, actual multiple-match messages, `wait` exit codes, and `--prefer-hklm`. Build guide corrected (`py -3.13`, persistent `.\venv`, step numbering).

### Compatibility
- No CLI commands, output shapes or exit codes changed. Scripts that pass `--prefer-hklm` with `--enable/--disable` keep working.

---

## v1.5.5.0 - [current]
### GUI Themes
- **Dark / Light / System theme system:** Added a theme selector in the GUI top bar that restyles the entire interface. Dark and Light use the `clam` ttk theme for full color control; System follows the native Windows theme.
  - Theming covers ttk widgets plus the classic widgets ttk cannot normally reach: the console text widget and its tags, native menus, and Toplevel dialogs.
  - The window is re-fit after applying a theme so the status bar is never clipped.
  - The selected theme is saved and restored on the next launch.

### Theme Persistence
- **Config line in the log:** The chosen theme is stored on the first line of the existing log file (`read_log_config` / `write_log_config`).
  - Written via an in-place rewrite (`r+`, seek/write/truncate) rather than `os.replace()`, because the logger holds an open handle on the log on Windows and `os.replace()` cannot swap a file that has an open handle. Existing log history is preserved.

### GUI Polish
- Console scrollbar now follows the active theme instead of always rendering light on Windows (swapped the classic `tk.Scrollbar` for a themed `ttk.Scrollbar` on the same yview wiring).
- Light mode uses grey selection/hover accents to stay visually distinct from System's native blue.
- Combobox dropdown list recolored via Tcl so it follows theme switches.
- Fixed stray white hover/select blocks on radio buttons (Learn Enhancements dialog), the combobox arrow hover, and the Treeview focus border.
- Right-click, FX, and console context menus themed per mode with disabled items dimmed.
- Theme combobox set `takefocus=0` with a FocusIn safety net so it never shows a stray highlight, while still opening and selecting normally.

### Set Volume Dialog
- Added a minimum width floor so the slider is the same size across short and long device names.
- Centered the device name label above the slider.

### Build
- **BUILD_EXE.bat now resolves Python via the `py -3.13` launcher** instead of the bare `python` command on PATH, so the build works on machines where a different Python version owns PATH. The required patch version is still enforced, and the venv is created with the launcher's interpreter.

### Compatibility
- Looks-only release. No CLI commands, behavior, output, or device operations changed. Existing scripts and integrations are unaffected.

---

## v1.5.4.1
### CLI Help & UX
- **Unified Help Formatting:** Reworked CLI help output to use a cleaner, more readable layout across the root command and all subcommands.
  - Replaced the default argparse `{cmd1,cmd2,...}` display with a simplified `COMMAND` listing.
  - Standardized section spacing and alignment for improved readability.
  - Applied the same custom help style to both the root parser and all subcommands [1].

- **Aligned Multi-Column Help Output:** Improved option formatting so help output is easier to scan.
  - Split option help into aligned columns for flags, metavar/example values, and descriptions.
  - Widened help columns so command names, option flags, and metavars line up more cleanly.

- **Complete Public Argument Descriptions:** Added missing help text for public CLI arguments so help sections no longer show blank description fields.
  - Improved consistency across subcommand help screens.
  - Keeps public command help self-documenting and easier to understand [1].

- **Hidden Internal Helper Command:** Removed the internal `vendor-ini-append` helper from user-facing help output.
  - This command remains available internally for GUI/elevated workflows.
  - Prevents the helper from appearing as if it were a supported public command [1][2].

### Fixes
- **Ghost Command Help Output:** Fixed the issue where `audioctl -h` displayed the internal `vendor-ini-append` helper in the public subcommand list [1].
- **Argparse Suppression Artifact:** Eliminated the confusing `==SUPPRESS==` text that appeared beside the hidden internal helper in help output [1].
- **Blank Help Descriptions:** Fixed missing parser help text that caused some public options to render with empty description columns in subcommand help [1].
- **Consistent Help Presentation:** Help output now uses the same cleaner listing style, spacing, and alignment throughout the CLI [1].

---

## v1.5.4.0

### GUI & CLI Mirroring
Friendly Command Echoing: Updated the "Print CLI commands" feature to use device Names and Indices (matching the GUI list order) instead of internal GUID strings. This ensures echoed commands are human-readable and can be copy-pasted directly into a terminal.

---

## v1.5.3.0

### Vendor Engine Upgrades
- **Profile-Aware Universal Spoofing:** Upgraded the multi-write FX engine to intelligently group writes into distinct device "profiles". When a new device is discovered, the engine scores the live registry to find the best-fit profile and strictly applies only the relevant writes.
- **Universal Fallback:** Guaranteed backwards compatibility for older INI rules. If a device doesn't match a specific profile, the engine safely falls back to evaluating all writes collectively.
- **Zero-Touch Priming:** The learning engine now cross-references newly captured toggles against existing rules. If a primed device perfectly matches an existing universal rule, the engine exits early without appending the device GUID, preventing INI bloat.
- **Strict Registry Truth Enforced:** Hardened the registry writer to strictly mutate existing keys, guaranteeing the program never attempts to invent registry paths that the native audio driver hasn't naturally initialized.

### GUI Polish
- **Console Visual Artifact Fix:** Resolved a Windows OS visual bug where launching the application as a standard user left a tiny, floating minimized console block on the desktop. The background process window is now cleanly hidden entirely.

---

## v1.5.2.0

### Performance
- **Ghost Device Bottleneck Fix:** Resolved severe 20-30 second execution delays on PCs with large numbers of historical/disconnected USB audio devices. The application now strictly enumerates only active endpoints instead of caching all known registry entries.

---

## v1.5.1.2

### GUI Polish & Usability

*   **Taskbar Icon Fix:** Resolved an issue where the application icon reverted to a generic "feather" or console icon when running as a non-admin frozen executable.
    *   *Fix:* Applied the icon as the application default (`root.iconbitmap(default=...)`) to override the PyInstaller bootloader identity 011 audioctl/gui.py.
*   **Snappy Volume Slider:** The volume dialog slider now responds instantly to clicks (jump-to-position) and supports immediate dragging.
    *   Replaces the default incremental "step" behavior with custom mouse event bindings for a modern slider feel.
*   **Visual Clean-up:** Removed the dotted "focus ring" (ghost box) from the selected device row in the main list for a cleaner look.

---

## v1.5.1.1

### GUI Features
- **Embedded Console Mirror:** Added a scrollable text console to the main window that mirrors `stdout`/`stderr` in real-time [10].
  - Includes a selective **Right-Click > Copy** context menu that appears only when text is highlighted.
  - **Visual Styling:** The console now renders all text in **Blue** with **White-on-Blue selection**.
  - **Smart Highlighting:** Implemented a custom selection rendering engine that applies background highlights only to text characters. This prevents the selection block from visually extending into empty space on newlines.
- **Auto-Minimize External Console:** The application now attempts to minimize the parent console window (if present) upon GUI launch to reduce desktop clutter while keeping the process alive [10].

### CLI & Logic Improvements
- **Fix Listen Playback Reporting (Issue #34):**
  - The `listen` command now conditionally reports playback routing information only when explicitly requested [14].
  - Added `--playback-target-id` and `--playback-target-name` to `get-listen` to allow manual verification of routing targets [14].
  - Invalid Render IDs now gracefully fall back to "Default Playback Device" with a warning in the JSON output.
- **Cross-Shell Command Formatting:**
  - Fixed "Print CLI commands" output where quoted arguments (like FX names or GUIDs) broke in PowerShell.
  - Implemented strict double-quoting and regex-based `{GUID}` escaping in `audioctl/cmdline_fmt.py` to ensure cross-shell compatibility [13].

---

## v1.5.0.0

### Highlights
- GUI remains a thin wrapper over the CLI, with improved stability, readability, and copy/paste-friendly command echoing.
- Major enhancements/FX vendor toggle system overhaul (learn/apply/list/delete FX).
- CLI device selection/indexing corrected to be stable and consistent with GUI ordering.

### Fixes
- **Stable device indexing across CLI commands (Issue #21)**
  - `--index` now consistently targets the same device as shown by `audioctl list`.
  - Ambiguous match messages now display the correct global GUI indices (no misleading re-indexing).

- **Windows-friendly CLI command echoing (GUI)**
  - “Print CLI commands” output is now copy/paste-safe on Windows:
    - Uses Windows-style double quotes (no POSIX `'...'` quoting).
    - Always quotes the value after `--id` to avoid PowerShell parsing issues.
    - Uses `.\audioctl.exe ...` prefix in frozen builds for reliable copy/paste from the app directory.
  - GUI debug logs (`AUDIOCTL_DEBUG=1`) now render commands using the same Windows-friendly formatting.

- **Elevated debug logging**
  - Debug launcher batch file now supports UAC elevation while still enabling `AUDIOCTL_DEBUG=1`, ensuring `[DBG ...]` lines are written to `audioctl_gui.log` even when running as Administrator.

- **GUI reliability and usability fixes**
  - Fixed device list cutoff by enabling full autosizing (removes hard row limits).
  - Fixed combobox autocomplete getting “stuck” after selecting from dropdown.

### Improvements
- **Enhancements + FX subsystem (vendor_toggles.ini)**
  - New vendor toggle model supporting main Enhancements + per-effect FX toggles.
  - Improved learning workflows and verification.
  - FX operations expanded/standardized (learn/list/enable/disable/delete).
  - `vendor_toggles.ini` now ships in `dist/` next to the EXE for packaged builds.

- **GUI layout and UX**
  - Removed “Show disabled/disconnected” toggle from the GUI toolbar (GUI displays active devices only).
  - Admin warning moved to the bottom status bar to reduce top bar clutter.
  - Improved FX learn prompt formatting for clarity (standardized ENABLE/DISABLE wording).

- **Build + documentation**
  - Added/updated build tooling and docs (BUILD_EXE.bat / BUILD_EXE.md / Engineering Guide).
  - Documented/standardized Python toolchain baseline at **Python 3.13.12** for this release.

### Distribution
- Added an author/info text file in `dist/` for packaged releases.
- Added/updated a debug launcher batch file in `dist/` for easy verbose logging.

---

## v1.4.7.3 - [no build released]
Date: 2026-02-06  

### Fixes
- Ghost State Mitigation (Issue #26)
  - Resolved an issue where `get-listen` could return `null` on fresh Windows installations or uninitialized devices.
  - Implemented a definitive `False` fallback in `_read_listen_enable_fast` to ensure stable boolean returns for automated test sequences.
- GUI Autocomplete Stability
  - Fixed autocomplete persistence after manual combobox selection by resetting selection ranges and cursor position on `<<ComboboxSelected>>`.
  - Resolved cursor and selection “snapping” during mouse click-and-drag interactions by tracking mouse state and temporarily disabling autocomplete.
  - Prevented modifier keys (Shift, Ctrl, etc.) and navigation keys from triggering autocomplete logic.
  - Improved handling of Backspace/Delete to allow natural manual text editing without interference.
  - Corrected method indentation and nesting to ensure `_setup_combobox_autocomplete` is properly registered within the GUI class.
- Universal FX State Accuracy
  - Fixed incorrect FX state reporting caused by GUID-based filtering during fast registry reads.
  - Ensured universally discovered FX toggles now report their true enabled/disabled state directly from the registry.
  - Prevented learned FX toggles from being falsely marked as unavailable due to driver-version or device mismatches.

### Improvements
- Registry-Driven FX & Enhancement Logic
  - Completed the transition to a **signature-is-truth** model for both MAIN enhancements and FX toggles.
  - Runtime applicability is now determined exclusively by live registry signatures rather than static GUID lists.
  - GUID lists are retained as organizational hints, not hard gates.
- Universal FX Discovery & Application
  - Enabled opportunistic FX application: FX toggles now apply automatically to any device whose registry signature matches, even if the GUID was never explicitly learned.
  - Refactored multi-write FX logic to validate each write independently against the live registry.
  - Improved quorum-based signature matching to only count registry keys that actually exist on the target device.
- MAIN Enhancement Hardening
  - Centralized MAIN toggle selection logic via `_find_first_vendor_entry`, enforcing live registry verification.
  - `_enhancements_supported` now returns `True` only when a verifiable toggle mechanism exists at runtime.
  - Enhancement writes are now strictly refused unless a signature-validated path is found.
- Device Name & Spoofing Support
  - Added case-insensitive device-name bucket mapping in the INI for improved traceability and reuse.
  - Automatically groups GUIDs under stable, hash-based name buckets during learning.
  - Enabled regex-based device name spoofing to allow FX discovery on devices not explicitly listed.
  - Wired device names through CLI and GUI paths to ensure consistent FX matching and context menu support.
- CLI / Device Engine Accuracy
  - Ported high-accuracy raw vtable polling methods from earlier GUI builds into the core `devices.py` engine.
  - Isolated “Listen” polling logic within the CLI process to prevent cross-thread GC interference and access violations.

### Automation & Validation
- Automation Reliability
  - Guaranteed consistent JSON output shapes for all `get` commands, eliminating unexpected `null` values in downstream scripts.
- Validation Hardening
  - Uninitialized PropertyStore values are now treated as `False` by default.
  - Aligns reported state strictly with the actual Windows Audio subsystem behavior.

---

## v1.4.7.2
Date: 2026-02-02

### Improvements
- **Code readability / maintainability (comment-only):**
  - Added extensive, human-readable inline comments across all Python modules to document intent, control flow, and debugging guidance.
  - Clarified the CLI command patterns (device selection rules, GUI-order `--index` behavior, JSON output shapes, and verification fallbacks).
  - Expanded documentation around Windows COM lifecycle handling, GC-guarded raw vtable usage, and why interface definitions are cached.
  - Documented the GUI’s subprocess-based design (CLI as single source of truth), background state caching (`get-device-state`), context menu label logic, and guided learn workflows.
  - Documented lazy logging initialization, log path resolution, crash/exception hook behavior, and `faulthandler` usage for native crash diagnostics.
  - Documented `vendor_toggles.ini` schema and semantics (main vs FX, multi-write behavior, per-write device scoping rules, caching strategy, and learn/merge/delete logic).

### Behavioral Changes
- None. Comments/documentation only; runtime behavior and CLI/GUI surfaces are unchanged.

---

## v1.4.7.1
Date: 2026-01-19

### New Features
- CLI query helpers (read-only, script friendly):
  - get-volume: Return current endpoint volume (0–100) and mute state.
  - get-listen: Return current “Listen to this device” enabled/disabled state for a Capture endpoint (fast registry probe).
  - get-enhancements: Return vendor-only Enhancements state (True/False/None) using fast INI-driven reads; if inconclusive but INI supports the device, defaults to True.
  - get-device-state: Aggregated state for GUI/scripts: volume, mute, listenEnabled, enhancementsEnabled, and available FX with states.
- Enhancements FX system:
  - New operations on enhancements command:
    - --list-fx: List FX available for a device from vendor_toggles.ini.
    - --learn-fx FX_NAME: Guided learn flow for a specific effect (e.g., “BassBoost”, “Loudness”) with a two-pass A/B (A/B then A2/B2) capture to stabilize driver behavior.
    - --enable-fx FX_NAME / --disable-fx FX_NAME: Toggle a learned FX.
    - --delete-fx FX_NAME: Remove per-device associations for a learned FX from vendor_toggles.ini.
  - INI schema (FX) supports multi-write toggles:
    - write_count, write{i}_hive, write{i}_subkey, write{i}_name, type_enable/disable, enable/disable values.
    - Per-write scoping: write{i}_devices = comma-separated GUIDs; None (missing) = universal; empty = applies to nobody.
    - decider_index and quorum_threshold govern verification and fast state reads.
  - Fast vendor state helpers:
    - _fast_get_enhancements_state, _fast_read_vendor_entry_state: Single-probe reads with hive last-write tie-break logic for correctness and speed.

### Improvements
- Listen target improvements:
  - --playback-target-name supports choosing the render routing target by name; passing the flag without a value selects “Default Playback Device”.
  - Direct HKLM write of the routing value ({24dbb0fc-9311-4b3d-9cf0-18ff155639d4},0) ensures Windows reflects the target (Admin may be required).
- COM stabilization and lifecycle:
  - All sensitive COM calls now run within a thread-local _com_context (devices.py), which calls comtypes.CoInitialize()/CoUninitialize() around each operation instead of at CLI entry.
  - PropertyStore and PolicyConfigFx interface definitions are cached once (module scope) to prevent GC-time races when building vtables with ctypes.
  - Forced import of comtypes._post_coinit (and submodules) ensures PyInstaller bundles critical release-time modules; prevents late import during COM cleanup.
- Device listing and naming:
  - Friendly names are gathered from pycaw’s GetAllDevices first (safer), with a hardened PropertyStore fallback codepath if needed.
  - GUI and CLI index order is consistent (name-sorted per-flow) and shared across all commands that accept --index.
- GUI enhancements:
  - Context menu cascade “Enhancement Effects” lists all learned FX for a device; each entry toggles enabled/disabled.
  - Learning flows (main and FX) run non-blocking with guided prompts; CLI prompts are intercepted, and the GUI sends Enter when you confirm.
  - Background, incremental caching of per-device state (get-device-state) for fast menu rendering and accurate labels (Mute/Unmute, Listen Enable/Disable, Enhancements Enable/Disable, FX Toggle labels).
  - During Learn, the “Print CLI commands” checkbox is temporarily disabled and programmatic prints are suppressed to keep logs clean.
- Vendor INI handling:
  - Default path prefers the executable directory if writable; otherwise falls back to %LOCALAPPDATA%\audioctl\vendor_toggles.ini.
  - Append/elevated write helper: vendor-ini-append command (internal; used by GUI to write into Program Files paths when elevated).
  - All INI reads are cached by (path, mtime) to avoid reparse overhead.

### Bug Fixes
- Listen target not applied when success was reported: Explicit HKLM write to Properties\{24dbb0fc-...},0 ensures the selection is actually used by Windows.
- Eliminate sporadic access violations during shutdown and right-click menu population by guarding raw vtable usage with GC-pauses only where required and relying on comtypes-managed CoUninitialize timing.

---

## v1.4.3.2
### New Features
- **Listen Playback by Name:** Added a `--playback-target-name` argument to the `listen` command, allowing users to specify the playback device by a substring of its name instead of the full device ID.
- **Improved "Default Device" Selection:** Both `--playback-target-id` and `--playback-target-name` now support setting the playback target to "Default Device" by providing the flag without a value (e.g., `... --enable --playback-target-id`). This resolves usability issues with shells that strip empty quotes (`""`).

### Bug Fixes
- **Listen Playback Target Not Applied:** Fixed a critical bug where `--playback-target-id` reported success but did not change the device in Windows. The code now writes directly to the correct registry location (`HKLM\...\Properties\{...},0`).
- **COM Shutdown Stability:** Resolved fatal access violations and log spam that occurred when closing the GUI. The application now uses the official `comtypes.CoInitialize()` and `comtypes.CoUninitialize()` functions, which correctly manage the cleanup of all COM objects at process exit and eliminate the race condition with Python's garbage collector.
- **GUI Window Auto-Sizing:** Corrected the automatic height calculation for the main window by adding a pixel buffer. This prevents the vertical scrollbar from appearing unnecessarily and stops the top group header from being cut off on initial load.

### Improvements
- **Overall Stability:** The combination of runtime `gc.disable()` in the GUI and proper library-managed shutdown provides a much more stable user experience, eliminating both runtime and shutdown-related crashes.

---

## v1.4.3.1
### Bug Fixes
- **Critical COM Garbage Collection Crash Fix:**
  - Eliminated access violations caused by Python's garbage collector attempting to release COM objects during dynamic interface class definition.
  - Root cause: COM interface classes (`IPolicyConfigVista`, `IPropertyStoreVTBL`, etc.) were being redefined inside functions on every call. When GC ran during `COMMETHOD()` or `CFUNCTYPE()` construction, it violated COM apartment threading rules by releasing objects from previous operations.
  - Solution: Implemented module-level interface definition caching to prevent repeated dynamic class creation:
    - Added `_PROPERTY_STORE_INTERFACES_CACHE` for PropertyStore interfaces (Listen, Enhancements, device name resolution).
    - Added `_POLICY_CONFIG_INTERFACES_CACHE` for PolicyConfig interfaces (set-default operations).
    - Created `_get_property_store_interfaces()` to return cached PropertyStore interface definitions.
    - `_get_policy_config_interfaces()` already added in v1.4.3.0, now leveraged for set-default stability.
  - Updated all PropertyStore consumers to use cached interfaces:
    - `set_listen_to_device_ps()` - Listen feature setter
    - `_get_listen_to_device_status_ps()` - Listen feature status reader
    - `_get_enhancements_status_propstore()` - Enhancements status via PropertyStore
    - `_set_enhancements_propstore()` - Enhancements setter via PropertyStore
    - `_safe_friendly_name_from_device()` - Device name resolution
  - Removed PolicyConfigFx singleton pattern (was causing COM object persistence across operations).
  - Modified `_get_policy_config_fx_singleton()` to create fresh instances per operation instead of caching.

### Improvements
- **Stability across all features:**
  - Eliminated intermittent crashes after enhancement toggles followed by other operations.
  - Fixed crashes when right-clicking devices (context menu with Listen feature).
  - Resolved crashes during set-default operations after enhancement toggles.
  - Improved reliability of device name enumeration.
- **Performance:** Reduced overhead by eliminating repeated interface class construction (classes defined once, instances created as needed).
- **COM Object Lifecycle:** More predictable COM object lifecycle management with better separation between class definition (one-time, cached) and instance usage (lightweight, per-operation).

### Technical Details
- Interface class definitions (with vtable function prototypes) are now created once at first use and stored in module-level cache dictionaries.
- Subsequent calls retrieve pre-built classes instead of recreating them, preventing GC from interrupting COMMETHOD/CFUNCTYPE calls.
- This separates the "class definition" phase (which can trigger GC during complex ctypes operations) from the "instance usage" phase (lightweight, GC-safe).

### Testing Verified
- Multiple set-default operations without crashes
- Enhancement toggles followed by set-default operations without crashes
- Listen feature context menu (right-click) without crashes
- Volume/mute operations continue to work correctly
- Device enumeration and name lookup without crashes
- Enhancement discovery and learn operations remain stable

---

## v1.4.3.0
### New Features
- **Deferred (on‑demand) logging initialization:**
  - The log file is created and the first breadcrumb is written only when the first log/debug line is emitted.
  - Exception/console hooks are installed once at that moment (idempotent).
  - Optional `faulthandler` attaches to the log file when available.
  - `AUDIOCTL_DEBUG=1` still enables structured debug lines; debug setup is also deferred.

### Improvements
- **Simplified lifecycle and startup footprint:**
  - Removed CLI‑time GC disable/enable and GUI “quiet exit”/pre‑shutdown GC sweep paths; both CLI and GUI now use standard `CoInitialize/CoUninitialize`.
  - Removed the GUI hot‑patch that forced default‑routing to a PolicyConfig singleton (SysFX still uses its Fx‑capable PolicyConfig singleton internally).
  - `resource_path()` and log path resolution are robust in both frozen (PyInstaller) and source runs; no file I/O occurs until the first log.

### Bug Fixes
- **Hook/handle safety:** Prevent double‑installation of hooks and repeated file‑handle churn on re‑imports.
- **Predictable shutdown:** Eliminates edge cases from prior “quiet exit” and GC‑sweep shutdown paths; fewer timing interactions with `comtypes` releases.

### Behavioral Changes
- **No CLI/GUI surface changes:** Commands and options are unchanged.
- **Logging visibility:** If nothing logs, no log file is created (because initialization is on‑demand).

---

## v1.4.2.0
### Improvements
- GUI shutdown and COM finalization:
  - Added an optional “quiet exit” path after setting defaults (or when `AUDIOCTL_QUIET_EXIT=1`) that bypasses normal teardown to avoid release‑time noise on some drivers.
  - Introduced a pre‑shutdown GC sweep (while COM is still initialized) to force `comtypes` releases before `CoUninitialize()`.
  - Added `_release_singletons_quiet()` to proactively release COM singletons before COM teardown.

### Behavioral Notes
- CLI/GUI commands remain the same; the changes target cleaner shutdown and more predictable COM lifetime on systems sensitive to destructor timing.

---

## v1.4.1.0
### New Features
- **Package Layout:** Project organized as a Python package (`audioctl/`) with clear modules for CLI, GUI, devices, vendor DB, compat shim, and logging. Top-level `audioctl.py` and `audioctl.__main__.py` bootstrap `audioctl.cli.main()`.
- **Stable PolicyConfig Singleton:** A lazy, process‑wide PolicyConfigFx COM object is used for default endpoint operations; both CLI and GUI route `_get_policy_config` to this singleton.

### Improvements
- **GC‑Aware Stability:** CLI and GUI disable the Python GC during critical sections to prevent `comtypes` finalizers from releasing COM objects while raw pointers are in use. GC is re‑enabled on shutdown/CLI exit. Certain call sites (e.g., GUI refresh) temporarily pause/resume GC.
- **Friendly Name Resolution:** Device names now preferentially come from a one‑time `pycaw.AudioUtilities.GetAllDevices()` map for stability. The raw IPropertyStore path remains available and is hardened with explicit AddRef/Release and GC pausing.
- **Logging/Diagnostics:**
  - Centralized debug logging with thread/process annotations; enable via `AUDIOCTL_DEBUG=1`.
  - Added targeted debug breadcrumbs around sensitive COM operations (e.g., friendly name reads, default routing).
- **Build Flow:** Included `audioctl.spec` for PyInstaller builds; retains `version.txt` metadata and `audio.ico`.

### Bug Fixes
- **COM Lifetime Edges:** Additional guards and explicit AddRef/Release around raw IPropertyStore pointers; fewer opportunities for finalizer‑time crashes.
- **Default Routing Robustness:** Using a single PolicyConfig instance reduces intermittent failure modes and refcount churn during repeated default changes.

### Behavioral Changes
- **No Command‑Line Changes:** CLI surface remains the same (list, set-default, set-volume, listen, enhancements, diag-sysfx, diag-mmdevices, discover-enhancements, wait).
- **Diagnostics Opt‑In:** Verbose debug logs are opt‑in via `AUDIOCTL_DEBUG=1` and are written to `audioctl_gui.log` next to the executable (temp fallback if not writable).

---

## v1.3.0.17
### New: Enhancements (SysFx) and Vendor Support
- Added full support for toggling **Audio Enhancements (SysFx)**:
  - Can read and write the Windows `Disable_SysFx` property via:
    - COM (`IPolicyConfig` / PolicyConfigFx).
    - Endpoint `IPropertyStore`.
    - MMDevices registry (HKCU/HKLM).
- Added **vendor-specific Enhancements toggles**:
  - Built-in Realtek/Waves DWORD toggle support (e.g. `{1da5d803-d492-4edd-8c23-e0c0ffee7f0e},5`).
  - INI-based vendor definitions in `vendor_toggles.ini`:
    - `value_name`, `dword_enable`, `dword_disable`, `hives`, `flows`, and `notes`.
  - Vendor priority:
    - INI vendors (user-learned) are used first.
    - Built-in code vendors (Realtek/Waves) used next.
- Added ways to **inspect and discover** how Enhancements toggle:
  - `diag-sysfx` command:
    - Shows Enhancements state from COM, PropertyStore, and the first matching vendor entry.
  - `discover-enhancements` command:
    - Interactively capture “Enhancements ON” and “Enhancements OFF” snapshots.
    - Diffs MMDevices registry keys.
    - Writes a TXT report and JSON bundle with registry diffs and candidates.
  - Vendor “learn”:
    - CLI: `enhancements --learn` for a target device.
    - GUI: “Learn Enhancements” context menu item.
    - Both modes:
      - Capture registry before/after you toggle Enhancements in Windows Sound UI.
      - Detect a simple DWORD flip under FxProperties.
      - Append a new section to `vendor_toggles.ini` describing that vendor toggle.
- Normal Enhancements toggles:
  - CLI: `audioctl enhancements --id/--name --flow {Render|Capture} --enable|--disable`
  - GUI: context-menu “Enable/Disable Enhancements” item.
  - Use **only vendor methods** when available (INI or built-in); Windows `Disable_SysFx` path is kept for diagnosis and learn workflows, not for normal runtime toggling.

---

## v1.2.1

### Consistency, Safety, and CLI/GUI Parity
- **CLI/GUI Index Parity:** The CLI device list is now sorted by name within each flow (Render/Capture) exactly like the GUI, and shows the same per‑flow indices. All commands that accept `--name` together with `--index` interpret the index in this same GUI order.
- **Active‑Only Operations:** All mutating commands now operate only on active endpoints (`DEVICE_STATE_ACTIVE`). This prevents accidental interaction with disabled, not-present, or unplugged devices. Affected commands: `set-default`, `set-volume` (incl. mute/unmute), `listen`, and `wait`.
- **Better Disambiguation:** When multiple active devices match a name, the CLI now prints the candidates in GUI order (with per‑flow indices) and asks for `--index` to disambiguate.
- **COM Initialization in CLI:** COM is now initialized and uninitialized in the CLI path (`CoInitialize`/`CoUninitialize`), improving reliability outside the GUI.

### Improvements
- **Default Device Setting:** `set-default` refuses to act on inactive devices and reports failures per role when setting all roles. Error messages are more informative.
- **Device Listing:** `list_devices` gathers default endpoints once and still returns `isDefault` for each device; when `--all` is used, the state field shows a decoded combination of `active`/`disabled`/`notpresent`/`unplugged`.
- **Index Validation:** `set-volume`, `listen`, and `wait` now explicitly validate `--index` ranges and return a clear error when out of bounds.

### Bug Fixes
- **CLI/GUI index mismatch:** CLI list is now name-sorted per flow (Render/Capture) exactly like the GUI, and shows the same per‑flow indices. `--index` is interpreted in that same GUI order.
- **Active‑only operations:** Commands no longer select or act on disabled/not-present/unplugged devices. Affected: `set-default`, `set-volume` (incl. mute/unmute), `listen`, `wait`.
- **Listen command bugs:**
  - **CLI:** fixed passing a device dict instead of the boolean `enable` flag; now reliably uses `args.enable`.
  - **GUI:** fixed variable misuse and a stray “===” comparison; now passes the computed boolean `enable` and the correct device `id`.
- **`list_devices` regression:** restored `isDefault` so both CLI and GUI display default flags reliably.
- **`resource_path` helper:** restored to ensure the GUI loads its icon consistently.
- **COM lifetime in low-level Listen helpers:** removed per-call `CoInitialize`/`CoUninitialize` from `set_listen_to_device_ps` and `_get_listen_to_device_status_ps`. These helpers now rely on the top‑level COM initialization performed by the GUI/CLI entry points. This prevents the intermittent “UNRAISABLE: ValueError: COM method call without VTable” from comtypes’ finalizer while still applying the toggle successfully.

### Behavioral changes
- **Disambiguation and index validation:** When multiple active devices match a name, the CLI prints candidates in GUI order and requires `--index`. All commands validate `--index` ranges and return clear errors if out of bounds.
- **`set-default` safety:** Refuses to operate on inactive devices and reports per‑role success/failure when setting “all” roles (more actionable errors than a generic failure).
- **COM in CLI:** The CLI path now explicitly calls `CoInitialize`/`CoUninitialize` to match the GUI’s COM handling and improve reliability.
- **Volume/mute helpers:** Enumerate only `DEVICE_STATE_ACTIVE` endpoints to avoid interacting with inactive devices.

---

## v1.2.0

### New Features
#### Enhanced Volume Control Dialog:
- Implemented a new, intuitive volume control dialog for the GUI, featuring a side-by-side 3-digit entry box and a 0-100 slider that are synchronized in real-time. This provides more precise and visual control over device volume.

#### Improved Application Diagnostic Capabilities:
- Introduced a robust, centralized logging system to capture comprehensive diagnostic information about application behavior and any form of termination. Logs are written to a user-writable directory (e.g., `%LOCALAPPDATA%\audioctl\audioctl_gui.log`) for easy access. This includes:
  - Global uncaught Python exception handling (`sys.excepthook`) with full traceback logging.
  - Logging of Python unraisable exceptions (`sys.unraisablehook`) for Python 3.8+.
  - Integration with fault handler to capture stack traces for hard/native crashes (e.g., access violations).
  - Logging of explicit `sys.exit()` calls and normal interpreter shutdown events (`atexit`).
  - Logging of Tkinter window close requests (`WM_DELETE_WINDOW` protocol) and root widget destruction events.
  - Best-effort logging for Windows console control events (e.g., Ctrl+C, logoff, shutdown).
  - Lifecycle breadcrumbs are logged at key GUI startup/shutdown points for a clear execution timeline.
  - Detailed logging added around 'Listen to this device' toggle operations to aid in correlating actions with any potential issues.

### Improvements
#### Core Stability & Device Name Resolution:
- **Crash Fix:** Resolved a critical native crash during device enumeration (specifically from `comtypes` object releases) by eliminating the problematic `AudioUtilities.GetAllDevices()` call for building the device ID-to-name map.
- **Robust Friendly Name Retrieval:** Replaced the previous name mapping logic with direct, raw `IPropertyStore` (ctypes vtable) access for `PKEY_Device_FriendlyName` (and `PKEY_Device_DeviceDesc` as fallback) for each `IMMDevice`. This ensures device names are displayed reliably and prevents the previous crash path.
- **`PROPVARIANT` String Handling:** Enhanced the internal `_pv_read_lpwstr` helper to robustly handle `PROPVARIANT` structures where `pwszVal` might be exposed as either a C pointer or a Python string by `comtypes`, preventing errors during string property reading.

#### GUI Usability & Interactivity:
- **Streamlined Mute/Unmute:** The GUI context menu now features a single "Toggle Mute" option. Its label dynamically switches between "Mute" and "Unmute" based on the device's actual mute state, providing a more intuitive user experience.
- **Reliable Mute State Detection:** The `get_endpoint_mute` helper was corrected to reliably retrieve the device's mute status by directly interpreting the output of `IAudioEndpointVolume.GetMute()`, removing the need for a fallback prompt if the state is unknown. If the state is still unreadable, the menu defaults to "Unmute" as a safe action.
- **Non-Interactive Headers:** clicks on header regions are explicitly ignored, improving visual clarity and separating interactive elements from display-only ones.

#### COM Management:
- Ensured proper COM apartment initialization (`CoInitialize()`) at the start of the GUI thread and corresponding cleanup (`CoUninitialize()`) at its exit, aligning with COM best practices for Tkinter applications and preventing potential resource issues.

---

## v1.1.1

### New Features
#### Graphical User Interface (GUI):
- Introduced a new interactive GUI for Windows audio control, launching automatically when the script is run without command-line arguments.
- The GUI allows users to visually list audio devices (playback and recording).
- Provides GUI controls for setting default devices (all roles).
- Enables setting volume, muting, and unmuting audio endpoints via the GUI.
- Adds functionality to toggle the "Listen to this device" setting for capture devices directly from the GUI.
- Includes a "Print CLI commands" option in the GUI to display the equivalent command-line instruction for each action performed.

#### Automatic GUI Launch:
- The `audioctl.py` script will now automatically launch the GUI if executed without any command-line arguments.

### Improvements
#### GUI Device Display:
- Devices in the GUI are now logically grouped into "Playback (Render)" and "Recording (Capture)" sections for better organization.
- Implemented dynamic column width and window sizing in the GUI to adjust to content, improving readability and user experience.
- Added logic to prevent selection of group header rows in the device list and ensure proper selection behavior.
- Improved Treeview styling, including attempts to bold column headers and remove default expand/collapse indicators for a cleaner look.

#### GUI Usability:
- Added an `F5` key binding to refresh the device list in the GUI.
- Enhanced error handling for GUI startup, falling back to CLI help if the GUI fails to launch.

#### Dependency Loading:
- `tkinter` and `tkfont` imports are now localized within the `launch_gui()` function or `AudioGUI` class, ensuring that the CLI portion of the script remains free of GUI dependencies and can run without them.

---

## v1.0.1

### Improvements
#### Enhanced `set-default` Device Selection Logic:
- Refactored the device selection for `--playback-name` and `--recording-name` arguments in the `set-default` command into a new `select_by_name` helper function.
- Implemented an "active-first" matching strategy: the script now prioritizes matching device names against currently active devices. If multiple active matches are found, the `--index` argument becomes mandatory. If no active matches are found, it then falls back to searching all devices (including disabled/disconnected). This significantly improves the user experience by favoring operational devices.

### Minor Changes
- **`cmd_list` Output Formatting:** Adjusted internal print statements in `cmd_list` to remove trailing `\n` characters within f-strings, relying on explicit `print()` calls for line breaks. This does not alter the visible output structure.

---

## v1.0.0

### Major Features
#### Completely Reworked "Listen to this device" Functionality:
- **Switched to COM `IPropertyStore` Interface:** The method for enabling/disabling "Listen to this device" (`cmd_listen` command) has been fundamentally rewritten. It now uses raw ctypes vtable calls to directly interact with the `IPropertyStore` COM interface (via new `set_listen_to_device_ps` and `_get_listen_to_device_status_ps` functions).
- **No Admin Required (Typically):** This new COM-based approach bypasses direct registry manipulation (which previously required Administrator privileges) and instead operates as a per-user setting, generally not requiring elevated permissions.
- **Playback Target ID:** The `listen` command now supports an optional `--playback-target-id` argument, allowing users to specify a render endpoint for the audio to play through. Using `''` sets it to the "Default Playback Device."
- **Robust Verification:** The `cmd_listen` command now includes sophisticated verification logic, attempting to read the updated status via COM, and falling back to robust registry polling (`_verify_listen_via_registry`) if COM read is inconclusive.

### Compatibility & Robustness
- **`comtypes` Compatibility Shim:** A critical compatibility shim has been added at the very top of the script. This addresses known PyInstaller bundling issues with `comtypes.automation` by ensuring core constants (like `PROPVARIANT`, `VT_LPWSTR`, `VT_BOOL`, `VARIANT_TRUE`/`FALSE`) are available, improving overall reliability, especially in bundled executables.
- **Enhanced `_get_policy_config` Fallback:** The helper function responsible for obtaining the `IPolicyConfig` COM interface (used by `set-default`) now includes multiple fallback mechanisms, including a local definition of `IPolicyConfigVista`. This improves the `set-default` command's reliability across different Python environments and `pycaw` versions.
- **Improved Registry Reading for Listen Status:** The internal registry reading logic for "Listen to this device" (`_read_listen_enable_from_registry`) has been rewritten for increased robustness, parsing different registry value types (`REG_DWORD`, `REG_BINARY` `PROPVARIANT`, `REG_SZ`).

### Error Handling & Output
- **Captured Stderr:** Introduced `io` and `contextlib.redirect_stderr` to capture stderr output generated by COM interactions during the `listen` command.
- **Selective Stderr Re-emission:** Added `_reemit_non_error_stderr` to intelligently re-emit only non-error messages from the captured stderr, providing cleaner feedback to the user.

### Removed
- **Registry-based `set_listen_to_device`:** The old registry-writing function (`set_listen_to_device`) for controlling "Listen to this device" has been removed, replaced by the new COM-based implementation.
- **`winreg` global import:** The direct top-level import of `winreg` has been removed; `winreg` is now imported conditionally within functions that use it.

---

## v0.9.9

### Features
- **Initial `set-volume` Command:** Introduced `--level`, `--mute`, and `--unmute` arguments for controlling endpoint volume and mute state.
- **Initial `listen` Command (Admin Required):** Implemented an initial version of the `listen` command using direct registry manipulation (requiring Administrator privileges) to enable/disable "Listen to this device." This version relied on the script owner's `_get_listen_to_device_status` helper for verification and explicitly warned about the admin requirement.
- **`id_to_friendly_name_map`:** A helper function to build a mapping from device IDs to friendly names, suppressing `pycaw` `COMError` warnings during device enumeration.
- **`parse_guid_from_device_id` and `get_listen_reg_path_for_capture`:** Helpers for extracting GUIDs and constructing registry paths for the `listen` command.
- **`set_default_endpoint`:** Function to set default playback/recording devices, using `AudioUtilities._get_policy_config()`. This version also included a warning about potential Administrator privileges being required.
- **`list_devices` and `find_devices_by_selector`:** Core functions for enumerating and filtering audio devices.
- **`cmd_wait`:** Command to wait for a device to appear by name or ID.

### Bug Fixes
- **`set_listen_to_device` Registry Keys:** Corrected the registry keys targeted for "Listen to this device" to write to `"{24dbb0fc-9311-4b3d-9cf0-18ff155639d4},1"` and `"{24dbb0fc-9311-4b3d-9cf0-18ff155639d4},2"` with specific `REG_BINARY` data structures for proper functionality.
- **`get_default_ids` Default Assignment:** Ensured `None` is assigned to the string `role_name` key (e.g., "console") rather than the numeric `role_val` when a default audio endpoint cannot be retrieved.

---

## v0.9.8

### Stabilization & UX
- **Friendly Name Resolution Priority:** Prefer `id_to_friendly_name_map` (pycaw) for names; fall back to registry; finally fall back to raw device ID.
- **State Visibility:** Consistent display of decoded device state tags next to each device entry.
- **Error Messages:** Clearer fatal error text for enumeration failures and permission hints for “Listen” changes.
- **Resilience:** Graceful handling when a device exposes incomplete properties or name lookups fail.

---

## v0.9.7

### Refactors & Helpers
- **Consolidated Listing:** `list_and_get_devices` returns structured lists (playback/recording) with `{name, id, interface, state}` and prints aligned sections with indices.
- **Selection UX:** Streamlined interactive prompts; improved “press Enter to skip” flow.

---

## v0.9.6

### Registry Helpers
- **GUID/Path Utilities:** Introduced `parse_guid_from_device_id` and `get_listen_reg_path_for_capture` to centralize GUID extraction and registry path generation.
- **Robust Registry Writes:** Switched to `winreg.CreateKeyEx` and added `KEY_WOW64_64KEY` to avoid 32/64-bit redirection issues.
- **Admin Feedback:** Better warnings when elevation is required for registry operations.

---

## v0.9.5

### Device State & Filters
- **Disconnected Filter:** Added `include_all` flag to toggle `EnumAudioEndpoints` mask between `DEVICE_STATE_ACTIVE` (0x1) and `DEVICE_STATE_ALL` (0xF).
- **State Decoding:** Added `decode_state` to show “active/disabled/notpresent/unplugged” for each endpoint in listings.

---

## v0.9.4

### Friendly Names Without Admin
- **Name Mapping via `pycaw`:** Added `id_to_friendly_name_map` using `AudioUtilities.GetAllDevices` to obtain friendly names without touching the registry.
- **Noise Reduction:** Suppressed non-critical COM warnings during map-building for cleaner output.

---

## v0.9.3

### Registry Name Fallback
- **Registry Lookup:** Implemented registry-based fallback for friendly names:
  - `HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\{Render|Capture}\{GUID}\Properties`
  - `{a45c254e-df1c-4efd-8020-67d146a850e0},14` (`PKEY_Device_FriendlyName`)
- **64-bit View:** Opened `HKLM` with `KEY_WOW64_64KEY` to avoid redirection on 64-bit Windows when applicable.

---

## v0.9.2

### GUID Parsing Fix
- **Correct GUID Extraction:** Fixed device ID parsing to take the second GUID via `rfind('{')`/`rfind('}')`, preventing malformed registry paths.
- **Safer Fallbacks:** If name retrieval fails, the script now reliably falls back to the raw device ID.

---

## v0.9.1

### Initial Friendly Name Attempt
- **First Pass Names:** Attempted to read friendly names from registry using a naive split-based GUID extraction (worked on some devices).
- **Error Messaging:** Added explicit `try/except` around registry reads with fallback to raw IDs if anything fails.

---

## v0.9.0

### Initial Prototype
- **Basic Enumeration:** Listed playback (Render) and recording (Capture) devices using `IMMDeviceEnumerator` with `DEVICE_STATE_ACTIVE` only.
- **“Listen” Toggle (Admin):** Initial registry-based enable/disable of “Listen to this device” for capture endpoints (admin required).
- **Admin Check:** `is_admin` helper added to warn when elevation is required.



