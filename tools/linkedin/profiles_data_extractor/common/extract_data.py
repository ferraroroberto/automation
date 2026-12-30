import logging
import os
import subprocess
import sys
import time
from pathlib import Path

import streamlit as st

sys.path.append(str(Path(__file__).resolve().parents[4]))  # repo root, so the shared helper imports when run as a script
from tools.system._lib import runtime_files  # noqa: E402

# Repo-root shared helper (scripts run from their own folder, so add the root).
sys.path.append(str(Path(__file__).resolve().parents[4]))
from common.no_window import NO_WINDOW  # noqa: E402
from tools.system._lib.pooled_http import pooled_request  # noqa: E402

log = logging.getLogger(__name__)


def _start_chrome_debug() -> None:
    """Launch Chrome with remote debugging on port 9222 and check the port answers."""
    with st.spinner("Starting Chrome with debugging..."):
        try:
            # Start Chrome directly with debugging enabled
            chrome_exe = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
            user_profile = os.environ.get('USERPROFILE', '')
            debug_profile_dir = os.path.join(user_profile, r'AppData\Local\Google\Chrome\User Data\DebugProfile')

            # Create debug profile directory if it doesn't exist
            runtime_files.make_dirs(debug_profile_dir)

            # Launch Chrome with remote debugging
            chrome_cmd = [
                chrome_exe,
                '--remote-debugging-port=9222',
                '--remote-allow-origins=*',
                f'--user-data-dir={debug_profile_dir}'
            ]

            # Use subprocess.Popen to start Chrome asynchronously
            subprocess.Popen(
                # security-exempt: argument list with no shell; the only environment value is this user's own profile folder
                chrome_cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=NO_WINDOW
            )

            # Give Chrome a moment to start
            time.sleep(2)

            # Check if Chrome is running by testing the debug port
            try:
                import requests
                response = pooled_request("GET", "http://localhost:9222/json/version", timeout=3)
                if response.status_code == 200:
                    st.success("✅ Chrome started successfully with remote debugging enabled!")
                    st.info("🔍 Chrome should now be open. Navigate to LinkedIn and open the profiles you want to extract.")
                else:
                    st.warning("⚠️ Chrome may have started but debug connection check failed.")
            except requests.exceptions.RequestException:
                st.warning("⚠️ Chrome startup initiated. Please check if Chrome opened successfully.")

        except Exception:
            log.exception("❌ Error starting Chrome debug")
            st.error("❌ Error starting Chrome debug; the console has the details.")


def _check_chrome_status() -> None:
    """Report whether Chrome answers on the remote-debugging port."""
    try:
        # Try to connect to Chrome debug port
        response = pooled_request("GET", "http://localhost:9222/json/version", timeout=2)

        if response.status_code == 200:
            st.success("✅ Chrome is running with remote debugging enabled!")
            data = response.json()
            st.info(f"**Chrome Version:** {data.get('Browser', 'Unknown')}")
        else:
            st.warning("⚠️ Chrome debug connection check failed")

    except Exception:
        st.error("❌ Chrome with remote debugging is not running on port 9222")
        st.info("💡 Use the 'Start Chrome Debug' button to launch Chrome with debugging enabled.")


def _run_orchestrator() -> bool:
    """Open the orchestrator batch file in a new console; False when the batch file is missing."""
    with st.spinner("Launching DevTools Orchestrator..."):
        try:
            # Path to the orchestrator batch file - use absolute path from project root
            current_file = Path(__file__).resolve()
            project_root = current_file.parents[4]  # the repo root
            orchestrator_bat_path = project_root / "tools" / "linkedin" / "profiles_data_extractor" / "devtools" / "linkedin_profiles_data_orchestrator_devtools.bat"

            if not orchestrator_bat_path.exists():
                st.error(f"Orchestrator batch file not found: {orchestrator_bat_path}")
                return False

            # Launch the orchestrator in a new command prompt window
            # This allows user interaction with the console prompts
            subprocess.Popen(
                [str(orchestrator_bat_path)],
                cwd=str(orchestrator_bat_path.parent),
                creationflags=subprocess.CREATE_NEW_CONSOLE if os.name == 'nt' else 0
            )

            st.success("✅ DevTools Orchestrator launched!")
            st.info("🔍 A new command prompt window has opened. Follow the prompts in that window to run the extraction.")

        except Exception:
            log.exception("❌ Error launching orchestrator")
            st.error("❌ Error launching orchestrator; the console has the details.")
    return True


def _open_excel_file() -> None:
    """Open the destination Excel file from the config in its default application."""
    try:
        # Get the Excel file path from config
        config_path = Path(__file__).parent / "linkedin_profiles_data.json"
        if config_path.exists():
            import json
            with open(config_path, "r", encoding="utf-8") as f:
                config = json.load(f)
            excel_path = config.get("destination_file")

            if excel_path and Path(excel_path).exists():
                # Open the Excel file with default application
                os.startfile(excel_path)  # noqa: S606 -- no shell; the path is from the app's own config
                st.success("✅ Excel file opened!")
            else:
                st.error(f"❌ Excel file not found: {excel_path}")
        else:
            st.error("❌ Configuration file not found")

    except Exception:
        log.exception("❌ Error opening Excel file")
        st.error("❌ Error opening Excel file; the console has the details.")


def _save_format_and_run() -> None:
    """Run the orchestrator with --save-format in a new console."""
    with st.spinner("Launching orchestrator with format save..."):
        try:
            # Path to the orchestrator Python script
            current_file = Path(__file__).resolve()
            project_root = current_file.parents[4]  # the repo root
            orchestrator_py_path = project_root / "tools" / "linkedin" / "profiles_data_extractor" / "devtools" / "linkedin_profiles_data_orchestrator_devtools.py"
            venv_python = project_root / ".venv" / "Scripts" / "python.exe"

            if not orchestrator_py_path.exists():
                st.error(f"Orchestrator script not found: {orchestrator_py_path}")
            elif not venv_python.exists():
                st.error(f"Python interpreter not found: {venv_python}")
            else:
                # Launch the orchestrator with --run --save-format flags in a new command prompt
                # Use subprocess.Popen with proper argument handling
                cmd_args = [
                    'cmd.exe',
                    '/k',
                    str(venv_python),
                    str(orchestrator_py_path),
                    '--run',
                    '--save-format'
                ]
                subprocess.Popen(
                    cmd_args,
                    cwd=str(orchestrator_py_path.parent),
                    creationflags=subprocess.CREATE_NEW_CONSOLE if os.name == 'nt' else 0
                )
                st.success("✅ Orchestrator launched with format save!")
                st.info("🔍 A new command prompt window has opened. Format will be saved before extraction.")

        except Exception:
            log.exception("❌ Error launching orchestrator")
            st.error("❌ Error launching orchestrator; the console has the details.")


def main():
    """Main function for the LinkedIn Data Extraction tab."""

    # Chrome Debug Section
    st.subheader("🌐 1. Start Chrome Debug Mode")

    st.markdown("""
    **First, start Chrome with remote debugging enabled for data extraction.**

    This launches Chrome on port 9222 with debugging enabled, allowing the extraction tool to access tab data.
    """)

    col1, col2 = st.columns(2)

    with col1:
        if st.button("🚀 Start Chrome Debug", type="primary", width="stretch"):
            _start_chrome_debug()

    with col2:
        if st.button("🔍 Check Chrome Status", width="stretch"):
            _check_chrome_status()

    st.divider()

    # Orchestrator Section
    st.subheader("🔧 2. Run Data Extraction Orchestrator")

    st.markdown("""
    **After Chrome is running in debug mode, extract LinkedIn profile data.**

    This tool extracts profile data from your open Chrome tabs and merges new profiles into your Excel file.

    **Requirements:**
    - Chrome must be running with remote debugging enabled (see step 1 above)
    - LinkedIn profile tabs should be open with the data you want to extract
    """)

    col_orch1, col_orch2 = st.columns(2)

    with col_orch1:
        # security-exempt: the hub listens on this computer only (its server address is localhost), so no one else can press it
        if st.button("🚀 Run extractor and merger (max 50 tabs)", type="primary", width="stretch"):
            if not _run_orchestrator():
                return

    with col_orch2:
        if st.button("📊 Open Excel File", width="stretch"):
            _open_excel_file()

    # Additional action buttons
    col_orch3, col_orch4 = st.columns(2)

    with col_orch3:
        # security-exempt: the hub listens on this computer only (its server address is localhost), so no one else can press it
        if st.button("💾 Save JSON format and run", width="stretch"):
            _save_format_and_run()
