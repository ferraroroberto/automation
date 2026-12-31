#!/usr/bin/env python3
"""
List all saved Wi-Fi networks and passwords on Windows.
Outputs to console and saves wifi_export.json in the machine-local runtime folder
(runtime_files.runtime_data_dir()): the export holds clear-text passwords and writes
inside the checkout are refused. wifi_passwords.json is this tool's own config, not
the export.

Usage:
    python wifi_passwords.py
    # or choose a different output file (resolved against the current directory):
    python wifi_passwords.py --output my_wifi_list.json
    # enable debug mode:
    python wifi_passwords.py --debug
"""

import argparse
import glob
import json
import logging
import os
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.append(str(Path(__file__).resolve().parents[3]))  # repo root, so the shared helper imports when run as a script
from tools.system._lib import runtime_files  # noqa: E402

# _netsh.py is a sibling; make it importable when this file is run as a script.
SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from _netsh import run_netsh  # noqa: E402

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# XML namespace for WLAN profiles
NS = {"ns": "http://www.microsoft.com/networking/WLAN/profile/v1"}

def export_profiles(tempdir: str) -> None:
    """
    Export all WLAN profiles with keys in clear text into tempdir as XML files.
    
    Args:
        tempdir: Temporary directory path for XML exports
        
    Raises:
        RuntimeError: If netsh export command fails
    """
    logger.debug(f"📂 Exporting WLAN profiles to temporary directory: {tempdir}")

    proc = run_netsh(["wlan", "export", "profile", "key=clear", f"folder={tempdir}"])
    out = proc.combined

    if not proc.ran:
        logger.error(f"❌ netsh could not be run: {proc.error}")
        raise RuntimeError(f"netsh could not be run: {proc.error}")

    if proc.returncode != 0:
        logger.error(f"❌ netsh export failed: {out.strip()}")
        raise RuntimeError(f"netsh export failed: {out.strip()}")

    logger.info("✅ WLAN profiles exported successfully")

def parse_profile_xmls(tempdir: str) -> List[Dict[str, Any]]:
    """
    Parse XML profile files and extract network information.
    
    Args:
        tempdir: Temporary directory containing XML files
        
    Returns:
        List of dictionaries containing network information
    """
    logger.debug(f"🔍 Parsing XML files in directory: {tempdir}")
    
    results = []
    xml_files = glob.glob(os.path.join(tempdir, "*.xml"))
    
    if not xml_files:
        logger.warning("⚠️ No XML profile files found")
        return results
    
    logger.info(f"📄 Found {len(xml_files)} XML profile files")
    
    for path in xml_files:
        try:
            # security-exempt: XML netsh just wrote into this run's private temp folder; stdlib ElementTree fetches no external entities
            root = ET.parse(path).getroot()
            
            # SSID/name can be in two places depending on schema
            ssid = (root.findtext("ns:name", namespaces=NS) 
                   or root.findtext("ns:SSIDConfig/ns:SSID/ns:name", namespaces=NS) 
                   or os.path.basename(path))

            auth = root.findtext(".//ns:authentication", namespaces=NS) or ""
            enc = root.findtext(".//ns:encryption", namespaces=NS) or ""
            pwd = root.findtext(".//ns:sharedKey/ns:keyMaterial", namespaces=NS) or ""

            results.append({
                "ssid": ssid,
                "authentication": auth,
                "encryption": enc,
                "password": pwd
            })
            
            logger.debug(f"✅ Parsed profile: {ssid}")
            
        except Exception as e:
            logger.warning(f"⚠️ Failed to parse {os.path.basename(path)}: {e}")
            results.append({
                "ssid": os.path.basename(path),
                "authentication": "",
                "encryption": "",
                "password": "",
                "error": str(e)
            })
    
    logger.info(f"✅ Successfully parsed {len(results)} profiles")
    return results

def print_table(rows: List[Dict[str, Any]]) -> None:
    """
    Print network information in a formatted table.
    
    Args:
        rows: List of network dictionaries
    """
    if not rows:
        logger.info("ℹ️ No saved Wi-Fi profiles found.")
        return
    
    # Calculate column widths
    w = max(len(r["ssid"]) for r in rows) if rows else 10
    
    print(f"\n{'SSID'.ljust(w)}  AUTHENTICATION      ENCRYPTION   PASSWORD")
    print("-" * (w + 50))
    
    for r in rows:
        print(f"{r['ssid'].ljust(w)}  {r['authentication'] or '-':<18} {r['encryption'] or '-':<11} {r['password'] or '-'}")

def save_json(rows: List[Dict[str, Any]], output_file: str, config: Dict[str, Any]) -> None:
    """
    Save network information to JSON file.
    
    Args:
        rows: List of network dictionaries
        output_file: Path to output JSON file
        config: Configuration dictionary
    """
    logger.debug(f"💾 Saving {len(rows)} networks to JSON file: {output_file}")
    
    # Prepare data for JSON output
    output_data = {
        "networks": rows
    }
    
    # Add metadata if configured
    if config.get("output_format", {}).get("include_metadata", True):
        output_data["metadata"] = {
            "total_networks": len(rows),
            "export_timestamp": str(Path(output_file).stat().st_mtime) if Path(output_file).exists() else "N/A",
            "source": "Windows WLAN Profile Export",
            "config_source": "wifi_passwords.json"
        }
    
    try:
        runtime_files.make_dirs(Path(output_file).resolve().parent)
        with runtime_files.open_for_write(output_file, "w", encoding="utf-8") as f:
            json.dump(
                output_data, 
                f, 
                indent=2 if config.get("output_format", {}).get("pretty_print", True) else None,
                ensure_ascii=config.get("output_format", {}).get("ensure_ascii", False)
            )
        
        logger.info(f"✅ Successfully saved {len(rows)} networks to {config['default_output']}")
        
    except Exception as e:
        logger.error(f"❌ Failed to save JSON file: {e}")
        raise

def load_config() -> Dict[str, Any]:
    """
    Load configuration from JSON file with fallback defaults.
    
    Returns:
        Configuration dictionary
    """
    config_path = SCRIPT_DIR / "wifi_passwords.json"
    
    try:
        if config_path.exists():
            logger.debug(f"📂 Loading configuration from: {config_path}")
            with open(config_path, "r", encoding="utf-8") as f:
                config = json.load(f)
            logger.info("✅ Configuration loaded successfully")
            return config
        else:
            logger.warning(f"⚠️ Configuration file not found at {config_path}, using defaults")
    except Exception as e:
        logger.warning(f"⚠️ Failed to load configuration: {e}, using defaults")
    
    # Fallback default configuration
    return {
        "default_output": "wifi_export.json",
        "temp_dir_prefix": "wifi_export_",
        "logging": {
            "level": "INFO"
        },
        "output_format": {
            "include_metadata": True,
            "pretty_print": True,
            "ensure_ascii": False
        }
    }

def main(config: Optional[Dict[str, Any]] = None) -> None:
    """
    Main function to export WiFi passwords.
    
    Args:
        config: Configuration dictionary (optional)
    """
    if config is None:
        config = load_config()

    args = None  # Guard against UnboundLocalError in the except block below if
                 # argument parsing itself raises before `args` is assigned.
    try:
        # Parse command line arguments
        parser = argparse.ArgumentParser(
            description="Export saved Wi-Fi networks and passwords to JSON",
            formatter_class=argparse.RawDescriptionHelpFormatter,
            epilog="""
Examples:
  python wifi_passwords.py
  python wifi_passwords.py --output my_wifi_list.json
  python wifi_passwords.py --debug
            """
        )
        
        # The config default is a bare filename; resolve it in the runtime folder so
        # the export lands in a predictable place outside the checkout. An absolute
        # default is kept as is, and a user-supplied --output stays relative to the
        # CWD, as is normal for an explicit CLI argument.
        # security-exempt: the default name comes from the operator's own config file, on a command-line tool with no other caller
        default_output_path = str(runtime_files.runtime_data_dir() / config["default_output"])
        parser.add_argument(
            "--output", "-o",
            default=default_output_path,
            help=f"Output JSON file path (default: {default_output_path.replace('%', '%%')})"
        )
        
        parser.add_argument(
            "--debug",
            action="store_true",
            help="Enable debug logging"
        )
        
        args = parser.parse_args()
        
        # Set logging level based on debug flag or config
        if args.debug:
            logger.setLevel(logging.DEBUG)
            logger.debug("🔍 Debug mode enabled")
        else:
            log_level = config.get("logging", {}).get("level", "INFO")
            logger.setLevel(getattr(logging, log_level.upper(), logging.INFO))
        
        logger.info("🚀 Starting WiFi password export")
        
        # Create temporary directory and export profiles
        with tempfile.TemporaryDirectory(prefix=config["temp_dir_prefix"]) as tmp:
            logger.debug(f"📁 Created temporary directory: {tmp}")
            
            export_profiles(tmp)
            rows = parse_profile_xmls(tmp)
        
        # Display results and save to file
        print_table(rows)
        save_json(rows, args.output, config)
        
        logger.info("✅ Export completed successfully!")
        logger.info("📊 Total networks found: %d", len(rows))
        logger.info("💾 Output saved to: %s", args.output)
        
    except KeyboardInterrupt:
        logger.info("⏹️ Export cancelled by user")
        sys.exit(1)
    except Exception as e:
        logger.error(f"❌ Export failed: {e}")
        if args is not None and args.debug:
            logger.exception("Full traceback:")
        sys.exit(1)

if __name__ == "__main__":
    try:
        main()
        logger.info("✅ Script completed successfully")
    except Exception as e:
        logger.error(f"❌ Script failed: {e}")
        sys.exit(1)
