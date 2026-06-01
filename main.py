"""
main.py
Entry point for the Food Entry Automation desktop application.

Startup flow:
  1. Load config.json
  2. Show LoginWindow  ← user enters website username + password
  3. LoginWindow verifies credentials against the real website via Playwright
  4. On success → destroy login window, open FoodAutomationApp (main window)
  5. On failure → show error in login window, let user retry

Run with:  python main.py
"""

import logging
import sys
from pathlib import Path

# Ensure project root is on sys.path (needed for PyInstaller bundles)
project_root = Path(__file__).parent
if str(project_root) not in sys.path:
    sys.path.insert(0, str(project_root))

import os
os.makedirs("logs", exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    handlers=[
        logging.FileHandler("logs/app.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)

logger = logging.getLogger(__name__)


def main() -> None:
    # ── Import guard ────────────────────────────────────────────────────
    try:
        from login_window import LoginWindow
        from gui import FoodAutomationApp
        from automation import load_config
    except ImportError as e:
        logger.critical(f"Import error: {e}")
        print(f"\nImport error: {e}")
        print("Make sure all dependencies are installed:")
        print("  pip install pandas openpyxl playwright")
        print("  playwright install chromium")
        sys.exit(1)

    # ── Load config ─────────────────────────────────────────────────────
    try:
        config = load_config()
    except FileNotFoundError:
        logger.critical("config.json not found.")
        # Still open the login window — user may fix config later,
        # but we need a minimal config so the window can render.
        config = {
            "login_url": "",
            "target_url": "",
            "username": "",
            "password": "",
            "headless": False,
            "selectors": {},
            "timeouts": {}
        }
    except Exception as e:
        logger.critical(f"Failed to load config.json: {e}")
        config = {
            "login_url": "",
            "target_url": "",
            "username": "",
            "password": "",
            "headless": False,
            "selectors": {},
            "timeouts": {}
        }

    # ── Callback: called by LoginWindow after successful website login ──
    def on_login_success(verified_config: dict) -> None:
        """Open the main automation window with the verified config."""
        app = FoodAutomationApp(config=verified_config)
        app.mainloop()

    # ── Show login window ───────────────────────────────────────────────
    login = LoginWindow(config=config, on_success=on_login_success)
    login.mainloop()


if __name__ == "__main__":
    main()
