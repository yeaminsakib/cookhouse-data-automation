"""
login_window.py
Login splash screen shown on startup.
The user enters their website username & password here.
The app verifies credentials against the real website using Playwright.
Only on successful login does the main automation window appear.
"""

import logging
import threading
import tkinter as tk
from tkinter import ttk
from typing import Callable, Optional

logger = logging.getLogger(__name__)


class LoginWindow(tk.Tk):
    """
    Standalone login window shown before the main application.

    Flow:
    1. User types username + password.
    2. Clicks "Login".
    3. A background thread opens Chromium, navigates to login_url,
       fills credentials, submits the form.
    4. If the website returns a success indicator → calls on_success(config).
    5. If it fails → shows an error message; user can try again.
    """

    def __init__(self, config: dict, on_success: Callable[[dict], None]):
        super().__init__()

        self.config = config          # loaded from config.json
        self.on_success = on_success  # called with updated config on success

        self.title("Food Entry Automation — Login")
        self.geometry("420x520")
        self.resizable(False, False)
        self.configure(bg="#1e1e2e")

        # Center window on screen
        self.update_idletasks()
        w = self.winfo_width()
        h = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (w // 2)
        y = (self.winfo_screenheight() // 2) - (h // 2)
        self.geometry(f"420x520+{x}+{y}")

        self._build_ui()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        BG     = "#1e1e2e"
        PANEL  = "#2a2a3e"
        ACCENT = "#89b4fa"
        GREEN  = "#a6e3a1"
        RED    = "#f38ba8"
        TEXT   = "#cdd6f4"
        MUTED  = "#6c7086"
        ENTRY_BG = "#313244"

        # ── App icon / logo area ────────────────────────────────────────
        top_frame = tk.Frame(self, bg=BG)
        top_frame.pack(fill="x", pady=(36, 0))

        tk.Label(
            top_frame, text="🍽",
            font=("Segoe UI Emoji", 48), bg=BG, fg=ACCENT
        ).pack()

        tk.Label(
            top_frame, text="Food Entry Automation",
            font=("Segoe UI", 16, "bold"), bg=BG, fg=TEXT
        ).pack(pady=(6, 2))

        tk.Label(
            top_frame, text="Sign in to your company account",
            font=("Segoe UI", 10), bg=BG, fg=MUTED
        ).pack(pady=(0, 28))

        # ── Card panel ─────────────────────────────────────────────────
        card = tk.Frame(self, bg=PANEL, bd=0, relief="flat")
        card.pack(fill="x", padx=36)

        # Username
        tk.Label(
            card, text="Username", font=("Segoe UI", 10, "bold"),
            bg=PANEL, fg=ACCENT, anchor="w"
        ).pack(fill="x", padx=20, pady=(20, 2))

        self.username_var = tk.StringVar(
            value=self.config.get("username", "")
        )
        username_entry = tk.Entry(
            card, textvariable=self.username_var,
            font=("Segoe UI", 11), bg=ENTRY_BG, fg=TEXT,
            insertbackground=TEXT, relief="flat",
            highlightthickness=1, highlightcolor=ACCENT,
            highlightbackground=MUTED
        )
        username_entry.pack(fill="x", padx=20, ipady=8)
        username_entry.bind("<Return>", lambda e: self.password_entry.focus())

        # Password
        tk.Label(
            card, text="Password", font=("Segoe UI", 10, "bold"),
            bg=PANEL, fg=ACCENT, anchor="w"
        ).pack(fill="x", padx=20, pady=(14, 2))

        self.password_var = tk.StringVar(
            value=self.config.get("password", "")
        )
        self.password_entry = tk.Entry(
            card, textvariable=self.password_var,
            show="●", font=("Segoe UI", 11), bg=ENTRY_BG, fg=TEXT,
            insertbackground=TEXT, relief="flat",
            highlightthickness=1, highlightcolor=ACCENT,
            highlightbackground=MUTED
        )
        self.password_entry.pack(fill="x", padx=20, ipady=8)
        self.password_entry.bind("<Return>", lambda e: self._on_login())

        # Show/hide password toggle
        self.show_pw_var = tk.BooleanVar(value=False)
        style = ttk.Style(self)
        style.configure("Toggle.TCheckbutton",
                         background=PANEL, foreground=MUTED,
                         font=("Segoe UI", 9))
        ttk.Checkbutton(
            card, text="Show password", variable=self.show_pw_var,
            style="Toggle.TCheckbutton", command=self._toggle_password
        ).pack(anchor="w", padx=20, pady=(4, 0))

        # Error label (hidden by default)
        self.error_var = tk.StringVar(value="")
        self.error_label = tk.Label(
            card, textvariable=self.error_var,
            font=("Segoe UI", 9), bg=PANEL, fg=RED,
            wraplength=340, justify="left"
        )
        self.error_label.pack(fill="x", padx=20, pady=(8, 0))

        # Login button
        style.configure("Login.TButton",
                         foreground="#1e1e2e", background=ACCENT,
                         font=("Segoe UI", 11, "bold"), padding=10,
                         relief="flat")
        style.map("Login.TButton",
                  background=[("active", "#74c7ec"), ("disabled", "#313244")],
                  foreground=[("disabled", MUTED)])

        self.login_btn = ttk.Button(
            card, text="Login", style="Login.TButton",
            command=self._on_login
        )
        self.login_btn.pack(fill="x", padx=20, pady=(16, 0))

        # Progress / status
        self.status_var = tk.StringVar(value="")
        self.status_label = tk.Label(
            card, textvariable=self.status_var,
            font=("Segoe UI", 9), bg=PANEL, fg=MUTED
        )
        self.status_label.pack(pady=(8, 0))

        style.configure("Login.Horizontal.TProgressbar",
                         troughcolor=ENTRY_BG, background=ACCENT, thickness=4)
        self.progress = ttk.Progressbar(
            card, style="Login.Horizontal.TProgressbar",
            orient="horizontal", mode="indeterminate"
        )
        self.progress.pack(fill="x", padx=20, pady=(4, 20))

        # ── Footer ──────────────────────────────────────────────────────
        tk.Label(
            self, text=f"Target: {self.config.get('login_url', 'Not configured')}",
            font=("Segoe UI", 8), bg=BG, fg=MUTED, wraplength=380
        ).pack(pady=(10, 0))

        # Focus username field if empty, else password
        if not self.username_var.get():
            username_entry.focus()
        else:
            self.password_entry.focus()

    # ------------------------------------------------------------------
    # Toggle password visibility
    # ------------------------------------------------------------------

    def _toggle_password(self) -> None:
        self.password_entry.config(
            show="" if self.show_pw_var.get() else "●"
        )

    # ------------------------------------------------------------------
    # Login button handler
    # ------------------------------------------------------------------

    def _on_login(self) -> None:
        username = self.username_var.get().strip()
        password = self.password_var.get().strip()

        if not username:
            self._show_error("Please enter your username.")
            return
        if not password:
            self._show_error("Please enter your password.")
            return

        # Update config with entered credentials
        self.config["username"] = username
        self.config["password"] = password

        # Disable UI and start spinner
        self._set_busy(True)
        self._show_error("")
        self._set_status("Connecting to website…")

        # Run login in background thread so UI stays responsive
        thread = threading.Thread(
            target=self._verify_login_thread,
            args=(username, password),
            daemon=True
        )
        thread.start()

    # ------------------------------------------------------------------
    # Background login verification
    # ------------------------------------------------------------------

    def _verify_login_thread(self, username: str, password: str) -> None:
        """
        Opens a real Chromium browser, navigates to the login page,
        fills in the credentials, and checks for a success indicator.
        Calls back to the main thread with the result.
        """
        try:
            from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
            from pathlib import Path

            BROWSER_PROFILE_DIR = Path(__file__).parent / "browser_profile"
            BROWSER_PROFILE_DIR.mkdir(parents=True, exist_ok=True)

            selectors: dict = self.config.get("selectors", {})
            timeouts: dict  = self.config.get("timeouts", {})
            headless: bool  = self.config.get("headless", False)

            login_url    = self.config["login_url"]
            username_sel = selectors.get("login_username_field", "#username")
            password_sel = selectors.get("login_password_field", "#password")
            submit_sel   = selectors.get("login_submit_button",  "#login-btn")
            success_sel  = selectors.get("login_success_indicator", ".dashboard")
            page_timeout = timeouts.get("page_load", 30000)

            with sync_playwright() as pw:
                context = pw.chromium.launch_persistent_context(
                    user_data_dir=str(BROWSER_PROFILE_DIR),
                    headless=headless,
                    args=["--start-maximized"],
                    no_viewport=True,
                )
                page = context.new_page()

                self.after(0, self._set_status, "Opening login page…")
                page.goto(login_url, wait_until="domcontentloaded", timeout=page_timeout)

                self.after(0, self._set_status, "Submitting credentials…")
                page.locator(username_sel).fill(username)
                page.locator(password_sel).fill(password)
                page.locator(submit_sel).click()

                self.after(0, self._set_status, "Waiting for response…")
                try:
                    page.wait_for_selector(success_sel, timeout=page_timeout)
                    context.close()
                    # SUCCESS — hand off to main thread
                    self.after(0, self._on_login_success)
                except PWTimeout:
                    context.close()
                    self.after(
                        0, self._on_login_failure,
                        "Login failed. Please check your username and password."
                    )

        except Exception as e:
            logger.exception("Login verification error")
            self.after(0, self._on_login_failure, f"Error: {e}")

    # ------------------------------------------------------------------
    # Main-thread callbacks after login attempt
    # ------------------------------------------------------------------

    def _on_login_success(self) -> None:
        self._set_busy(False)
        self._set_status("✔ Login successful! Opening application…")
        # Brief pause so user sees the success message, then hand off
        self.after(800, self._launch_main_app)

    def _on_login_failure(self, message: str) -> None:
        self._set_busy(False)
        self._set_status("")
        self._show_error(message)
        # Clear the password field so user can retry
        self.password_var.set("")
        self.password_entry.focus()

    def _launch_main_app(self) -> None:
        """Destroy this window and invoke the success callback."""
        self.destroy()
        self.on_success(self.config)

    # ------------------------------------------------------------------
    # UI helpers
    # ------------------------------------------------------------------

    def _set_busy(self, busy: bool) -> None:
        if busy:
            self.login_btn.config(state="disabled")
            self.progress.start(12)
        else:
            self.login_btn.config(state="normal")
            self.progress.stop()

    def _show_error(self, message: str) -> None:
        self.error_var.set(message)

    def _set_status(self, text: str) -> None:
        self.status_var.set(text)
