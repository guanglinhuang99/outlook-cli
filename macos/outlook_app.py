"""Keep Outlook for Mac running so its local cache keeps receiving new mail."""
from __future__ import annotations

import os
import subprocess
import sys
import time

APP_NAME = "Microsoft Outlook"
# Full executable path: macOS truncates process names to 16 characters for pgrep -x.
PROCESS_PATTERN = "Microsoft Outlook.app/Contents/MacOS/Microsoft Outlook"
LAUNCH_INTERVAL_SECONDS = 120

STARTED = ("Outlook was not running and has been opened in the background. "
           "Mail that arrived while it was closed may take a few minutes to appear; repeat the request later for the latest mail.")
NOT_RUNNING = ("Outlook is not running, so these results only include mail synced before it closed. "
               "Open Outlook to receive new mail.")
LAUNCH_FAILED = ("Outlook is not running and could not be opened automatically, so these results only include mail "
                 "synced before it closed. Open Outlook to receive new mail.")


class OutlookApp:
    def __init__(self, run=subprocess.run, platform=sys.platform, clock=time.monotonic, environ=os.environ):
        self._run, self._platform, self._clock, self._environ = run, platform, clock, environ
        self._last_launch = None

    def _running(self):
        result = self._run(["pgrep", "-f", PROCESS_PATTERN], capture_output=True, timeout=5)
        return result.returncode == 0

    def notice(self):
        """Return None while Outlook runs, otherwise a connection state and warning."""
        if self._platform != "darwin":
            return None
        try:
            if self._running():
                return None
        except (OSError, subprocess.SubprocessError):
            return None
        if self._environ.get("OUTLOOK_AUTO_START", "1") == "0":
            return {"outlook_connection": "not_running", "warning": {"code": "OUTLOOK_NOT_RUNNING", "message": NOT_RUNNING}}
        now = self._clock()
        if self._last_launch is not None and now - self._last_launch < LAUNCH_INTERVAL_SECONDS:
            return {"outlook_connection": "starting", "warning": {"code": "OUTLOOK_STARTED", "message": STARTED}}
        self._last_launch = now
        try:
            # -g keeps the user's current app in front; -j opens Outlook hidden.
            launched = self._run(["open", "-g", "-j", "-a", APP_NAME], capture_output=True, timeout=15).returncode == 0
        except (OSError, subprocess.SubprocessError):
            launched = False
        if not launched:
            return {"outlook_connection": "not_running", "warning": {"code": "OUTLOOK_NOT_RUNNING", "message": LAUNCH_FAILED}}
        return {"outlook_connection": "started", "warning": {"code": "OUTLOOK_STARTED", "message": STARTED}}
