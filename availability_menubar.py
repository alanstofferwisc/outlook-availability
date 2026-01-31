#!/usr/bin/env python3
"""
Menu bar app for Outlook Availability Finder.
Click the calendar icon to copy your availability to clipboard.
"""

import rumps
import subprocess
import os

# Path to the availability script
SCRIPT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "outlook-availability.py")


class AvailabilityApp(rumps.App):
    def __init__(self):
        super(AvailabilityApp, self).__init__("📅", quit_button=None)
        self.menu = [
            rumps.MenuItem("Copy Availability", callback=self.copy_availability),
            rumps.MenuItem("Copy Availability (14 days)", callback=self.copy_availability_14),
            None,  # Separator
            rumps.MenuItem("Quit", callback=self.quit_app),
        ]

    def copy_availability(self, _):
        """Run the availability script with default settings."""
        self.run_script([])

    def copy_availability_14(self, _):
        """Run the availability script for 14 days."""
        self.run_script(["--days", "14"])

    def run_script(self, extra_args):
        """Run the availability script and show notification."""
        try:
            result = subprocess.run(
                ["python3", SCRIPT_PATH] + extra_args,
                capture_output=True,
                text=True,
                timeout=60
            )

            if result.returncode == 0:
                # Extract number of slots from output
                output = result.stdout
                rumps.notification(
                    title="Availability Copied",
                    subtitle="",
                    message="Your availability has been copied to clipboard. Paste it into your email.",
                    sound=False
                )
            else:
                rumps.notification(
                    title="Error",
                    subtitle="",
                    message=f"Failed to get availability: {result.stderr[:100]}",
                    sound=True
                )
        except subprocess.TimeoutExpired:
            rumps.notification(
                title="Timeout",
                subtitle="",
                message="Script took too long. Is Outlook running?",
                sound=True
            )
        except Exception as e:
            rumps.notification(
                title="Error",
                subtitle="",
                message=str(e)[:100],
                sound=True
            )

    def quit_app(self, _):
        rumps.quit_application()


if __name__ == "__main__":
    AvailabilityApp().run()
