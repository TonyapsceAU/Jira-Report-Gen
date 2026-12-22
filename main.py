"""Entry point with startup timing (Python phase only)."""
from time import perf_counter
import os
import tempfile
from pathlib import Path

_START = perf_counter()
_EVENTS = []

def startup_mark(label):
    _EVENTS.append((label, perf_counter() - _START))

def startup_finish():
    startup_mark('GUI idle / ready')
    lines = ['[Startup Performance] Python-side startup (excludes PyInstaller bootloader):']
    previous = 0.0
    for label, elapsed in _EVENTS:
        lines.append(f'[Startup] {label}: +{elapsed - previous:.3f}s (cumulative {elapsed:.3f}s)')
        previous = elapsed
    lines.append(f'[Startup] Total Python-to-GUI-ready: {previous:.3f}s')
    # TEMP is writable in both source and frozen builds.
    path = Path(tempfile.gettempdir()) / 'Jira_Report_Generator_startup.log'
    try:
        path.write_text('\n'.join(lines) + '\n', encoding='utf-8')
    except OSError:
        pass
    for line in lines:
        print(line)

startup_mark('Entry point initialized')
from ui import launch_ui
startup_mark('UI and report_generator imports completed')
if __name__ == '__main__':
    launch_ui(startup_mark=startup_mark, startup_finish=startup_finish)
