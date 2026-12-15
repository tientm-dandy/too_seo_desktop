from __future__ import annotations

import sys
import codecs
from pathlib import Path

from PySide6.QtCore import QObject, QProcess, QProcessEnvironment, QTimer, Signal


class EngineProcessRunner(QObject):
    output_line = Signal(str)
    started = Signal()
    finished = Signal(int)
    state_changed = Signal(str)

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.process = QProcess(self)
        self.process.setProcessChannelMode(QProcess.MergedChannels)
        self.process.readyReadStandardOutput.connect(self._read_output)
        self.process.started.connect(self.started)
        self.process.finished.connect(self._on_finished)
        self._buffer = ""
        self._decoder = codecs.getincrementaldecoder('utf-8')(errors='replace')

    def is_running(self) -> bool:
        return self.process.state() != QProcess.NotRunning

    def start(
        self,
        app_script: Path,
        worker_args: list[str],
        working_directory: Path,
        env_overrides: dict[str, str] | None = None,
        worker_marker: str = "--engine-worker",
    ) -> None:
        if self.is_running():
            raise RuntimeError("Engine đang chạy.")

        working_directory.mkdir(parents=True, exist_ok=True)
        self.process.setWorkingDirectory(str(working_directory))

        env = QProcessEnvironment.systemEnvironment()
        env.insert("PYTHONUTF8", "1")
        env.insert("PYTHONIOENCODING", "utf-8")
        env.insert("PYTHONUNBUFFERED", "1")
        for key, value in (env_overrides or {}).items():
            env.insert(str(key), str(value))
        self.process.setProcessEnvironment(env)

        if getattr(sys, "frozen", False):
            program = sys.executable
            args = [worker_marker, *worker_args]
        else:
            program = sys.executable
            args = ["-u", str(app_script), worker_marker, *worker_args]

        self.state_changed.emit("starting")
        self.process.start(program, args)

    def stop(self) -> None:
        if not self.is_running():
            return
        self.state_changed.emit("stopping")
        self.process.terminate()
        QTimer.singleShot(3000, self._force_kill_if_needed)

    def _force_kill_if_needed(self) -> None:
        if self.is_running():
            self.process.kill()

    def _read_output(self) -> None:
        data = self._decoder.decode(bytes(self.process.readAllStandardOutput()))
        self._buffer += data
        while "\n" in self._buffer:
            line, self._buffer = self._buffer.split("\n", 1)
            self.output_line.emit(line.rstrip("\r"))

    def _on_finished(self, exit_code: int, _exit_status) -> None:
        self._read_output()
        self._buffer += self._decoder.decode(b'', final=True)
        if self._buffer.strip():
            self.output_line.emit(self._buffer.strip())
        self._buffer = ""
        self._decoder.reset()
        self.state_changed.emit("finished")
        self.finished.emit(int(exit_code))
