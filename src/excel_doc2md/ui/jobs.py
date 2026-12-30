"""Thread-safe background job runner for long-running pipeline stages in the local Web UI."""

from __future__ import annotations

import threading
import uuid
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any, Literal

from excel_doc2md.models import utc_now_iso

JobStatus = Literal["queued", "running", "completed", "failed"]


class JobConflictError(RuntimeError):
    """Raised when a run already has an unfinished job."""

    def __init__(self, active_stage: str) -> None:
        super().__init__(f"{active_stage} is still running for this run")
        self.active_stage = active_stage


@dataclass
class JobRecord:
    """Lifecycle and outcome metadata for one UI-triggered pipeline job."""

    job_id: str
    stage: str
    project: str
    run_id: str
    status: JobStatus = "queued"
    created_at: str = field(default_factory=utc_now_iso)
    started_at: str | None = None
    finished_at: str | None = None
    result: dict[str, Any] = field(default_factory=dict)
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "job_id": self.job_id,
            "stage": self.stage,
            "project": self.project,
            "run_id": self.run_id,
            "status": self.status,
            "created_at": self.created_at,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "result": self.result,
            "error": self.error,
        }


class JobManager:
    """Run pipeline stages asynchronously in background threads so the local UI stays responsive."""

    def __init__(self, max_history: int = 50) -> None:
        self._lock = threading.Lock()
        self._jobs: dict[str, JobRecord] = {}
        self._order: list[str] = []
        self._max_history = max_history

    def submit(
        self,
        *,
        stage: str,
        project: str,
        run_id: str,
        fn: Callable[[], dict[str, Any]],
    ) -> JobRecord:
        job_id = uuid.uuid4().hex[:12]
        record = JobRecord(job_id=job_id, stage=stage, project=project, run_id=run_id)
        with self._lock:
            active = self._active_stage_locked(project, run_id)
            if active is not None:
                raise JobConflictError(active)
            self._jobs[job_id] = record
            self._order.append(job_id)
            while len(self._order) > self._max_history:
                evict = self._order.pop(0)
                self._jobs.pop(evict, None)

        def _worker() -> None:
            with self._lock:
                record.status = "running"
                record.started_at = utc_now_iso()
            try:
                res = fn()
                with self._lock:
                    record.result = res
                    record.status = "completed"
                    record.finished_at = utc_now_iso()
            except Exception as exc:
                with self._lock:
                    record.error = f"{type(exc).__name__}: {exc}"
                    record.status = "failed"
                    record.finished_at = utc_now_iso()

        thread = threading.Thread(target=_worker, name=f"ui-job-{job_id}", daemon=True)
        thread.start()
        return record

    def _active_stage_locked(self, project: str, run_id: str) -> str | None:
        for rec in self._jobs.values():
            if (rec.project, rec.run_id) == (project, run_id) and rec.status in {
                "queued",
                "running",
            }:
                return rec.stage
        return None

    def active_stage(self, project: str, run_id: str) -> str | None:
        """Return the stage currently queued or running for a run, if any."""
        with self._lock:
            return self._active_stage_locked(project, run_id)

    def get(self, job_id: str) -> JobRecord | None:
        with self._lock:
            return self._jobs.get(job_id)

    def list_recent(self, limit: int = 20) -> list[dict[str, Any]]:
        with self._lock:
            recent_ids = list(reversed(self._order[-limit:]))
            return [self._jobs[jid].to_dict() for jid in recent_ids if jid in self._jobs]
