import hashlib
import json
import os
import tempfile
import threading
from datetime import datetime, timezone
from pathlib import Path


class MismatchSnapshotStore:
    """Persist only hashed mismatch signatures locally; never writes to either DB."""

    _lock = threading.Lock()

    def __init__(self, path=None):
        self.path = Path(
            path or os.getenv(
                "MISMATCH_STATE_FILE",
                str(Path(__file__).resolve().parent / "runtime" / "mismatch_state.json")
            )
        )

    @staticmethod
    def signature_for(mismatch):
        return MismatchSnapshotStore._signature(mismatch)

    @staticmethod
    def _signature(mismatch):
        # Hash the identity and compared values; do not persist employee IDs or punch values.
        payload = {
            "employee_id": str(mismatch.get("employee_id", "")),
            "attendance_date": str(mismatch.get("attendance_date", "")),
            "mismatch_types": sorted(mismatch.get("mismatch_types", [])),
            "lumax_in": str(mismatch.get("lumax_in", "")),
            "lumax_out": str(mismatch.get("lumax_out", "")),
            "mantra_in": str(mismatch.get("mantra_in", "")),
            "mantra_out": str(mismatch.get("mantra_out", "")),
        }
        encoded = json.dumps(payload, sort_keys=True, separators=(",", ":")).encode()
        return hashlib.sha256(encoded).hexdigest()

    def identify_new(self, scope, current_mismatches, historical_mismatches, today):
        """First run seeds older history and surfaces today's mismatches.

        Later runs surface only mismatch signatures not seen in earlier polling cycles.
        """
        with self._lock:
            state = self._read()
            scopes = state.setdefault("scopes", {})
            scope_state = scopes.get(scope)
            current_signatures = {
                self._signature(item): item for item in current_mismatches
            }

            if scope_state is None:
                older = [
                    item for item in historical_mismatches
                    if str(item.get("attendance_date", "")) < today
                ]
                seen = {
                    self._signature(item): datetime.now(timezone.utc).isoformat()
                    for item in older
                }
                today_items = [
                    item for item in current_mismatches
                    if str(item.get("attendance_date", "")) == today
                ]
                for item in today_items:
                    seen[self._signature(item)] = datetime.now(timezone.utc).isoformat()
                scopes[scope] = {"seen": seen, "initialized": True}
                self._write(state)
                return today_items, True

            seen = scope_state.setdefault("seen", {})
            new_items = [
                item for signature, item in current_signatures.items()
                if signature not in seen
            ]
            now = datetime.now(timezone.utc).isoformat()
            for signature in current_signatures:
                seen[signature] = now

            # Retain a bounded set of hashes only, so local state does not grow forever.
            if len(seen) > 50000:
                keep = list(seen.items())[-40000:]
                scope_state["seen"] = dict(keep)

            self._write(state)
            return new_items, False

    def _read(self):
        try:
            with self.path.open("r", encoding="utf-8") as handle:
                data = json.load(handle)
            if not isinstance(data, dict):
                return {"scopes": {}}
            return data
        except FileNotFoundError:
            return {"scopes": {}}
        except (json.JSONDecodeError, OSError):
            # Do not silently overwrite corrupt state; fail clearly.
            raise RuntimeError(
                f"Mismatch state file is unreadable: {self.path}. "
                "Back it up and repair or remove it before restarting monitoring."
            )

    def _write(self, state):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        fd, temp_name = tempfile.mkstemp(
            prefix="mismatch_state_", suffix=".tmp", dir=str(self.path.parent)
        )
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                json.dump(state, handle)
                handle.flush()
                os.fsync(handle.fileno())
            os.replace(temp_name, self.path)
        finally:
            if os.path.exists(temp_name):
                os.unlink(temp_name)

    def unmark(self, scope, mismatches):
        """Remove signatures after an AI failure so the next poll can retry."""
        with self._lock:
            state = self._read()
            scope_state = state.get("scopes", {}).get(scope)
            if not scope_state:
                return
            seen = scope_state.setdefault("seen", {})
            for mismatch in mismatches:
                seen.pop(self._signature(mismatch), None)
            self._write(state)
