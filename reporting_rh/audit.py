from __future__ import annotations

import json
from datetime import datetime

from reporting_rh.database import connect


def log_event(action: str, *, actor_username: str | None, target: str | None = None, details: dict[str, object] | None = None) -> None:
    payload = json.dumps(details or {}, ensure_ascii=True)
    with connect() as connection:
        connection.execute(
            """
            INSERT INTO audit_log (at, actor_username, action, target, details)
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                datetime.now().isoformat(timespec="seconds"),
                actor_username,
                action,
                target,
                payload,
            ),
        )
