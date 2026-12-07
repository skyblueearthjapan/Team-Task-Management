"""worker（実装仕様 9 章）。docker compose の worker サービスで `python -m app.worker`。

| 仕事 | いつ |
|---|---|
| master_sync | 毎日 6:10（日本時間）。管理画面のボタンでも動く |
| lease_sweep | 1 分ごと |
| nippo_retry | 1 分ごと |
| device_watch | 10 分ごと（中で平日 8〜19 時・1 日 1 回に絞る） |
| writeback | 毎時（production かつ WRITEBACK_UNTIL まで）。worker を起動した直後の枠では動かさない（罠 24） |
| purge | 毎日 3 時台（古い Idempotency-Key・ticket を消す） |
backup は backup コンテナ（pg_dump、毎晩 2:30）。

予定の枠（毎日・毎時）は job_runs で判定する。枠を始めるときに行を書いて確定してから動かすので、同じ枠では 1 回だけ。
1 分ごとの仕事は、何かをしたときと失敗したときだけ job_runs に残す（行が増えすぎないため）。
手で 1 回動かす: `python -m app.worker run <名前>`。
"""
from __future__ import annotations

import logging
import signal
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from typing import Any, Callable

from sqlalchemy import select
from sqlalchemy.orm import Session

from app.models import JobRun
from app.timeutil import now_utc, to_jst

log = logging.getLogger(__name__)

TICK_SECONDS = 5.0


def _master_sync(db: Session) -> Any:
    from app.services.master_sync import sync_masters

    return sync_masters(db)


def _lease_sweep(db: Session) -> Any:
    from app.services.mail_jobs import lease_sweep

    return lease_sweep(db)


def _nippo_retry(db: Session) -> Any:
    from app.services.nippo import retry_due

    return retry_due(db)


def _device_watch(db: Session) -> Any:
    from app.services.device_watch import run

    return run(db)


def _writeback(db: Session) -> Any:
    from app.services.writeback import run

    return run(db)


def _purge(db: Session) -> Any:
    from sqlalchemy import delete

    from app import idempotency
    from app.models import DeviceTicket, WebSession

    now = now_utc()
    keys = idempotency.purge(db)
    tickets = db.execute(delete(DeviceTicket).where(DeviceTicket.expires_at < now - timedelta(days=1))).rowcount
    sessions = db.execute(delete(WebSession).where(WebSession.expires_at < now)).rowcount
    return {"idempotencyKeys": keys, "tickets": int(tickets or 0), "webSessions": int(sessions or 0)}


@dataclass(frozen=True)
class Task:
    fn: Callable[[Session], Any]
    every_minutes: int | None = None  # n 分ごと
    daily_at: tuple[int, int] | None = None  # 日本時間 (時, 分) から、その日 1 回
    hourly: bool = False
    skip_at_startup: bool = False
    record_always: bool = True


TASKS: dict[str, Task] = {
    "master_sync": Task(_master_sync, daily_at=(6, 10)),
    "lease_sweep": Task(_lease_sweep, every_minutes=1, record_always=False),
    "nippo_retry": Task(_nippo_retry, every_minutes=1, record_always=False),
    "device_watch": Task(_device_watch, every_minutes=10, record_always=False),
    "writeback": Task(_writeback, hourly=True, skip_at_startup=True),
    "purge": Task(_purge, daily_at=(3, 0)),
}


def slot_start(task: Task, now: datetime) -> datetime | None:
    """毎日・毎時の仕事の、今の枠の始まり（UTC）。枠の外なら None。n 分ごとの仕事は None。"""
    jst = to_jst(now)
    if task.hourly:
        start = jst.replace(minute=0, second=0, microsecond=0)
    elif task.daily_at is not None:
        h, m = task.daily_at
        start = jst.replace(hour=h, minute=m, second=0, microsecond=0)
        if jst < start:
            return None
    else:
        return None
    return start.astimezone(timezone.utc)


def _did_something(result: Any) -> bool:
    if isinstance(result, dict):
        return any(isinstance(v, (int, float)) and not isinstance(v, bool) and v for v in result.values()) \
            or bool(result.get("notified"))
    return bool(result)


def run_task(session_factory: Callable[[], Session], name: str, now: datetime | None = None,
             marker: int | None = None) -> JobRun | None:
    """仕事を 1 つ動かし、job_runs に結果を書く（record_always=False で何もなければ書かない）。"""
    task = TASKS[name]
    started = now or now_utc()
    ok, detail = False, None
    with session_factory() as db:
        try:
            result = task.fn(db)
            db.commit()
            ok = not (isinstance(result, dict) and result.get("ok") is False)
            detail = result
        except Exception as exc:  # noqa: BLE001 - 記録して次の枠を待つ
            db.rollback()
            log.exception("task failed: %s", name)
            detail = {"error": f"{type(exc).__name__}: {exc}"[:2000]}
    if marker is None and not task.record_always and ok and not _did_something(detail):
        return None
    with session_factory() as db:
        row = db.get(JobRun, marker) if marker is not None else None
        if row is None:
            row = JobRun(job=name, started_at=started)
            db.add(row)
        row.finished_at, row.ok = now_utc(), ok
        row.detail = _jsonable(detail)
        db.commit()
        return row


def _jsonable(value: Any) -> Any:
    import json

    try:
        json.dumps(value, ensure_ascii=False)
        return value
    except (TypeError, ValueError):
        return {"repr": str(value)[:2000]}


@dataclass
class Worker:
    session_factory: Callable[[], Session]
    now: Callable[[], datetime] = now_utc
    started: bool = False
    stopping: bool = False
    last_run: dict[str, datetime] = field(default_factory=dict)

    def due(self) -> list[tuple[str, int | None]]:
        now = self.now()
        first = not self.started
        self.started = True
        out: list[tuple[str, int | None]] = []
        with self.session_factory() as db:
            for name, task in TASKS.items():
                if task.every_minutes is not None:
                    last = self.last_run.get(name)
                    if last is None or now - last >= timedelta(minutes=task.every_minutes):
                        self.last_run[name] = now
                        out.append((name, None))
                    continue
                start = slot_start(task, now)
                if start is None:
                    continue
                taken = db.scalars(select(JobRun.id).where(JobRun.job == name, JobRun.started_at >= start)
                                   .limit(1)).first()
                if taken is not None:
                    continue
                if first and task.skip_at_startup:
                    db.add(JobRun(job=name, started_at=now, finished_at=now, ok=True,
                                  detail={"skipped": "worker started in this slot"}))
                    db.commit()
                    continue
                row = JobRun(job=name, started_at=now, ok=None, detail={"running": True})
                db.add(row)
                db.commit()
                out.append((name, row.id))
        return out

    def tick(self) -> None:
        try:
            for name, marker in self.due():
                run_task(self.session_factory, name, self.now(), marker)
        except Exception:  # noqa: BLE001
            log.exception("scheduler failed")

    def run_forever(self) -> None:  # pragma: no cover - VPS で動かす
        signal.signal(signal.SIGTERM, lambda *_: setattr(self, "stopping", True))
        while not self.stopping:
            self.tick()
            time.sleep(TICK_SECONDS)


def main(argv: list[str] | None = None) -> None:  # pragma: no cover - VPS で動かす
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
    from app import safety
    from app.config import get_settings
    from app.db import get_sessionmaker

    settings = get_settings()  # fail-closed
    safety.verify_startup(settings)
    sf = get_sessionmaker()
    args = list(sys.argv[1:] if argv is None else argv)
    if args[:1] == ["run"] and len(args) == 2 and args[1] in TASKS:
        row = run_task(sf, args[1])
        print(f"{args[1]}: ok={row.ok if row else True} {row.detail if row else 'nothing to do'}")
        return
    if args:
        sys.exit("usage: python -m app.worker [run <" + "|".join(TASKS) + ">]")
    log.info("starting teamtask worker (APP_ENV=%s, tasks=%s)", settings.app_env, ", ".join(TASKS))
    Worker(session_factory=sf).run_forever()


if __name__ == "__main__":  # pragma: no cover
    # `python -m app.worker` で __main__ と app.worker の 2 つに読まれないよう、app.worker の main を呼ぶ（罠 73）
    from app import worker as _worker

    _worker.main()
