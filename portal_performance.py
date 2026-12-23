"""Privacy-preserving server timing diagnostics for deployed Streamlit logs."""
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
import logging
import os
from time import perf_counter

_LOG = logging.getLogger("vit_score.performance")

@dataclass
class _Sample:
    statements: int = 0
    sql_seconds: float = 0.0

_SAMPLES = ContextVar("vit_performance_samples", default=())

def record_sql(elapsed):
    for sample in _SAMPLES.get():
        sample.statements += 1
        sample.sql_seconds += elapsed

def attach_sql_timing(engine):
    """Count SQL statements and execution time without recording SQL text/params."""
    from sqlalchemy import event

    @event.listens_for(engine, "before_cursor_execute")
    def _before(conn, cursor, statement, parameters, context, executemany):
        context._vit_started_at = perf_counter()

    @event.listens_for(engine, "after_cursor_execute")
    def _after(conn, cursor, statement, parameters, context, executemany):
        started = getattr(context, "_vit_started_at", None)
        if started is not None:
            record_sql(perf_counter() - started)

@contextmanager
def measure(operation):
    started = perf_counter()
    sample = _Sample()
    token = _SAMPLES.set((*_SAMPLES.get(), sample))
    try:
        yield
    finally:
        elapsed = perf_counter() - started
        _SAMPLES.reset(token)
        if elapsed >= 0.75 or os.getenv("VIT_PERF_LOG", "").lower() in {"1", "true"}:
            _LOG.warning("VIT PERF | %s | %.3fs | SQL statements=%d | SQL execute=%.3fs",
                         operation, elapsed, sample.statements, sample.sql_seconds)
