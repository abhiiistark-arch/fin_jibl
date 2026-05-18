"""Thread-pool helpers for parallel PDF / file processing."""

from __future__ import annotations

import logging
import os
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Callable, Iterable, TypeVar

logger = logging.getLogger(__name__)

T = TypeVar("T")
R = TypeVar("R")

_DEFAULT_CAP = 8


def resolve_max_workers(requested: int | None = None, *, cap: int = _DEFAULT_CAP) -> int:
    """Worker count from env, explicit arg, or CPU count (capped)."""
    if requested is not None and requested > 0:
        return min(requested, cap)
    env = os.environ.get("PDF_MAX_WORKERS", "").strip()
    if env.isdigit() and int(env) > 0:
        return min(int(env), cap)
    cpus = os.cpu_count() or 4
    return max(1, min(cpus, cap))


def run_parallel_map(
    func: Callable[[T], R],
    items: Iterable[T],
    *,
    max_workers: int | None = None,
    preserve_order: bool = True,
) -> list[R]:
    """
    Run func on each item using a thread pool.

    When preserve_order is True, results match the input sequence.
    Raises the first worker exception after all tasks finish.
    """
    item_list = list(items)
    if not item_list:
        return []
    if len(item_list) == 1:
        return [func(item_list[0])]

    workers = resolve_max_workers(max_workers)
    workers = min(workers, len(item_list))
    logger.debug("Parallel map: %d item(s), %d worker(s)", len(item_list), workers)

    if preserve_order:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            return list(pool.map(func, item_list))

    results: list[R | None] = [None] * len(item_list)
    index_by_item = {id(item): i for i, item in enumerate(item_list)}
    first_error: BaseException | None = None

    with ThreadPoolExecutor(max_workers=workers) as pool:
        future_to_index = {
            pool.submit(func, item): index_by_item[id(item)] for item in item_list
        }
        for future in as_completed(future_to_index):
            idx = future_to_index[future]
            try:
                results[idx] = future.result()
            except BaseException as exc:
                if first_error is None:
                    first_error = exc
                logger.exception("Parallel task %d failed: %s", idx, exc)

    if first_error is not None:
        raise first_error
    return [r for r in results if r is not None]
