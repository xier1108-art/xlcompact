"""Windows 파일 잠금 대응.

백신(알약, V3 등)이나 검색 색인기가 방금 저장된 파일을 검사하는 동안 잠깐
잠가두면, 그 파일을 다시 열거나 이름을 바꾸거나 지우는 작업이 'WinError 32
(다른 프로세스가 사용 중)'로 실패한다. 실제로 검증 단계가 이유 없이 실패하는
일이 있었다. 잠금은 보통 수백 ms 안에 풀리므로 짧게 몇 번 다시 시도한다."""
from __future__ import annotations

import time
from typing import Callable, TypeVar

T = TypeVar("T")


def retry_on_lock(fn: Callable[..., T], *args, attempts: int = 15, delay: float = 0.2) -> T:
    for attempt in range(attempts):
        try:
            return fn(*args)
        except PermissionError:
            if attempt == attempts - 1:
                raise
            time.sleep(delay)
    raise AssertionError("unreachable")
