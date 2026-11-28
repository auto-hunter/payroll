"""출퇴근 시간을 급여 계산 규칙에 맞게 보정한다."""

from __future__ import annotations

import pandas as pd

from config.data_config import ACTUAL_END_COL, ACTUAL_START_COL, END_COL, START_COL


def _adjust_hour_by_min(
    ts: pd.Timestamp,
    mode: str = "round",
    thresh_min: int = 5,
) -> pd.Timestamp:
    """출퇴근 시간을 정시 단위로 보정한다.

    ``round``는 출근 시간에 사용한다. 분이 ``thresh_min``보다 작으면
    현재 정시로 내리고, 그 외에는 다음 정시로 올린다. 기본값 5분 기준으로
    08:04는 08:00, 08:05는 09:00이 된다.

    ``floor``는 퇴근 시간에 사용한다. ``thresh_min=56``으로 호출하면
    55분까지는 현재 정시로 내리고, 56분부터는 다음 정시로 올린다.
    예를 들어 18:55는 18:00, 18:56은 19:00이 된다.
    결측값은 그대로 반환한다.
    """
    if pd.isna(ts):
        return pd.NaT

    ts = pd.Timestamp(ts)
    if mode == "round":
        # 출근 태그: 정시 직후의 짧은 유예시간만 현재 시간으로 인정한다.
        if ts.minute < thresh_min:
            return ts.floor("h")
        return ts.floor("h") + pd.Timedelta(hours=1)

    if mode == "floor":
        # 퇴근 태그: 전달받은 분 경계부터 다음 시간으로 인정한다.
        if ts.minute < thresh_min:
            return ts.floor("h")
        return ts.floor("h") + pd.Timedelta(hours=1)

    raise ValueError("mode는 'round' 또는 'floor'만 가능합니다.")


def adjust_commute_time_columns(df: pd.DataFrame) -> pd.DataFrame:
    """raw datetime 컬럼을 분 단위 규칙에 맞게 보정한다."""
    if df is None or df.empty:
        return df.copy()

    for col in (START_COL, END_COL):
        if col not in df.columns:
            raise KeyError(f"{col} 컬럼이 없습니다.")

    working = df.copy()
    working[ACTUAL_START_COL] = working[START_COL].map(
        lambda x: _adjust_hour_by_min(x, mode="round", thresh_min=2)
    )
    working[ACTUAL_END_COL] = working[END_COL].map(
        lambda x: _adjust_hour_by_min(x, mode="floor", thresh_min=56)
    )
    return working
