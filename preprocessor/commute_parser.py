"""개별 출입 이벤트를 출퇴근 근무 기록으로 조합한다."""

from __future__ import annotations

import pandas as pd

from config.data_config import (
    COMPANY_COL,
    COMMUTE_SHIFT_SCHEDULES,
    COMMUTE_VALIDATION_REASON_COL,
    COMMUTE_VALIDATION_TOLERANCE,
    END_COL,
    INFERRED_SHIFT_COL,
    INPUT_FILE_REQUIRED_COLUMNS,
    MAX_WORK_HOURS,
    START_COL,
    USER_ID_COL,
    WORK_DATE_COL,
)


def _shift_week_start(
    work_date: pd.Timestamp,
    shift: str | None = None,
) -> pd.Timestamp:
    """근무조 판단용 주차를 반환한다.

    일요일 야간 근무는 다음 주 근무조의 근거이므로 다음 날
    월요일에 귀속시키고, 월~토요일은 해당 주 월요일에 귀속시킨다.
    """
    normalized = pd.Timestamp(work_date).normalize()
    if normalized.weekday() == 6 and shift == "야간":
        return normalized + pd.Timedelta(days=1)
    return normalized - pd.Timedelta(days=normalized.weekday())


def validate_and_correct_commute_records(df: pd.DataFrame) -> pd.DataFrame:
    """파싱 결과의 주간·야간조 일치 여부를 검증하고 명확한 날짜만 보정한다.

    사용자별·주차별 완성된 기록의 출근 시각을 기준으로 근무조를
    판단한다. 야간조의 예정 퇴근시간과 일치하는 퇴근만 있는 행은
    근무일자를 전날로 보정한다. 누락 출근·퇴근시간은 새로 만들지 않는다.
    """
    if df is None or df.empty:
        result = df.copy() if df is not None else pd.DataFrame()
        result[INFERRED_SHIFT_COL] = pd.Series(dtype="object")
        result[COMMUTE_VALIDATION_REASON_COL] = pd.Series(dtype="object")
        return result

    required_columns = (USER_ID_COL, WORK_DATE_COL, START_COL, END_COL)
    missing_columns = [column for column in required_columns if column not in df.columns]
    if missing_columns:
        raise KeyError(
            f"출퇴근 검증에 필요한 컬럼이 없습니다: {', '.join(missing_columns)}"
        )

    working = df.copy()
    starts = pd.to_datetime(working[START_COL], errors="coerce")
    ends = pd.to_datetime(working[END_COL], errors="coerce")
    work_dates = pd.to_datetime(working[WORK_DATE_COL], errors="coerce").dt.normalize()
    if work_dates.isna().any():
        raise ValueError(f"{WORK_DATE_COL} 컬럼에 날짜로 변환할 수 없는 값이 있습니다.")

    tolerance = pd.Timedelta(COMMUTE_VALIDATION_TOLERANCE)
    working[WORK_DATE_COL] = work_dates
    working[INFERRED_SHIFT_COL] = ""
    working[COMMUTE_VALIDATION_REASON_COL] = ""

    def expected_time(work_date, shift, column):
        return work_date + pd.Timedelta(COMMUTE_SHIFT_SCHEDULES[shift][column])

    # 완성된 기록 중 출근 시간이 허용 범위에 드는 기록만 근무조 판단에 사용한다.
    shift_evidence = []
    complete_mask = starts.notna() & ends.notna()
    for index in working.index[complete_mask]:
        distances = {
            shift: abs(starts.loc[index] - expected_time(work_dates.loc[index], shift, START_COL))
            for shift in COMMUTE_SHIFT_SCHEDULES
        }
        nearest_shift = min(distances, key=distances.get)
        if distances[nearest_shift] <= tolerance:
            shift_evidence.append(
                {
                    USER_ID_COL: working.at[index, USER_ID_COL],
                    "_주차": _shift_week_start(
                        work_dates.loc[index], nearest_shift
                    ),
                    "_근무조": nearest_shift,
                }
            )

    shift_by_user_week = {}
    if shift_evidence:
        evidence_df = pd.DataFrame(shift_evidence)
        for key, group in evidence_df.groupby([USER_ID_COL, "_주차"], sort=False):
            counts = group["_근무조"].value_counts()
            # 주간·야간 근거 수가 같으면 근무조를 자동 판단하지 않는다.
            if len(counts) > 1 and counts.iloc[0] == counts.iloc[1]:
                continue
            shift_by_user_week[key] = counts.index[0]

    for index in working.index:
        work_date = work_dates.loc[index]
        start_time = starts.loc[index]
        end_time = ends.loc[index]
        user_id = working.at[index, USER_ID_COL]

        # 퇴근만 있는 행은 전날 야간근무일 수 있으므로 두 주차를 확인한다.
        current_week = _shift_week_start(work_date)
        previous_date = work_date - pd.Timedelta(days=1)
        previous_week = _shift_week_start(previous_date, "야간")
        current_shift = shift_by_user_week.get((user_id, current_week))
        if work_date.weekday() == 6:
            next_week = _shift_week_start(work_date, "야간")
            if shift_by_user_week.get((user_id, next_week)) == "야간":
                current_shift = "야간"
        previous_shift = shift_by_user_week.get((user_id, previous_week))

        if pd.isna(start_time) and pd.notna(end_time) and previous_shift == "야간":
            expected_end = expected_time(previous_date, "야간", END_COL)
            if abs(end_time - expected_end) <= tolerance:
                working.at[index, WORK_DATE_COL] = previous_date
                working.at[index, INFERRED_SHIFT_COL] = "야간"
                working.at[index, COMMUTE_VALIDATION_REASON_COL] = (
                    "야간조 익일 퇴근: 근무일자를 전날로 보정"
                )
                continue

        shift = current_shift
        if shift is None:
            if pd.isna(start_time) != pd.isna(end_time):
                working.at[index, COMMUTE_VALIDATION_REASON_COL] = "근무조 판단 근거 부족"
            continue

        # 퇴근으로 파싱됐지만 해당 근무조의 예정 출근시간과
        # 명확히 일치하면 출근 태그로 재분류한다.
        if pd.isna(start_time) and pd.notna(end_time):
            scheduled_start = expected_time(work_date, shift, START_COL)
            if abs(end_time - scheduled_start) <= tolerance:
                working.at[index, START_COL] = end_time
                working.at[index, END_COL] = pd.NaT
                working.at[index, INFERRED_SHIFT_COL] = shift
                working.at[index, COMMUTE_VALIDATION_REASON_COL] = (
                    f"{shift}조 예정 출근시간 일치: 퇴근→출근 보정"
                )
                continue

        # 출근으로 파싱된 시각이 예정 퇴근시간과 일치하면
        # 퇴근 태그로 재분류한다. 야간조 익일 퇴근은 근무일자도 전날로 보정한다.
        if pd.notna(start_time) and pd.isna(end_time):
            scheduled_end = expected_time(work_date, shift, END_COL)
            corrected_work_date = work_date
            if shift == "야간" and previous_shift == "야간":
                previous_scheduled_end = expected_time(previous_date, "야간", END_COL)
                if abs(start_time - previous_scheduled_end) <= tolerance:
                    scheduled_end = previous_scheduled_end
                    corrected_work_date = previous_date

            if abs(start_time - scheduled_end) <= tolerance:
                working.at[index, START_COL] = pd.NaT
                working.at[index, END_COL] = start_time
                working.at[index, WORK_DATE_COL] = corrected_work_date
                working.at[index, INFERRED_SHIFT_COL] = shift
                working.at[index, COMMUTE_VALIDATION_REASON_COL] = (
                    f"{shift}조 예정 퇴근시간 일치: 출근→퇴근 보정"
                )
                continue

        working.at[index, INFERRED_SHIFT_COL] = shift
        reasons = []
        if pd.notna(start_time):
            scheduled_start = expected_time(work_date, shift, START_COL)
            if abs(start_time - scheduled_start) > tolerance:
                reasons.append(f"{shift}조 출근시간 불일치")
        if pd.notna(end_time):
            scheduled_end = expected_time(work_date, shift, END_COL)
            if abs(end_time - scheduled_end) > tolerance:
                reasons.append(f"{shift}조 퇴근시간 불일치")
        working.at[index, COMMUTE_VALIDATION_REASON_COL] = ", ".join(reasons)

    return working


def consolidate_unique_work_dates(df: pd.DataFrame) -> pd.DataFrame:
    """사용자별 근무일자를 한 행으로 병합하고 유일성을 보장한다.

    근무일자 보정 과정에서 기존 날짜와 겹친 행이 생길 수 있으므로 모든
    보정이 끝난 뒤 호출한다. 동일 사용자·근무일자의 출근시간은 가장 이른
    값, 퇴근시간은 가장 늦은 값을 사용한다. 이름과 등록사업장이 서로
    다르면 잘못된 직원을 합치지 않도록 오류를 발생시킨다.
    """
    if df is None or df.empty:
        return df.copy() if df is not None else pd.DataFrame()

    required_columns = (USER_ID_COL, WORK_DATE_COL, START_COL, END_COL)
    missing_columns = [column for column in required_columns if column not in df.columns]
    if missing_columns:
        raise KeyError(
            f"근무일자 병합에 필요한 컬럼이 없습니다: {', '.join(missing_columns)}"
        )

    working = df.copy()
    working[WORK_DATE_COL] = pd.to_datetime(
        working[WORK_DATE_COL], errors="coerce"
    ).dt.normalize()
    if working[WORK_DATE_COL].isna().any():
        raise ValueError(f"{WORK_DATE_COL} 컬럼에 날짜로 변환할 수 없는 값이 있습니다.")

    identity_columns = [
        column for column in ("이름", COMPANY_COL) if column in working.columns
    ]
    merged_rows = []

    for (user_id, work_date), group in working.groupby(
        [USER_ID_COL, WORK_DATE_COL], sort=False, dropna=False
    ):
        for column in identity_columns:
            values = group[column].dropna().unique()
            if len(values) > 1:
                raise ValueError(
                    f"{user_id}의 {work_date:%Y-%m-%d} {column} 값이 서로 다릅니다: "
                    + ", ".join(map(str, values))
                )

        merged = group.iloc[0].copy()
        starts = pd.to_datetime(group[START_COL], errors="coerce").dropna()
        ends = pd.to_datetime(group[END_COL], errors="coerce").dropna()
        merged[START_COL] = starts.min() if not starts.empty else pd.NaT
        merged[END_COL] = ends.max() if not ends.empty else pd.NaT

        if pd.notna(merged[START_COL]) and pd.notna(merged[END_COL]):
            duration = merged[END_COL] - merged[START_COL]
            if duration < pd.Timedelta(0) or duration > pd.Timedelta(hours=MAX_WORK_HOURS):
                raise ValueError(
                    f"{user_id}의 {work_date:%Y-%m-%d} 병합 근무시간이 "
                    f"허용 범위(0~{MAX_WORK_HOURS}시간)를 벗어났습니다."
                )

        shift_conflict = False
        if INFERRED_SHIFT_COL in group.columns:
            shifts = [
                str(value).strip()
                for value in group[INFERRED_SHIFT_COL].dropna()
                if str(value).strip()
            ]
            shift_conflict = len(set(shifts)) > 1
            merged[INFERRED_SHIFT_COL] = shifts[0] if len(set(shifts)) == 1 else ""

        if COMMUTE_VALIDATION_REASON_COL in group.columns:
            reasons = dict.fromkeys(
                str(value).strip()
                for value in group[COMMUTE_VALIDATION_REASON_COL].dropna()
                if str(value).strip()
            )
            if shift_conflict:
                reasons["중복 행의 근무조 판단이 서로 다름"] = None
            merged[COMMUTE_VALIDATION_REASON_COL] = ", ".join(reasons)

        merged_rows.append(merged)

    result = pd.DataFrame(merged_rows, columns=working.columns).reset_index(drop=True)
    if result.duplicated([USER_ID_COL, WORK_DATE_COL]).any():
        raise RuntimeError("사용자별 근무일자 유일성 보장에 실패했습니다.")
    return result


def parse_commute_logs_sequential(df: pd.DataFrame) -> pd.DataFrame:
    """이벤트 순서에 따라 출근과 다음 퇴근을 하나의 근무 건으로 조합한다.

    날짜가 바뀌어도 ``MAX_WORK_HOURS`` 이내의 퇴근은 직전 출근과
    연결하며, 근무일자는 출근 이벤트의 발생일자로 정한다. 연속 출근은
    후보로 보관하고, 퇴근과 1시간 이상 차이 나는 가장 최근 출근을
    선택한다. 출근 후 1시간 미만의 퇴근은 잘못 찍힌 이벤트로 본다.

    같은 사용자와 근무일자에 여러 근무 건이 생기면 완성된 근무 건을
    우선하고, 완성된 건이 없으면 24시간 이내에서 연결 가능한 출근과
    퇴근 중 시간 차이가 가장 짧은 조합을 선택해 한 행으로 만든다.
    """
    if df is None or df.empty:
        return pd.DataFrame()

    required_columns = (*INPUT_FILE_REQUIRED_COLUMNS, COMPANY_COL)
    missing_columns = [col for col in required_columns if col not in df.columns]
    if missing_columns:
        raise KeyError(f"필수 컬럼이 없습니다: {', '.join(missing_columns)}")

    minimum_work_duration = pd.Timedelta(hours=1)

    working = df.copy()
    working["일시"] = pd.to_datetime(
        working["발생일자"].astype(str).str.strip()
        + " "
        + working["발생시각"].astype(str).str.strip(),
        errors="coerce",
    )
    if working["일시"].isna().any():
        raise ValueError("발생일자와 발생시각에 일시로 변환할 수 없는 값이 있습니다.")

    working = working.sort_values(
        by=["사용자ID", "일시"], kind="stable"
    ).reset_index(drop=True)
    processed_records = []

    def append_record(start_row=None, end_row=None):
        source_row = start_row if start_row is not None else end_row
        start_time = start_row["일시"] if start_row is not None else pd.NaT
        end_time = end_row["일시"] if end_row is not None else pd.NaT
        work_date = (
            start_row["발생일자"]
            if start_row is not None
            else end_row["발생일자"]
        )
        processed_records.append(
            {
                "사용자ID": source_row["사용자ID"],
                "이름": source_row["이름"],
                COMPANY_COL: source_row[COMPANY_COL],
                WORK_DATE_COL: work_date,
                START_COL: start_time,
                END_COL: end_time,
            }
        )

    for _, group in working.groupby("사용자ID", sort=False):
        open_starts = []

        for _, event in group.iterrows():
            mode = event["모드"]

            if mode == "출근":
                open_starts.append(event)
                continue

            if mode != "퇴근":
                continue

            if not open_starts:
                append_record(end_row=event)
                continue

            elapsed_hours = [
                (event["일시"] - start["일시"]).total_seconds() / 3600
                for start in open_starts
            ]
            valid_start_indexes = [
                index
                for index, elapsed in enumerate(elapsed_hours)
                if 1 <= elapsed <= MAX_WORK_HOURS
            ]
            if valid_start_indexes:
                selected_index = valid_start_indexes[-1]
                for unmatched_start in open_starts[:selected_index]:
                    append_record(start_row=unmatched_start)
                append_record(
                    start_row=open_starts[selected_index],
                    end_row=event,
                )
                open_starts = []
                continue

            if any(0 <= elapsed < 1 for elapsed in elapsed_hours):
                continue

            for unmatched_start in open_starts:
                append_record(start_row=unmatched_start)
            append_record(end_row=event)
            open_starts = []

        for unmatched_start in open_starts:
            append_record(start_row=unmatched_start)

    result_df = pd.DataFrame(processed_records)
    if result_df.empty:
        return result_df

    def consolidate_same_work_date(group):
        if len(group) == 1:
            return group.iloc[0]

        complete = group.loc[
            group[START_COL].notna() & group[END_COL].notna()
        ].copy()
        if not complete.empty:
            complete["_근무시간"] = complete[END_COL] - complete[START_COL]
            valid_complete = complete.loc[
                (complete["_근무시간"] >= minimum_work_duration)
                & (
                    complete["_근무시간"]
                    <= pd.Timedelta(hours=MAX_WORK_HOURS)
                )
            ]
            if not valid_complete.empty:
                return valid_complete.sort_values(
                    "_근무시간", kind="stable"
                ).iloc[0].drop(labels="_근무시간")

        starts = group.loc[group[START_COL].notna()]
        ends = group.loc[group[END_COL].notna()]
        candidates = []
        for start_index, start_row in starts.iterrows():
            for _, end_row in ends.iterrows():
                elapsed = end_row[END_COL] - start_row[START_COL]
                if (
                    minimum_work_duration <= elapsed
                    <= pd.Timedelta(hours=MAX_WORK_HOURS)
                ):
                    candidates.append((elapsed, start_index, end_row[END_COL]))

        if candidates:
            _, start_index, end_time = min(candidates, key=lambda item: item[0])
            consolidated = group.loc[start_index].copy()
            consolidated[END_COL] = end_time
            return consolidated

        if not starts.empty:
            return starts.iloc[0]
        return ends.iloc[0]

    consolidated_rows = [
        consolidate_same_work_date(group)
        for _, group in result_df.groupby(
            ["사용자ID", WORK_DATE_COL], sort=False, dropna=False
        )
    ]
    return pd.DataFrame(consolidated_rows).reset_index(drop=True)
