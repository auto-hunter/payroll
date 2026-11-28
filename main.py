import pandas as pd

from config.data_config import (
    INPUT_FILE_NAME,
    DEDUCT_FILE_NAME,
    DEDUCTION_COL,
    USER_ID_COL,
    NATIONALITY_COL,
    HIRE_DATE_COL,
    PERSONAL_SHEET_COMMENTS,
    DEFAULT_PERSONAL_SHEET_COMMENT,
)
from config.excel_config import (
    personal_conditional_formats,
    personal_formula_columns,
    personal_summary_formulas,
    overall_formula_columns,
    OUTPUT_FILE_NAME
)

from validator.input_validator import valid_input_file

from preprocessor.pipeline import preprocess_commute_logs

from exporter.excel_writer import write_dataframe_by_name


# 입력 파일 읽기 (캡스)
df_raw = pd.read_excel(INPUT_FILE_NAME)

if valid_input_file(df_raw)[0]:
    print('검증성공')
    print(df_raw.shape)
else:
    print('검증실패')

df_commute = preprocess_commute_logs(df_raw)
print('전처리 완료')
print(df_commute.shape)


# 공제 정보
df_deductions = pd.read_excel(DEDUCT_FILE_NAME)
if NATIONALITY_COL not in df_deductions.columns:
    raise KeyError(f"공제 정보에 {NATIONALITY_COL} 컬럼이 없습니다.")
if HIRE_DATE_COL not in df_deductions.columns:
    raise KeyError(f"공제 정보에 {HIRE_DATE_COL} 컬럼이 없습니다.")

df_deductions[USER_ID_COL] = df_deductions[USER_ID_COL].astype(str).str.zfill(4) # 사용자ID를 4자리 문자열로 변환
df_commute[USER_ID_COL] = df_commute[USER_ID_COL].astype(str).str.zfill(4)

# 개인 시트의 일자별 수식에서 입사일을 참조할 수 있도록 직원 마스터와 결합한다.
raw_hire_dates = df_deductions[HIRE_DATE_COL]
parsed_hire_dates = pd.to_datetime(raw_hire_dates, errors="coerce")
nonblank_hire_dates = raw_hire_dates.notna() & raw_hire_dates.astype(str).str.strip().ne("")
invalid_hire_dates = nonblank_hire_dates & parsed_hire_dates.isna()
if invalid_hire_dates.any():
    invalid_user_ids = df_deductions.loc[invalid_hire_dates, USER_ID_COL].tolist()
    raise ValueError(f"입사일을 날짜로 변환할 수 없습니다: {invalid_user_ids}")

employee_hire_dates = df_deductions[[USER_ID_COL]].copy()
employee_hire_dates[HIRE_DATE_COL] = parsed_hire_dates
df_commute = df_commute.merge(
    employee_hire_dates,
    on=USER_ID_COL,
    how="left",
    validate="many_to_one",
)

personal_comments = {
    row[USER_ID_COL]: PERSONAL_SHEET_COMMENTS.get(
        str(row[NATIONALITY_COL]).strip(),
        DEFAULT_PERSONAL_SHEET_COMMENT,
    )
    for _, row in df_deductions.iterrows()
}
df_deductions = df_deductions[[USER_ID_COL] + DEDUCTION_COL] # 필요한 컬럼만 유지

# 엑셀 출력
write_dataframe_by_name(
    df_commute,
    output_path=OUTPUT_FILE_NAME,
    personal_formula_columns=personal_formula_columns,
    personal_conditional_formats=personal_conditional_formats,
    personal_summary_formulas=personal_summary_formulas,
    overall_formula_columns=overall_formula_columns,
    user_id_col=USER_ID_COL,
    df_deductions = df_deductions,
    personal_comments=personal_comments,
)
print("엑셀 출력 완료")
