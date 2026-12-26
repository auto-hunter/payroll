# 데이터파일 이름

INPUT_FILE_NAME = "caps_rawdata_2611_01.xls"
DEDUCT_FILE_NAME = "master_factory_worker.xlsx"

# 1. 월별 설정
TARGET_MONTH = "2026-11" # 계산 월
HOLIDAY_DATES = [""] # 공휴일
SHIFT_DATES = [""] # 교대일


# 2. 캡스 파일 설정
# 2.1 필수 컬럼
INPUT_FILE_REQUIRED_COLUMNS = (
    "발생일자",
    "발생시각",
    "단말기ID",
    "사용자ID",
    "이름",
    "사원번호",
    "모드",
)
DEDUCTION_COL = [
    "통상시급", '고용보험', '고용보험정산', '국민연금', '건강보험',
    '건강보험정산', '장기요양', '장기요양정산', '환급금이자', '관리비',
    '식대비', '소득세', '지방소득세', '지방소득세정산', '기타공제'
]
USER_ID_COL = "사용자ID"
NATIONALITY_COL = "국적"
HIRE_DATE_COL = "입사일"

# 개인 급여 명세서 하단에 표시할 국적별 안내문이다.
DEFAULT_PERSONAL_SHEET_COMMENT = "이번 한 달도 동안 고생 많으셨습니다. 감사합니다."
PERSONAL_SHEET_COMMENTS = {
    "대한민국": DEFAULT_PERSONAL_SHEET_COMMENT,
    "중국": DEFAULT_PERSONAL_SHEET_COMMENT,
    "필리핀": (
        f"{DEFAULT_PERSONAL_SHEET_COMMENT}\n"
        "Thank you for all your hard work this month."
    ),
    "인도네시아": (
        f"{DEFAULT_PERSONAL_SHEET_COMMENT}\n"
        "Terima kasih atas kerja keras Anda selama sebulan ini. Saya sangat menghargainya."
    ),
}

# 2.2 "등록사업장" 컬럼 추가 설정
TAEIL_CABLE = [
    "마빈","나낭","김위","알존","이영련","우마르","노닐","아왈","리오","젤리빈","홍용표",
    "노베르토","무하마드","렌델","김용범","도니","이라완","아리아","안드린","에르딘","누리스",
    "율","이강호"
]
TAEIL_MATERIAL = ["심상복","최영일","지노","하디","다낭","존 폴","와유디","이반","아디"]

# SEOKDO 대상자에게 지급할 개인 시트 기타수당 설정
SEOKDO = ["알존", "노닐", "도니", "에르딘", "누리스", "아디"]
SEOKDO_OTHER_ALLOWANCE = 100000

# 2.2 필터링 규칙 설정
    # - exclude: 해당 값이면 제거
    # - include: 해당 값일 때만 유지
    # 단일 값/리스트/세트/튜플도 호환으로 허용
DATA_CLEANER_FILTER_ITEMS = {
    "이름": {"exclude": ["", "권석현"]},
    "모드": {"include": ["출근", "퇴근"]}
}


# 3. 출력 데이터프레임 설정
# 3.1 출력 컬럼명
WORK_DATE_COL = "근무일자"
WEEKDAY_COL = "요일"
START_COL = "출근시간"
END_COL = "퇴근시간"
ACTUAL_START_COL = "실출근시간"
ACTUAL_END_COL = "실퇴근시간"
NAME_COL = "이름"
COMPANY_COL = "등록사업장"
INFERRED_SHIFT_COL = "근무조판단"
COMMUTE_VALIDATION_REASON_COL = "출퇴근검증사유"

# 파싱된 출퇴근 기록의 주간·야간조 검증 기준이다.
COMMUTE_VALIDATION_TOLERANCE = "2h"
COMMUTE_SHIFT_SCHEDULES = {
    "주간": {
        START_COL: "8h",
        END_COL: "19h",
    },
    "야간": {
        START_COL: "19h",
        END_COL: "1d 8h",
    },
}

# 3.2 출입 참고 로그 설정
# 누락 출퇴근시간 추천에는 일반 출입 기록만 사용한다.
REFERENCE_LOG_MODES = ("출입", "외출", "복귀")
REFERENCE_LOG_TOLERANCE = "1.5h"
REFERENCE_SHIFT_DETECTION_TOLERANCE = "2h"
REFERENCE_OUTPUT_COLUMNS = {
    START_COL: "출근참고시간",
    END_COL: "퇴근참고시간",
}

REFERENCE_WORK_SCHEDULES = {
    "평일주간": {
        "weekdays": ("월", "화", "수", "목", "금"),
        "shift_day": False,
        START_COL: "8h",
        END_COL: "19h",
    },
    "평일야간": {
        "weekdays": ("월", "화", "수", "목", "금"),
        "shift_day": False,
        START_COL: "19h",
        END_COL: "1d 8h",
    },
    "교대일주간": {
        "weekdays": None,
        "shift_day": True,
        START_COL: "12h",
        END_COL: "1d 8h",
    },
    "토요일주간": {
        "weekdays": ("토",),
        "shift_day": False,
        START_COL: "8h",
        END_COL: "19h",
    },
    "토요일야간": {
        "weekdays": ("토",),
        "shift_day": False,
        START_COL: "19h",
        END_COL: "1d 12h",
    },
}

# 3.3 출근 시간 전처리 규칙
    # 출근 기록과 퇴근 기록을 같은 근무 건으로 묶을 수 있는 최대 시간 간격
    # 출근 시간과 퇴근시간이 24시간 이상 차이나면 같은 근무 건으로 묶지 않고, 출근 기록만 있는 근무 건으로 처리
MAX_WORK_HOURS = 24

# 3.4 출력 데이터 컬럼 순서
COMMUTE_COLUMN_ORDER = [
    USER_ID_COL,
    NAME_COL,
    COMPANY_COL,
    WORK_DATE_COL,
    START_COL,
    END_COL,
    WEEKDAY_COL,
    REFERENCE_OUTPUT_COLUMNS[START_COL],
    REFERENCE_OUTPUT_COLUMNS[END_COL],
    ACTUAL_START_COL,
    ACTUAL_END_COL,
    "휴일",
    "공휴일",
    "교대일"
]


# 4. 출력 데이터프레임 이후 작업
# 4.1 주말 설정
WEEKEND_WEEKDAYS = ["토", "일"]
