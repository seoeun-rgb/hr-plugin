# 입력 규격

입력은 `.xlsx` 파일 하나, 또는 시트 이름을 파일 이름으로 쓴 `.csv` 파일들이 들어 있는 폴더다 (예: `v_employees_current.csv`). 모든 직원 단위 시트는 `employee_id`로 연결한다.

## 필수 시트

| 시트 | 필수 컬럼 | 용도 |
|---|---|---|
| v_employees_current | employee_id, division_name, org_unit_name, grade_level, employment_type, employment_status, hire_date, annual_leave_granted, annual_leave_used | 모집단, 조직, 직급, 근속, 연차 사용률 |
| v_attendance_monthly | employee_id, pay_month(YYYY-MM), overtime_hours, late_count | 초과근무 증가, 지각 |
| hr_performance_reviews | employee_id, cycle_id, final_rating(S/A/B/C/D), finalized_at | 평가 하락 |

`v_employees_current`에 `as_of` 컬럼이 있으면 기준일로 쓴다. 개인 식별 정보 검사를 위해 `name` 컬럼이 있으면 읽지만 결과에는 쓰지 않는다.

## 선택 시트

없으면 해당 지표를 끄고 `notes`와 데이터점검 시트에 표시한다.

| 시트 | 필요한 컬럼 | 지표 |
|---|---|---|
| 개요 | 항목, 내용 (항목 = "기준일") | 기준일 |
| hr_oncall_shifts | employee_id, week_start | 당직 집중 |
| hr_promotion_reviews | employee_id, result, decided_at | 승진 보류 (result = "보류") |
| hr_training_enrollments | employee_id, completed_at | 교육 참여 없음 |
| hr_compensation_history | employee_id, effective_from, effective_to, base_annual_krw10k, band_min_krw10k, band_max_krw10k | 보상 밴드 하단 |
| hr_surveys, hr_survey_questions, hr_survey_responses, hr_survey_answers | survey_id, closed_at / question_id, dimension, scale / status / value | 설문 점수 낮음 (scale = "likert5" 문항만) |
| hr_leave_requests | employee_id, start_date, requested_at | 날짜 정합성 경고만 |
| 퇴사라벨 | employee_id, left_date, left_type (left 선택) | 백테스트 전용 |

`hr_employees`(인적 사항)와 `hr_personnel_actions`(발령)는 읽지 않는다. 발령 시트에는 기준일 이후 퇴사 기록이 섞여 있을 수 있어 점수에 쓰면 미래 정보가 새기 때문이다.

## 날짜 기준 (미래 정보 차단)

| 시트 | 기준 컬럼 | 규칙 |
|---|---|---|
| v_attendance_monthly | pay_month | 그 달의 말일이 기준일 이전인 달만 |
| hr_performance_reviews | finalized_at | 기준일 이전 확정분만 |
| hr_compensation_history | effective_from | 기준일 이전 시작분만 |
| hr_promotion_reviews | decided_at | 기준일 이전 결정분만 |
| hr_training_enrollments | completed_at | 기준일 이전 이수분만 |
| hr_oncall_shifts | week_start | 기준일 이전 주만 |
| hr_surveys | closed_at | 기준일 이전 마감 설문 중 가장 최근 것 |
