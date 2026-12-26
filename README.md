# hr-plugin

매월 초 인사 데이터로 직원과 조직의 퇴직 위험(기준일 이후 90일 이내 자발적 퇴사)을 상/중/하로 나누고, 그 결과를 브라우저 대시보드로 보여주는 Claude Code 플러그인입니다. 점수는 먼저 확인할 순서이며 퇴사 확률이 아닙니다.

## 스킬

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-plugin:hr-risk` | 월초 인사 데이터 엑셀(또는 CSV)을 받아 퇴직 위험을 분석할 때 | 등급표 엑셀, 3줄 요약 보고서 |
| `/hr-plugin:make-dashboard` | hr-risk 결과 엑셀을 화면으로 보거나 공유할 때 | `dashboard.html`(담당자용), `dashboard-share.html`(공유용) |

## 설치

```
claude plugin marketplace add <이 폴더 경로 또는 git 저장소 주소> && claude plugin install hr-plugin@hr-team
```

필요 환경: Python 3, openpyxl
