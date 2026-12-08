# hr-plugin

인사 데이터 엑셀로 향후 90일 퇴직 위험을 분석하고, 그 결과를 HR 담당자가 브라우저에서 바로 보는 대시보드로 만드는 Claude Code 플러그인입니다. 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다.

## 스킬 두 개

| 스킬 | 언제 쓰나 |
|---|---|
| `/hr-plugin:hr-risk` | 매월 초 인사 원본 엑셀을 받아 직원·조직별 퇴직 위험(상/중/하)과 근거, 3줄 요약을 만들 때. 결과에는 이름·사번이 들어가지 않습니다. |
| `/hr-plugin:make-dashboard` | hr-risk 결과 엑셀로 HR 내부용 `dashboard.html`과 팀 집계 공유용 `dashboard_share.html`을 만들 때. 원본 기준일이 결과와 다르면 만들지 않고 멈춥니다. |

## 설치

```
claude plugin marketplace add "<이 폴더 경로>"; claude plugin install hr-plugin@hr-team
```

주의: 인사 원본, 익명ID 대응표, 내부용 대시보드는 HR 밖으로 보내지 않습니다.