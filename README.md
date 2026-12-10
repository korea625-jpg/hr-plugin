# hr-plugin

매월 인사 데이터로 퇴직 위험(HR이 먼저 확인할 순서)을 정리하고, 그 결과를 대시보드로 보여 주는 플러그인입니다. 점수는 퇴사 확률이 아니며, 병가·설문·성별·나이 같은 민감 정보는 쓰지 않습니다.

| 스킬 | 언제 쓰나 |
|---|---|
| `hr-risk` | 매월 초 인사 데이터 엑셀을 넣고 직원·팀의 퇴직 위험을 상/중/하로 정리할 때 → `퇴직위험_결과_YYYYMM.xlsx` |
| `make_dashboard` | 그 결과 엑셀(+같은 달 원본)을 내부용·공유용(가명) 대시보드 HTML로 보고 싶을 때 |

설치(Claude Code):

```
/plugin marketplace add C:\dev\hr-plugin
/plugin install hr-plugin@hr-team
```
