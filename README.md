# hr-plugin

매달 인사 데이터 엑셀을 넣으면 **퇴사 위험 순서(상/중/하)** 와 **대시보드**를 만드는 Claude Code 플러그인입니다.

> 점수는 HR이 먼저 볼 순서이며 퇴사 확률이 아닙니다. 「꼭 붙잡을 사람」은 HR이 정합니다.

## 스킬 두 개

| 스킬 | 언제 쓰나 | 결과 |
| --- | --- | --- |
| `/hr-risk` | 인사 데이터 엑셀로 이번 달 퇴사 위험 순서를 뽑을 때 | `퇴직위험_결과_YYYYMM.xlsx`(요약 · 직원별 · 조직별 · 신호 · 채점), `가명표_YYYYMM.xlsx`, 대화창 요약 3줄 |
| `/make_dashboard` | 그 결과 엑셀을 화면으로 볼 때 | `dashboard.html`(HR 내부용), `dashboard_share.html`(팀별 요약만, 공유용) |

## 설치

```
/plugin marketplace add DoyoSaee/hr-plugin
/plugin install hr-plugin@hr-team
```

설치하면 `/hr-plugin:hr-risk`, `/hr-plugin:make_dashboard`로 부릅니다. 스킬 이름 없이 「인사 데이터로 이번 달 퇴사 위험 순서 뽑아 줘」라고만 해도 맞는 스킬을 골라 씁니다. 새 버전은 `/plugin update hr-plugin@hr-team`으로 받습니다.

계산 스크립트는 [uv](https://docs.astral.sh/uv/)로 실행합니다(`openpyxl`을 알아서 받습니다). uv가 없으면 `python3 -m pip install openpyxl` 후 `python3`로 실행합니다.

## 쓰는 법

```
/hr-plugin:hr-risk 인사데이터_2026-04.xlsx 분석해 줘
/hr-plugin:make_dashboard 방금 나온 결과 엑셀로 대시보드 만들어 줘. 원본은 인사데이터_2026-04.xlsx 야
```

## 지키는 것

- 기준일 뒤 기록(퇴사일, 이후 평가 등)은 쓰지 않습니다. 정답표는 점수를 다 낸 뒤 채점에만 씁니다
- 이름 · 사번 · 성별 · 나이 · 병가 · 설문 미응답은 점수에 넣지 않고, 결과에는 가명 번호만 씁니다
- 가명 번호는 달이 바뀌어도 같은 사람에게 같은 번호입니다. `가명표_YYYYMM.xlsx`를 결과 폴더에 그대로 두면 다음 달에 이어 쓰고, HR 메모도 이어집니다(가명표는 HR 컴퓨터에만 두세요)
- 결과 문장은 사실만 씁니다(「연차 사용이 회사 평균보다 많습니다」). 「곧 그만둘 사람」 「면담하세요」는 쓰지 않습니다
- 검수(출고 전 검사)에 하나라도 실패하면 결과 파일을 만들지 않습니다

## 폴더

```
hr-plugin/
├── .claude-plugin/        plugin.json · marketplace.json (hr-team)
├── hr-risk/               SKILL.md · scripts/hr_risk.py · references/rules.md
├── make_dashboard/        SKILL.md · DASHBOARD_PLAN.md · scripts/make_dashboard.py · assets/
├── PLAN.md                hr-risk 기준 문서 (판단 기준과 출처)
├── 결정기록.md             사람이 정한 판단 기준 20개와 이유
├── 고도화기록/             AI가 처음 쓴 초안과 버전별 기록 (무엇을 왜 고쳤는지 비교용)
├── ab-test/               9부 A/B 시험 (A·B판 · 결과 18개 · 채점 · 투표 · 결과표.md)
└── model-test/            10부 모델별 시험 (Opus · Haiku · Haiku 강제판 27번 · 채점 · 결과표.md)
```

판단 기준(무엇을 신호로 볼지, 상/중/하를 어떻게 나눌지)은 AI가 아니라 사람이 정했습니다. 이유까지 [결정기록.md](결정기록.md)에 있습니다.

데이터 엑셀, 실행 결과, Claude 앱용 압축 파일(`hr-risk.zip`, `make_dashboard.zip`)은 저장소에 올리지 않습니다(`.gitignore`). 함께 테스트한 데이터는 수업용 가상 합성 데이터입니다.

라이선스: MIT
