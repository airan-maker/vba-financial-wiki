# 학습 로드맵

## 전체 구조

```
┌─────────────────────────────────────────────────────────────┐
│                    VBA Financial Modeling                    │
├─────────────┬─────────────┬─────────────┬─────────────────────┤
│   Part 1    │   Part 2    │   Part 3    │      Part 4        │
│  VBA 기초   │  FM 개념    │ 매크로 패턴  │   실전 프로젝트      │
├─────────────┼─────────────┼─────────────┼─────────────────────┤
│ Sub/End Sub │ NPV         │ Goal Seek   │ 부동산 투자         │
│ Dim         │ IRR         │ Convergence │ 프로젝트 파이낸스   │
│ Range       │ XIRR/XNPV   │ Debt Sculpt │ LBO                │
│ If/Loop     │ DSCR        │ Sensitivity │ 포트폴리오 최적화   │
│ Debug       │ LLCR/PLCR   │ Solver      │                    │
│             │ Circular    │             │                    │
└─────────────┴─────────────┴─────────────┴─────────────────────┘
```

## 추천 학습 순서

### Phase 1: 기초 (1-2주)

| 순서 | 주제 | 예상 시간 |
|------|------|-----------|
| 1 | [환경 설정](./setup) | 30분 |
| 2 | [매크로란?](./part1-basics/what-is-macro) | 1시간 |
| 3 | [변수와 데이터 타입](./part1-basics/variables) | 1시간 |
| 4 | [Range로 셀 다루기](./part1-basics/range) | 2시간 |
| 5 | [조건문](./part1-basics/if-statement) | 1시간 |
| 6 | [반복문](./part1-basics/loops) | 2시간 |
| 7 | [디버깅](./part1-basics/debugging) | 1시간 |

**체크포인트**: 간단한 매크로를 직접 작성할 수 있다

### Phase 2: 개념 이해 (2-3주)

| 순서 | 주제 | 예상 시간 |
|------|------|-----------|
| 8 | [NPV](./part2-concepts/npv) | 2시간 |
| 9 | [IRR](./part2-concepts/irr) | 2시간 |
| 10 | [XIRR/XNPV](./part2-concepts/xirr-xnpv) | 2시간 |
| 11 | [DSCR](./part2-concepts/dscr) | 2시간 |
| 12 | [LLCR/PLCR](./part2-concepts/llcr-plcr) | 2시간 |
| 13 | [Circular Reference](./part2-concepts/circular-reference) | 3시간 |

**체크포인트**: NPV, IRR, DSCR을 VBA로 계산할 수 있다

### Phase 3: 패턴 습득 (2-3주)

| 순서 | 주제 | 예상 시간 |
|------|------|-----------|
| 14 | [Goal Seek](./part3-patterns/goal-seek) | 2시간 |
| 15 | [Convergence](./part3-patterns/convergence) | 3시간 |
| 16 | [Debt Sculpting](./part3-patterns/debt-sculpting) | 3시간 |
| 17 | [Sensitivity](./part3-patterns/sensitivity) | 2시간 |
| 18 | [Solver](./part3-patterns/solver) | 3시간 |

**체크포인트**: 실무 매크로 패턴을 적용할 수 있다

### Phase 4: 실전 적용 (3-4주)

| 순서 | 주제 | 예상 시간 |
|------|------|-----------|
| 19 | [부동산 투자 모델](./part4-projects/real-estate) | 5시간 |
| 20 | [프로젝트 파이낸스](./part4-projects/project-finance) | 8시간 |
| 21 | [LBO 모델](./part4-projects/lbo) | 6시간 |
| 22 | [포트폴리오 최적화](./part4-projects/portfolio) | 4시간 |

**체크포인트**: 실전 모델을 처음부터 끝까지 구축할 수 있다

## 역량 체크리스트

### Level 1: 초급
- [ ] VBA 편집기를 열 수 있다
- [ ] 간단한 Sub을 작성할 수 있다
- [ ] MsgBox로 값을 확인할 수 있다
- [ ] Range로 셀을 읽고 쓸 수 있다

### Level 2: 중급
- [ ] If/Loop을 자유롭게 사용한다
- [ ] Named Range를 활용한다
- [ ] 에러를 디버깅할 수 있다
- [ ] IRR, NPV를 VBA로 계산한다

### Level 3: 고급
- [ ] Goal Seek, Solver를 자동화한다
- [ ] 순환참조를 해결한다
- [ ] Debt Sculpting을 구현한다
- [ ] Sensitivity Table을 자동 생성한다

### Level 4: 전문가
- [ ] 실전 모델을 처음부터 구축한다
- [ ] 최적화 문제를 해결한다
- [ ] 재사용 가능한 코드 라이브러리를 구축한다
- [ ] 다른 사람의 매크로를 수정하고 개선한다

## 다음 단계

[시작하기 →](./getting-started)
