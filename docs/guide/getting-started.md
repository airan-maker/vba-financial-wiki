# 시작하기

## 이 가이드의 목표

> **남이 짜 놓은 Finance 매크로를 무섭지 않게 읽고, 아주 조금이라도 고칠 수 있는 상태**

Financial Modeling에서 Excel 매크로(VBA)는 필수 도구입니다. 이 가이드는 VBA 초보자도 실무에서 바로 활용할 수 있도록 단계별로 안내합니다.

## 대상 독자

- Excel은 잘 쓰지만 VBA는 처음인 분
- 매크로 코드를 보면 막막한 분
- Finance 모델의 매크로를 수정해야 하는 분
- Project Finance, 부동산 금융 실무자

## 학습 순서

### Phase 1: VBA 기초 (Part 1)

| 순서 | 주제 | 핵심 내용 |
|------|------|-----------|
| 1.1 | [매크로란?](./part1-basics/what-is-macro) | Sub, Module, 실행 방법 |
| 1.2 | [변수와 데이터 타입](./part1-basics/variables) | Dim, Long, Double |
| 1.3 | [Range로 셀 다루기](./part1-basics/range) | 읽기, 쓰기, Named Range |
| 1.4 | [조건문](./part1-basics/if-statement) | If, ElseIf, End If |
| 1.5 | [반복문](./part1-basics/loops) | Do Loop, For Next, Exit |
| 1.6 | [디버깅](./part1-basics/debugging) | MsgBox, Debug.Print |

### Phase 2: Financial Modeling 개념 (Part 2)

| 순서 | 주제 | 난이도 |
|------|------|--------|
| 2.1 | [NPV](./part2-concepts/npv) | ⭐ |
| 2.2 | [IRR](./part2-concepts/irr) | ⭐ |
| 2.3 | [XIRR/XNPV](./part2-concepts/xirr-xnpv) | ⭐⭐ |
| 2.4 | [DSCR](./part2-concepts/dscr) | ⭐⭐ |
| 2.5 | [LLCR/PLCR](./part2-concepts/llcr-plcr) | ⭐⭐⭐ |
| 2.6 | [Circular Reference](./part2-concepts/circular-reference) | ⭐⭐⭐ |

### Phase 3: 핵심 매크로 패턴 (Part 3)

| 순서 | 주제 | 활용 |
|------|------|------|
| 3.1 | [Goal Seek](./part3-patterns/goal-seek) | IRR 맞추기 |
| 3.2 | [Convergence](./part3-patterns/convergence) | 순환참조 해결 |
| 3.3 | [Debt Sculpting](./part3-patterns/debt-sculpting) | 원금 스케줄링 |
| 3.4 | [Sensitivity](./part3-patterns/sensitivity) | 민감도 분석 |
| 3.5 | [Solver](./part3-patterns/solver) | 최적화 |

### Phase 4: 실전 프로젝트 (Part 4)

| 프로젝트 | 적용 기법 |
|----------|-----------|
| [부동산 투자](./part4-projects/real-estate) | IRR, Goal Seek, Sensitivity |
| [프로젝트 파이낸스](./part4-projects/project-finance) | DSCR, Debt Sculpting, Convergence |
| [LBO](./part4-projects/lbo) | Circular 해결, 다중 시나리오 |
| [포트폴리오](./part4-projects/portfolio) | Solver, Monte Carlo |

## 필수 준비물

1. **Excel** (2016 이상 권장)
2. **개발 도구 탭 활성화**
   - 파일 → 옵션 → 리본 사용자 지정 → 개발 도구 체크
3. **샘플 파일** (각 챕터에서 제공)

## 첫 번째 매크로 실행해보기

1. Excel 열기
2. `Alt + F11` → VBA 편집기 열기
3. 삽입 → 모듈
4. 아래 코드 붙여넣기:

```vba
Sub HelloWorld()
    MsgBox "Hello, Financial Modeler!"
End Sub
```

5. `F5` 눌러서 실행

축하합니다! 첫 번째 매크로를 실행했습니다.

## 다음 단계

[1.1 매크로란? →](./part1-basics/what-is-macro)
