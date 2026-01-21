# 3.5 Solver 자동화

## 개념 이해

### Solver란?

**Solver**는 Excel의 최적화 도구입니다. 목표 셀을 최대화/최소화/특정값으로 만드는 입력값을 찾습니다.

### Goal Seek vs Solver

| 기능 | Goal Seek | Solver |
|------|-----------|--------|
| 목표 | 특정 값 | 최대/최소/특정값 |
| 변수 | 1개 | 여러 개 |
| 제약조건 | ❌ | ✅ |
| 용도 | 단순 역산 | 최적화 |

### 실무 활용

- IRR 최대화하는 Debt Ratio 찾기
- DSCR ≥ 1.3 유지하면서 부채 최대화
- 여러 제약 조건 하에서 최적 구조

## Solver 설정

### 1. Solver 추가 기능 활성화

1. 파일 → 옵션 → 추가 기능
2. 관리: Excel 추가 기능 → 이동
3. "해 찾기 추가 기능" 체크 → 확인

### 2. VBA에서 참조 추가

VBA 편집기에서:
1. 도구 → 참조
2. "Solver" 체크

## VBA 매크로

### 기본: Solver 사용

```vba
Sub Basic_Solver()
    ' Solver 초기화
    SolverReset

    ' 목표: IRR 최대화
    SolverOk SetCell:=Range("Output_IRR"), _
             MaxMinVal:=1, _
             ByChange:=Range("Debt_Ratio")

    ' 실행
    SolverSolve UserFinish:=True

    MsgBox "최적 Debt Ratio: " & Format(Range("Debt_Ratio").Value, "0.0%") & vbCrLf & _
           "IRR: " & Format(Range("Output_IRR").Value, "0.00%")
End Sub
```

### 제약조건 추가

```vba
Sub Solver_With_Constraints()
    SolverReset

    ' 목표: IRR 최대화
    SolverOk SetCell:=Range("Output_IRR"), _
             MaxMinVal:=1, _
             ByChange:=Range("Debt_Ratio")

    ' 제약조건 1: DSCR >= 1.3
    SolverAdd CellRef:=Range("Min_DSCR"), _
              Relation:=3, _
              FormulaText:="1.3"

    ' 제약조건 2: Debt Ratio <= 80%
    SolverAdd CellRef:=Range("Debt_Ratio"), _
              Relation:=1, _
              FormulaText:="0.8"

    ' 제약조건 3: Debt Ratio >= 50%
    SolverAdd CellRef:=Range("Debt_Ratio"), _
              Relation:=3, _
              FormulaText:="0.5"

    ' 실행
    Dim result As Long
    result = SolverSolve(UserFinish:=True)

    If result = 0 Then
        MsgBox "최적화 성공!" & vbCrLf & _
               "Debt Ratio: " & Format(Range("Debt_Ratio").Value, "0.0%") & vbCrLf & _
               "IRR: " & Format(Range("Output_IRR").Value, "0.00%") & vbCrLf & _
               "Min DSCR: " & Format(Range("Min_DSCR").Value, "0.00x")
    Else
        MsgBox "최적화 실패 (Result: " & result & ")"
    End If
End Sub
```

### Relation 값 설명

| Relation | 의미 | 예시 |
|----------|------|------|
| 1 | <= | DSCR <= 2.0 |
| 2 | = | NPV = 0 |
| 3 | >= | DSCR >= 1.3 |
| 4 | 정수 | 기간 = 정수 |
| 5 | 이진 | 투자여부 = 0 or 1 |

### 여러 변수 최적화

```vba
Sub Multi_Variable_Solver()
    SolverReset

    ' 목표: NPV 최대화
    SolverOk SetCell:=Range("Output_NPV"), _
             MaxMinVal:=1, _
             ByChange:=Range("Debt_Ratio,Interest_Rate,Holding_Period")

    ' 제약조건
    SolverAdd CellRef:=Range("Min_DSCR"), Relation:=3, FormulaText:="1.25"
    SolverAdd CellRef:=Range("Debt_Ratio"), Relation:=1, FormulaText:="0.85"
    SolverAdd CellRef:=Range("Debt_Ratio"), Relation:=3, FormulaText:="0.6"
    SolverAdd CellRef:=Range("Holding_Period"), Relation:=3, FormulaText:="3"
    SolverAdd CellRef:=Range("Holding_Period"), Relation:=1, FormulaText:="10"
    SolverAdd CellRef:=Range("Holding_Period"), Relation:=4, FormulaText:=""  ' 정수

    ' Solver 옵션
    SolverOptions MaxTime:=60, Iterations:=1000, Precision:=0.0001

    ' 실행
    Dim result As Long
    result = SolverSolve(UserFinish:=True)

    ' 결과
    If result = 0 Then
        MsgBox "Multi-Variable Optimization Complete!" & vbCrLf & _
               "Debt Ratio: " & Format(Range("Debt_Ratio").Value, "0.0%") & vbCrLf & _
               "Holding Period: " & Range("Holding_Period").Value & " years" & vbCrLf & _
               "NPV: " & Format(Range("Output_NPV").Value, "#,##0")
    End If
End Sub
```

### 특정 값 찾기 (IRR = Target)

```vba
Sub Solver_Target_Value()
    Dim targetIRR As Double
    targetIRR = Range("Target_IRR").Value

    SolverReset

    ' 목표: IRR = Target (MaxMinVal:=3)
    SolverOk SetCell:=Range("Output_IRR"), _
             MaxMinVal:=3, _
             ValueOf:=targetIRR, _
             ByChange:=Range("Purchase_Price")

    SolverSolve UserFinish:=True

    MsgBox "Target IRR 달성 가격: " & Format(Range("Purchase_Price").Value, "#,##0")
End Sub
```

## 실전 예제: 자본구조 최적화

```vba
Sub Optimize_Capital_Structure()
    Dim startTime As Double
    startTime = Timer

    ' 원본 저장
    Dim origDebt As Double, origEquity As Double
    origDebt = Range("Debt_Amount").Value
    origEquity = Range("Equity_Amount").Value

    SolverReset

    ' 목표: Equity IRR 최대화
    SolverOk SetCell:=Range("Equity_IRR"), _
             MaxMinVal:=1, _
             ByChange:=Range("Debt_Amount")

    ' 제약조건
    ' 1. Min DSCR >= 1.30
    SolverAdd CellRef:=Range("Min_DSCR"), Relation:=3, FormulaText:="1.3"

    ' 2. Min LLCR >= 1.10
    SolverAdd CellRef:=Range("Min_LLCR"), Relation:=3, FormulaText:="1.1"

    ' 3. Debt/Equity <= 80/20
    SolverAdd CellRef:=Range("Debt_Ratio"), Relation:=1, FormulaText:="0.8"

    ' 4. 최소 Equity 30%
    SolverAdd CellRef:=Range("Equity_Ratio"), Relation:=3, FormulaText:="0.2"

    ' 5. Debt >= 0
    SolverAdd CellRef:=Range("Debt_Amount"), Relation:=3, FormulaText:="0"

    ' Solver 옵션
    SolverOptions MaxTime:=120, Iterations:=500, Precision:=0.000001

    ' 실행
    Dim result As Long
    result = SolverSolve(UserFinish:=True)

    Calculate

    ' 결과 분석
    Dim resultMsg As String

    Select Case result
        Case 0
            resultMsg = "최적해 찾음"
        Case 1
            resultMsg = "수렴 (조건부 최적)"
        Case 2
            resultMsg = "수렴 불가"
        Case 3
            resultMsg = "반복 한도 초과"
        Case 4
            resultMsg = "해 없음 (제약조건 불가)"
        Case 5
            resultMsg = "해 없음 (발산)"
        Case Else
            resultMsg = "알 수 없는 결과"
    End Select

    MsgBox "=== Capital Structure Optimization ===" & vbCrLf & vbCrLf & _
           "Result: " & resultMsg & vbCrLf & vbCrLf & _
           "Optimal Debt: " & Format(Range("Debt_Amount").Value, "#,##0") & vbCrLf & _
           "Debt Ratio: " & Format(Range("Debt_Ratio").Value, "0.0%") & vbCrLf & vbCrLf & _
           "Equity IRR: " & Format(Range("Equity_IRR").Value, "0.00%") & vbCrLf & _
           "Min DSCR: " & Format(Range("Min_DSCR").Value, "0.00x") & vbCrLf & _
           "Min LLCR: " & Format(Range("Min_LLCR").Value, "0.00x") & vbCrLf & vbCrLf & _
           "Time: " & Format(Timer - startTime, "0.0") & " seconds"

    ' 원하면 원본 복원
    ' Range("Debt_Amount").Value = origDebt
End Sub
```

### Solver 결과 저장/비교

```vba
Sub Solver_Scenarios()
    Dim targets() As Double
    Dim results() As Double
    Dim i As Long

    ' 다양한 Target DSCR로 최적화
    targets = Array(1.2, 1.3, 1.4, 1.5)

    ReDim results(0 To UBound(targets), 1 To 4)

    For i = 0 To UBound(targets)
        SolverReset

        SolverOk SetCell:=Range("Equity_IRR"), _
                 MaxMinVal:=1, _
                 ByChange:=Range("Debt_Ratio")

        SolverAdd CellRef:=Range("Min_DSCR"), _
                  Relation:=3, _
                  FormulaText:=CStr(targets(i))

        SolverAdd CellRef:=Range("Debt_Ratio"), Relation:=1, FormulaText:="0.85"
        SolverAdd CellRef:=Range("Debt_Ratio"), Relation:=3, FormulaText:="0.5"

        SolverSolve UserFinish:=True

        ' 결과 저장
        results(i, 1) = targets(i)
        results(i, 2) = Range("Debt_Ratio").Value
        results(i, 3) = Range("Equity_IRR").Value
        results(i, 4) = Range("Min_DSCR").Value

        ' 테이블에 출력
        Range("Solver_Results").Offset(i + 1, 0).Value = targets(i)
        Range("Solver_Results").Offset(i + 1, 1).Value = Range("Debt_Ratio").Value
        Range("Solver_Results").Offset(i + 1, 2).Value = Range("Equity_IRR").Value
        Range("Solver_Results").Offset(i + 1, 3).Value = Range("Min_DSCR").Value
    Next i

    MsgBox "Solver Scenario Analysis Complete!"
End Sub
```

## 핵심 정리

```vba
' Solver 기본 구조
SolverReset
SolverOk SetCell:=목표셀, MaxMinVal:=1/2/3, ByChange:=변경셀
SolverAdd CellRef:=제약셀, Relation:=1/2/3, FormulaText:=값
SolverSolve UserFinish:=True

' MaxMinVal
' 1 = 최대화, 2 = 최소화, 3 = 특정값

' Relation
' 1 = <=, 2 = =, 3 = >=, 4 = 정수, 5 = 이진

' 결과 코드
' 0 = 성공, 4 = 해 없음
```

## Part 3 완료! 🎉

핵심 매크로 패턴을 모두 배웠습니다.

## 다음 단계

[Part 4: 실전 프로젝트 →](../part4-projects/real-estate)
