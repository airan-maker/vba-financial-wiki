# 4.4 포트폴리오 최적화

## 프로젝트 개요

### 목표

여러 투자 대안 중 최적의 조합을 찾는 포트폴리오 최적화 모델 구축

### 학습 내용

- Solver를 활용한 최적화
- 제약조건 설정 (예산, 최소 투자, 다각화)
- Efficient Frontier
- Monte Carlo Simulation 기초

## 핵심 매크로

### 1. 기본 포트폴리오 최적화

```vba
Sub Optimize_Portfolio()
    ' IRR 최대화하면서 예산, DSCR 제약 만족

    SolverReset

    ' 목표: 포트폴리오 IRR 최대화
    SolverOk SetCell:=Range("Portfolio_IRR"), _
             MaxMinVal:=1, _
             ByChange:=Range("Allocation_Range")

    ' 제약 1: 총 투자 = 예산
    SolverAdd CellRef:=Range("Total_Investment"), _
              Relation:=2, _
              FormulaText:=CStr(Range("Budget").Value)

    ' 제약 2: 각 프로젝트 투자 >= 0
    SolverAdd CellRef:=Range("Allocation_Range"), _
              Relation:=3, _
              FormulaText:="0"

    ' 제약 3: 각 프로젝트 투자 <= 최대
    Dim i As Long
    For i = 1 To Range("Num_Projects").Value
        SolverAdd CellRef:=Range("Allocation_Range").Cells(1, i), _
                  Relation:=1, _
                  FormulaText:=CStr(Range("Max_Alloc").Cells(1, i).Value)
    Next i

    ' 제약 4: 포트폴리오 Min DSCR >= 1.25
    SolverAdd CellRef:=Range("Portfolio_Min_DSCR"), _
              Relation:=3, _
              FormulaText:="1.25"

    SolverOptions MaxTime:=60, Iterations:=500
    SolverSolve UserFinish:=True

    MsgBox "Portfolio Optimization Complete!" & vbCrLf & _
           "Portfolio IRR: " & Format(Range("Portfolio_IRR").Value, "0.00%")
End Sub
```

### 2. Efficient Frontier

```vba
Sub Generate_Efficient_Frontier()
    Dim targetReturns() As Double
    Dim minRisk As Double
    Dim i As Long
    Dim numPoints As Long

    numPoints = 20

    ' 목표 수익률 범위
    Dim minReturn As Double, maxReturn As Double
    minReturn = Range("Min_Project_IRR").Value
    maxReturn = Range("Max_Project_IRR").Value

    ReDim targetReturns(1 To numPoints)
    For i = 1 To numPoints
        targetReturns(i) = minReturn + (maxReturn - minReturn) * (i - 1) / (numPoints - 1)
    Next i

    Application.ScreenUpdating = False

    For i = 1 To numPoints
        SolverReset

        ' 목표: 리스크(분산) 최소화
        SolverOk SetCell:=Range("Portfolio_Variance"), _
                 MaxMinVal:=2, _
                 ByChange:=Range("Weights_Range")

        ' 제약: 합 = 1
        SolverAdd CellRef:=Range("Sum_Weights"), _
                  Relation:=2, FormulaText:="1"

        ' 제약: 모든 가중치 >= 0
        SolverAdd CellRef:=Range("Weights_Range"), _
                  Relation:=3, FormulaText:="0"

        ' 제약: 목표 수익률
        SolverAdd CellRef:=Range("Portfolio_Return"), _
                  Relation:=3, _
                  FormulaText:=CStr(targetReturns(i))

        SolverSolve UserFinish:=True

        ' 결과 저장
        Range("Frontier_Return").Offset(i, 0).Value = Range("Portfolio_Return").Value
        Range("Frontier_Risk").Offset(i, 0).Value = Sqr(Range("Portfolio_Variance").Value)
    Next i

    Application.ScreenUpdating = True
    MsgBox "Efficient Frontier Generated!"
End Sub
```

### 3. Monte Carlo Simulation

```vba
Sub Monte_Carlo_Simulation()
    Dim trial As Long
    Dim numTrials As Long
    Dim results() As Double
    Dim irr As Double

    numTrials = 1000
    ReDim results(1 To numTrials)

    ' 원본 저장
    Dim origValues As Variant
    origValues = Range("Stochastic_Inputs").Value

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Randomize

    For trial = 1 To numTrials
        ' 랜덤 입력값 생성
        ' NOI Growth: 평균 2%, 표준편차 1%
        Range("NOI_Growth").Value = NormalRandom(0.02, 0.01)

        ' Exit Cap: 평균 5%, 표준편차 0.5%
        Range("Exit_Cap").Value = NormalRandom(0.05, 0.005)

        ' Interest Rate: 평균 5%, 표준편차 0.5%
        Range("Interest_Rate").Value = NormalRandom(0.05, 0.005)

        Calculate
        results(trial) = Range("Equity_IRR").Value

        ' 진행률 (100회마다)
        If trial Mod 100 = 0 Then
            Application.StatusBar = "Monte Carlo: " & trial & "/" & numTrials
        End If
    Next trial

    ' 원본 복원
    Range("Stochastic_Inputs").Value = origValues
    Calculate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False

    ' 통계 계산
    Dim avgIRR As Double, stdIRR As Double
    Dim minIRR As Double, maxIRR As Double
    Dim percentile5 As Double, percentile95 As Double

    avgIRR = Application.WorksheetFunction.Average(results)
    stdIRR = Application.WorksheetFunction.StDev(results)
    minIRR = Application.WorksheetFunction.Min(results)
    maxIRR = Application.WorksheetFunction.Max(results)
    percentile5 = Application.WorksheetFunction.Percentile(results, 0.05)
    percentile95 = Application.WorksheetFunction.Percentile(results, 0.95)

    ' 결과 저장
    Range("MC_Avg_IRR").Value = avgIRR
    Range("MC_Std_IRR").Value = stdIRR
    Range("MC_Min_IRR").Value = minIRR
    Range("MC_Max_IRR").Value = maxIRR
    Range("MC_P5_IRR").Value = percentile5
    Range("MC_P95_IRR").Value = percentile95

    ' 히스토그램 데이터
    Dim bin As Long
    For bin = 1 To numTrials
        Range("MC_Results").Offset(bin, 0).Value = results(bin)
    Next bin

    MsgBox "=== Monte Carlo Results ===" & vbCrLf & _
           "Trials: " & numTrials & vbCrLf & vbCrLf & _
           "Mean IRR: " & Format(avgIRR, "0.00%") & vbCrLf & _
           "Std Dev: " & Format(stdIRR, "0.00%") & vbCrLf & vbCrLf & _
           "5th Percentile: " & Format(percentile5, "0.00%") & vbCrLf & _
           "95th Percentile: " & Format(percentile95, "0.00%")
End Sub

Function NormalRandom(mean As Double, stdDev As Double) As Double
    ' Box-Muller Transform
    Dim u1 As Double, u2 As Double
    u1 = Rnd()
    u2 = Rnd()
    NormalRandom = mean + stdDev * Sqr(-2 * Log(u1)) * Cos(2 * 3.14159 * u2)
End Function
```

### 4. 프로젝트 선택 최적화 (Integer)

```vba
Sub Optimize_Project_Selection()
    ' 예산 내에서 NPV 최대화하는 프로젝트 조합 선택

    SolverReset

    ' 목표: 총 NPV 최대화
    SolverOk SetCell:=Range("Total_NPV"), _
             MaxMinVal:=1, _
             ByChange:=Range("Selection_Flags")

    ' 제약 1: 총 투자 <= 예산
    SolverAdd CellRef:=Range("Total_Investment"), _
              Relation:=1, _
              FormulaText:=CStr(Range("Budget").Value)

    ' 제약 2: 선택 = 0 또는 1 (이진)
    SolverAdd CellRef:=Range("Selection_Flags"), _
              Relation:=5  ' Binary

    ' 제약 3: 최소 3개 프로젝트
    SolverAdd CellRef:=Range("Num_Selected"), _
              Relation:=3, _
              FormulaText:="3"

    SolverOptions MaxTime:=120
    SolverSolve UserFinish:=True

    ' 결과
    Dim selected As String
    Dim i As Long
    For i = 1 To Range("Num_Projects").Value
        If Range("Selection_Flags").Cells(1, i).Value = 1 Then
            selected = selected & Range("Project_Names").Cells(1, i).Value & vbCrLf
        End If
    Next i

    MsgBox "=== Optimal Project Selection ===" & vbCrLf & vbCrLf & _
           "Selected Projects:" & vbCrLf & selected & vbCrLf & _
           "Total Investment: " & Format(Range("Total_Investment").Value, "#,##0") & vbCrLf & _
           "Total NPV: " & Format(Range("Total_NPV").Value, "#,##0")
End Sub
```

## 실습 과제

1. 5개 프로젝트 중 예산 500억 내 최적 조합 찾기
2. 1,000회 Monte Carlo로 IRR 분포 확인
3. Efficient Frontier 차트 생성

## Part 4 완료! 🎉

실전 프로젝트를 모두 완료했습니다.

### 전체 과정 요약

| Part | 내용 |
|------|------|
| Part 1 | VBA 기초 문법 |
| Part 2 | Financial Modeling 개념 |
| Part 3 | 핵심 매크로 패턴 |
| Part 4 | 실전 프로젝트 |

## 다음 단계

[Reference: 수식 모음 →](../../reference/formulas)
