# 4.3 LBO 모델

## 프로젝트 개요

### LBO란?

**LBO(Leveraged Buyout)**는 높은 레버리지를 활용하여 기업을 인수하는 방식입니다.

### 학습 내용

- Debt Schedule (Senior, Mezzanine)
- Cash Sweep (의무 조기상환)
- 순환참조 해결 (이자 ↔ Cash)
- Returns Analysis (IRR, MoIC)

## 모델 구조

```
[Sources]
├── Senior Debt
├── Mezzanine
└── Equity

[Uses]
├── Purchase Price
├── Fees
└── Cash to B/S

[Operations]
├── Revenue / EBITDA
├── Interest Expense
├── Debt Repayment
└── Cash Flow

[Exit]
├── Exit Multiple
├── Enterprise Value
└── Equity Value
```

## 핵심 매크로

### 1. Debt Schedule

```vba
Sub Build_Debt_Schedule()
    Dim period As Long
    Dim periods As Long
    Dim seniorBalance As Double
    Dim mezzBalance As Double
    Dim seniorRate As Double
    Dim mezzRate As Double
    Dim seniorAmort As Double
    Dim cashSweep As Double
    Dim excessCash As Double

    periods = Range("Holding_Period").Value
    seniorBalance = Range("Senior_Debt").Value
    mezzBalance = Range("Mezz_Debt").Value
    seniorRate = Range("Senior_Rate").Value
    mezzRate = Range("Mezz_Rate").Value

    For period = 1 To periods
        ' Senior Interest
        Range("Senior_Interest").Offset(0, period).Value = _
            seniorBalance * seniorRate

        ' Mezz Interest (PIK or Cash)
        Range("Mezz_Interest").Offset(0, period).Value = _
            mezzBalance * mezzRate

        ' Mandatory Amortization (Senior)
        seniorAmort = Range("Senior_Debt").Value * Range("Amort_Rate").Value
        If seniorAmort > seniorBalance Then seniorAmort = seniorBalance
        Range("Senior_Amort").Offset(0, period).Value = seniorAmort

        ' Cash Sweep
        Calculate
        excessCash = Range("Excess_Cash_Row").Offset(0, period).Value

        If excessCash > 0 And seniorBalance > seniorAmort Then
            cashSweep = Application.WorksheetFunction.Min( _
                excessCash * Range("Sweep_Pct").Value, _
                seniorBalance - seniorAmort)
        Else
            cashSweep = 0
        End If
        Range("Cash_Sweep").Offset(0, period).Value = cashSweep

        ' Update Balances
        seniorBalance = seniorBalance - seniorAmort - cashSweep
        Range("Senior_Balance").Offset(0, period).Value = seniorBalance
        Range("Mezz_Balance").Offset(0, period).Value = mezzBalance
    Next period

    Calculate
End Sub
```

### 2. 순환참조 해결

```vba
Sub Solve_LBO_Circular()
    Dim iteration As Long
    Dim prevCash() As Double
    Dim currCash As Double
    Dim maxGap As Double
    Dim tolerance As Double
    Dim period As Long
    Dim periods As Long

    periods = Range("Holding_Period").Value
    tolerance = 1
    ReDim prevCash(1 To periods)

    Application.Calculation = xlCalculationManual

    ' 초기값
    For period = 1 To periods
        prevCash(period) = 0
    Next period

    For iteration = 1 To 100
        ' Debt Schedule 재계산
        Call Build_Debt_Schedule
        Calculate

        ' Gap 확인
        maxGap = 0
        For period = 1 To periods
            currCash = Range("Cash_Balance").Offset(0, period).Value
            If Abs(currCash - prevCash(period)) > maxGap Then
                maxGap = Abs(currCash - prevCash(period))
            End If
            prevCash(period) = currCash
        Next period

        If maxGap < tolerance Then
            Application.Calculation = xlCalculationAutomatic
            MsgBox "LBO Circular Solved!" & vbCrLf & _
                   "Iterations: " & iteration
            Exit Sub
        End If
    Next iteration

    Application.Calculation = xlCalculationAutomatic
    MsgBox "Warning: Max iterations"
End Sub
```

### 3. Exit 및 Returns 계산

```vba
Sub Calculate_LBO_Returns()
    Dim entryEV As Double
    Dim entryEBITDA As Double
    Dim entryMultiple As Double

    Dim exitEBITDA As Double
    Dim exitMultiple As Double
    Dim exitEV As Double

    Dim netDebtAtExit As Double
    Dim equityAtExit As Double
    Dim equityInvested As Double

    Dim holdingPeriod As Long
    Dim moic As Double
    Dim irr As Double

    ' Entry
    entryEV = Range("Entry_EV").Value
    entryEBITDA = Range("Entry_EBITDA").Value
    entryMultiple = entryEV / entryEBITDA

    ' Exit
    holdingPeriod = Range("Holding_Period").Value
    exitEBITDA = Range("EBITDA_Row").Offset(0, holdingPeriod).Value
    exitMultiple = Range("Exit_Multiple").Value
    exitEV = exitEBITDA * exitMultiple

    ' Net Debt at Exit
    netDebtAtExit = Range("Senior_Balance").Offset(0, holdingPeriod).Value + _
                    Range("Mezz_Balance").Offset(0, holdingPeriod).Value - _
                    Range("Cash_Balance").Offset(0, holdingPeriod).Value

    ' Equity Value at Exit
    equityAtExit = exitEV - netDebtAtExit
    Range("Exit_Equity_Value").Value = equityAtExit

    ' Returns
    equityInvested = Range("Equity_Invested").Value
    moic = equityAtExit / equityInvested

    ' IRR
    Range("Equity_CF").Offset(0, 0).Value = -equityInvested
    For i = 1 To holdingPeriod - 1
        Range("Equity_CF").Offset(0, i).Value = 0  ' 중간 배당 없으면
    Next i
    Range("Equity_CF").Offset(0, holdingPeriod).Value = equityAtExit

    irr = Application.WorksheetFunction.IRR( _
        Range("Equity_CF").Resize(1, holdingPeriod + 1))

    ' 결과 저장
    Range("Entry_Multiple").Value = entryMultiple
    Range("Exit_EV").Value = exitEV
    Range("MoIC").Value = moic
    Range("Equity_IRR").Value = irr

    MsgBox "=== LBO Returns ===" & vbCrLf & vbCrLf & _
           "Entry Multiple: " & Format(entryMultiple, "0.0x") & vbCrLf & _
           "Exit Multiple: " & Format(exitMultiple, "0.0x") & vbCrLf & vbCrLf & _
           "Exit EV: " & Format(exitEV, "#,##0") & vbCrLf & _
           "Exit Equity: " & Format(equityAtExit, "#,##0") & vbCrLf & vbCrLf & _
           "MoIC: " & Format(moic, "0.00x") & vbCrLf & _
           "IRR: " & Format(irr, "0.0%")
End Sub
```

### 4. Returns Sensitivity

```vba
Sub LBO_Returns_Sensitivity()
    Dim exitMults(1 To 5) As Double
    Dim ebitdaGrowths(1 To 5) As Double
    Dim origMult As Double, origGrowth As Double
    Dim i As Long, j As Long

    origMult = Range("Exit_Multiple").Value
    origGrowth = Range("EBITDA_Growth").Value

    exitMults(1) = 6: exitMults(2) = 7: exitMults(3) = 8
    exitMults(4) = 9: exitMults(5) = 10

    ebitdaGrowths(1) = 0: ebitdaGrowths(2) = 0.05: ebitdaGrowths(3) = 0.1
    ebitdaGrowths(4) = 0.15: ebitdaGrowths(5) = 0.2

    Application.ScreenUpdating = False

    For i = 1 To 5
        Range("IRR_Matrix").Offset(0, i).Value = exitMults(i)
        Range("IRR_Matrix").Offset(i, 0).Value = ebitdaGrowths(i)
    Next i

    For i = 1 To 5
        For j = 1 To 5
            Range("Exit_Multiple").Value = exitMults(j)
            Range("EBITDA_Growth").Value = ebitdaGrowths(i)

            Call Solve_LBO_Circular
            Call Calculate_LBO_Returns

            Range("IRR_Matrix").Offset(i, j).Value = Range("Equity_IRR").Value
        Next j
    Next i

    Range("Exit_Multiple").Value = origMult
    Range("EBITDA_Growth").Value = origGrowth
    Call Solve_LBO_Circular

    Application.ScreenUpdating = True
    MsgBox "LBO Sensitivity Complete!"
End Sub
```

### 5. 전체 실행

```vba
Sub Run_LBO_Model()
    Application.ScreenUpdating = False

    Call Build_Debt_Schedule
    Call Solve_LBO_Circular
    Call Calculate_LBO_Returns

    Application.ScreenUpdating = True
End Sub
```

## 실습 과제

1. Entry 8x, Exit 9x 시나리오에서 IRR 계산
2. Cash Sweep 50% vs 75% 비교
3. Senior vs Mezz 비율 최적화

## 다음 단계

[4.4 포트폴리오 최적화 →](./portfolio)
