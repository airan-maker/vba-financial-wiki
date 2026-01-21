# 4.2 프로젝트 파이낸스

## 프로젝트 개요

### 목표

프로젝트 파이낸스 모델의 핵심 기능을 VBA로 자동화합니다.

### 학습 내용

- DSCR 기반 Debt Sculpting
- 순환참조 (이자 ↔ 현금흐름) 해결
- Coverage Ratio 계산 (DSCR, LLCR, PLCR)
- Debt Sizing

### 모델 특징

```
[일반 기업금융]                    [프로젝트 파이낸스]
기업 전체 신용                     프로젝트 현금흐름만
상환 보장                         Limited/Non-Recourse
Balance Sheet 대출                Project Cash Flow 대출
```

## 핵심 매크로

### 1. Debt Sculpting (DSCR 기반)

```vba
Sub Project_Debt_Sculpting()
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim balance As Double
    Dim cfads As Double
    Dim interest As Double
    Dim principal As Double
    Dim ds As Double

    periods = Range("Construction_End").Value + Range("Operation_Years").Value
    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    balance = Range("Total_Debt").Value

    ' 건설기간은 이자만 (Interest Only)
    Dim constructionEnd As Long
    constructionEnd = Range("Construction_End").Value

    For period = 1 To periods
        If period <= constructionEnd Then
            ' 건설기간: 이자만 자본화 또는 지급
            interest = balance * interestRate
            principal = 0
            Range("Interest_Row").Offset(0, period).Value = interest
            Range("Principal_Row").Offset(0, period).Value = 0
            Range("Balance_Row").Offset(0, period).Value = balance
        Else
            ' 운영기간: DSCR 기반 Sculpting
            cfads = Range("CFADS_Row").Offset(0, period).Value
            ds = cfads / targetDSCR
            interest = balance * interestRate
            principal = ds - interest

            If principal < 0 Then principal = 0
            If principal > balance Then principal = balance

            Range("Interest_Row").Offset(0, period).Value = interest
            Range("Principal_Row").Offset(0, period).Value = principal

            balance = balance - principal
            Range("Balance_Row").Offset(0, period).Value = balance
        End If
    Next period

    Calculate

    ' DSCR 계산
    Call Calculate_Coverage_Ratios

    MsgBox "Debt Sculpting Complete!" & vbCrLf & _
           "Remaining Balance: " & Format(balance, "#,##0")
End Sub
```

### 2. Coverage Ratio 계산

```vba
Sub Calculate_Coverage_Ratios()
    Dim period As Long
    Dim periods As Long
    Dim constructionEnd As Long
    Dim cfads As Double
    Dim ds As Double
    Dim dscr As Double
    Dim minDSCR As Double
    Dim avgDSCR As Double
    Dim sumDSCR As Double
    Dim countDSCR As Long

    periods = Range("Total_Periods").Value
    constructionEnd = Range("Construction_End").Value
    minDSCR = 999

    For period = constructionEnd + 1 To periods
        cfads = Range("CFADS_Row").Offset(0, period).Value
        ds = Range("DS_Row").Offset(0, period).Value

        If ds > 0 Then
            dscr = cfads / ds
            Range("DSCR_Row").Offset(0, period).Value = dscr

            If dscr < minDSCR Then minDSCR = dscr
            sumDSCR = sumDSCR + dscr
            countDSCR = countDSCR + 1
        End If
    Next period

    If countDSCR > 0 Then
        avgDSCR = sumDSCR / countDSCR
    End If

    Range("Min_DSCR").Value = minDSCR
    Range("Avg_DSCR").Value = avgDSCR

    ' LLCR 계산
    Call Calculate_LLCR
End Sub

Sub Calculate_LLCR()
    Dim period As Long
    Dim j As Long
    Dim periods As Long
    Dim constructionEnd As Long
    Dim discountRate As Double
    Dim npvCFADS As Double
    Dim balance As Double
    Dim dsra As Double
    Dim llcr As Double
    Dim minLLCR As Double

    periods = Range("Debt_End").Value
    constructionEnd = Range("Construction_End").Value
    discountRate = Range("Discount_Rate").Value
    dsra = Range("DSRA").Value
    minLLCR = 999

    For period = constructionEnd + 1 To periods
        balance = Range("Balance_Row").Offset(0, period - 1).Value

        If balance > 0 Then
            npvCFADS = 0
            For j = period To periods
                npvCFADS = npvCFADS + _
                    Range("CFADS_Row").Offset(0, j).Value / _
                    ((1 + discountRate) ^ (j - period + 1))
            Next j

            llcr = (npvCFADS + dsra) / balance
            Range("LLCR_Row").Offset(0, period).Value = llcr

            If llcr < minLLCR Then minLLCR = llcr
        End If
    Next period

    Range("Min_LLCR").Value = minLLCR
End Sub
```

### 3. 순환참조 해결

```vba
Sub Solve_Interest_Circular()
    Dim iteration As Long
    Dim maxGap As Double
    Dim tolerance As Double
    Dim period As Long
    Dim periods As Long

    tolerance = 1  ' 1원 이내
    periods = Range("Total_Periods").Value

    ' 반복 계산 비활성화
    Application.Iteration = False
    Application.Calculation = xlCalculationManual

    For iteration = 1 To 100
        ' 이전 값 저장
        Range("Prev_Interest").Value = Range("Interest_Row").Value

        ' 부채 스케줄 재계산
        Call Project_Debt_Sculpting_NoMsg

        Calculate

        ' Gap 확인
        maxGap = 0
        For period = 1 To periods
            Dim gap As Double
            gap = Abs(Range("Interest_Row").Offset(0, period).Value - _
                      Range("Prev_Interest").Offset(0, period).Value)
            If gap > maxGap Then maxGap = gap
        Next period

        If maxGap < tolerance Then
            Application.Calculation = xlCalculationAutomatic
            MsgBox "Circular Solved!" & vbCrLf & _
                   "Iterations: " & iteration & vbCrLf & _
                   "Max Gap: " & Format(maxGap, "#,##0")
            Exit Sub
        End If
    Next iteration

    Application.Calculation = xlCalculationAutomatic
    MsgBox "Warning: Max iterations reached"
End Sub
```

### 4. Debt Sizing

```vba
Sub Size_Debt_By_DSCR()
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim periods As Long
    Dim constructionEnd As Long
    Dim minCFADS As Double
    Dim period As Long

    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    periods = Range("Debt_End").Value
    constructionEnd = Range("Construction_End").Value

    ' 최소 CFADS 찾기
    minCFADS = 999999999
    For period = constructionEnd + 1 To periods
        If Range("CFADS_Row").Offset(0, period).Value < minCFADS Then
            minCFADS = Range("CFADS_Row").Offset(0, period).Value
        End If
    Next period

    ' 최대 Debt Service = Min CFADS / Target DSCR
    Dim maxDS As Double
    maxDS = minCFADS / targetDSCR

    ' 대출 기간 동안 원리금균등 상환 가정
    Dim debtTerm As Long
    debtTerm = periods - constructionEnd

    ' PMT 역산으로 최대 부채 계산
    Dim maxDebt As Double
    maxDebt = maxDS * (1 - (1 + interestRate) ^ (-debtTerm)) / interestRate

    Range("Max_Debt_DSCR").Value = maxDebt

    MsgBox "Debt Sizing Complete!" & vbCrLf & vbCrLf & _
           "Min CFADS: " & Format(minCFADS, "#,##0") & vbCrLf & _
           "Max Debt Service: " & Format(maxDS, "#,##0") & vbCrLf & _
           "Max Debt (at " & Format(targetDSCR, "0.00x") & " DSCR): " & _
           Format(maxDebt, "#,##0")
End Sub
```

### 5. 전체 모델 실행

```vba
Sub Run_Project_Finance_Model()
    Dim startTime As Double
    startTime = Timer

    Application.ScreenUpdating = False

    ' 1. 초기 부채 스케줄
    Call Project_Debt_Sculpting

    ' 2. 순환참조 해결
    Call Solve_Interest_Circular

    ' 3. Coverage Ratio 계산
    Call Calculate_Coverage_Ratios

    ' 4. IRR 계산
    Calculate

    Application.ScreenUpdating = True

    ' 결과 요약
    MsgBox "=== Project Finance Model ===" & vbCrLf & vbCrLf & _
           "Total Debt: " & Format(Range("Total_Debt").Value, "#,##0") & vbCrLf & _
           "Total Equity: " & Format(Range("Total_Equity").Value, "#,##0") & vbCrLf & vbCrLf & _
           "Project IRR: " & Format(Range("Project_IRR").Value, "0.00%") & vbCrLf & _
           "Equity IRR: " & Format(Range("Equity_IRR").Value, "0.00%") & vbCrLf & vbCrLf & _
           "Min DSCR: " & Format(Range("Min_DSCR").Value, "0.00x") & vbCrLf & _
           "Avg DSCR: " & Format(Range("Avg_DSCR").Value, "0.00x") & vbCrLf & _
           "Min LLCR: " & Format(Range("Min_LLCR").Value, "0.00x") & vbCrLf & vbCrLf & _
           "Time: " & Format(Timer - startTime, "0.00") & " seconds"
End Sub
```

## 실습 과제

1. 건설기간 2년, 운영기간 15년 모델 구축
2. Target DSCR 1.35x로 Debt Sculpting
3. DSCR Covenant 1.25x 위반 기간 표시

## 다음 단계

[4.3 LBO 모델 →](./lbo)
