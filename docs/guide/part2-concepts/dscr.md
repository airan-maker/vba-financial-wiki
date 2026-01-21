# 2.4 DSCR (부채상환비율)

## 개념 이해

### DSCR이란?

**DSCR(Debt Service Coverage Ratio, 부채상환비율)**은 부채 상환 능력을 나타내는 지표입니다.

$$DSCR = \frac{CFADS}{Debt\ Service}$$

- **CFADS**: Cash Flow Available for Debt Service (부채상환가용현금흐름)
- **Debt Service**: 원금 상환 + 이자 지급

### 해석

| DSCR | 의미 |
|------|------|
| DSCR > 1.0 | 부채 상환 여력 있음 |
| DSCR = 1.0 | 정확히 부채 상환만 가능 |
| DSCR < 1.0 | 부채 상환 불가 ⚠️ |

### 실무 기준

| 프로젝트 유형 | 최소 DSCR |
|--------------|-----------|
| 인프라 (안정적) | 1.20x ~ 1.30x |
| 부동산 | 1.25x ~ 1.40x |
| 발전소 | 1.30x ~ 1.50x |
| 고위험 프로젝트 | 1.50x ~ 2.00x |

### 관련 용어

- **Average DSCR**: 전체 기간 평균 DSCR
- **Minimum DSCR**: 전체 기간 중 최솟값 (가장 중요!)
- **Covenant DSCR**: 대출 약정 기준 DSCR

## Excel 수식

### 기간별 DSCR

```excel
=CFADS / (원금상환 + 이자)
```

### 최소 DSCR

```excel
=MIN(DSCR범위)
```

### 평균 DSCR

```excel
=AVERAGE(DSCR범위)
```

### 예시 테이블

| 연도 | CFADS | 원금 | 이자 | Debt Service | DSCR |
|------|-------|------|------|--------------|------|
| 1 | 15,000 | 5,000 | 6,000 | 11,000 | 1.36x |
| 2 | 16,000 | 6,000 | 5,500 | 11,500 | 1.39x |
| 3 | 17,000 | 7,000 | 5,000 | 12,000 | 1.42x |
| 4 | 18,000 | 8,000 | 4,200 | 12,200 | 1.48x |
| 5 | 19,000 | 9,000 | 3,300 | 12,300 | 1.54x |

- Min DSCR: 1.36x (1년차)
- Avg DSCR: 1.44x

## VBA 매크로

### 기본: DSCR 계산

```vba
Sub Calculate_DSCR()
    Dim cfads As Double
    Dim principal As Double
    Dim interest As Double
    Dim dscr As Double

    cfads = Range("CFADS").Value
    principal = Range("Principal_Repayment").Value
    interest = Range("Interest_Payment").Value

    If (principal + interest) = 0 Then
        MsgBox "Debt Service가 0입니다!"
        Exit Sub
    End If

    dscr = cfads / (principal + interest)

    Range("Calculated_DSCR").Value = dscr

    MsgBox "DSCR: " & Format(dscr, "0.00x")
End Sub
```

### 기간별 DSCR 계산

```vba
Sub Calculate_Period_DSCR()
    Dim i As Long
    Dim periods As Long
    Dim cfads As Double
    Dim debtService As Double
    Dim dscr As Double
    Dim minDSCR As Double
    Dim sumDSCR As Double

    periods = Range("Debt_Periods").Value
    minDSCR = 999  ' 초기값을 큰 수로
    sumDSCR = 0

    For i = 1 To periods
        cfads = Range("CFADS_Row").Offset(0, i).Value
        debtService = Range("Debt_Service_Row").Offset(0, i).Value

        If debtService > 0 Then
            dscr = cfads / debtService
            Range("DSCR_Row").Offset(0, i).Value = dscr

            If dscr < minDSCR Then minDSCR = dscr
            sumDSCR = sumDSCR + dscr
        Else
            Range("DSCR_Row").Offset(0, i).Value = "N/A"
        End If
    Next i

    ' 결과
    Range("Min_DSCR").Value = minDSCR
    Range("Avg_DSCR").Value = sumDSCR / periods

    MsgBox "Min DSCR: " & Format(minDSCR, "0.00x") & vbCrLf & _
           "Avg DSCR: " & Format(sumDSCR / periods, "0.00x")
End Sub
```

### DSCR Covenant 체크

```vba
Sub Check_DSCR_Covenant()
    Dim minDSCR As Double
    Dim covenantDSCR As Double
    Dim i As Long
    Dim periods As Long
    Dim violationCount As Long

    covenantDSCR = Range("Covenant_DSCR").Value
    periods = Range("Debt_Periods").Value
    violationCount = 0

    For i = 1 To periods
        If Range("DSCR_Row").Offset(0, i).Value < covenantDSCR Then
            violationCount = violationCount + 1

            ' 위반 기간 하이라이트
            Range("DSCR_Row").Offset(0, i).Interior.Color = RGB(255, 200, 200)

            Debug.Print "Year " & i & ": DSCR Covenant Violation!"
        Else
            Range("DSCR_Row").Offset(0, i).Interior.ColorIndex = xlNone
        End If
    Next i

    If violationCount > 0 Then
        MsgBox "DSCR Covenant 위반: " & violationCount & "개 기간" & vbCrLf & _
               "Covenant 기준: " & Format(covenantDSCR, "0.00x")
    Else
        MsgBox "모든 기간 Covenant 충족!"
    End If
End Sub
```

### DSCR 기반 Debt Sizing

DSCR을 맞추기 위한 최대 부채 규모 산정:

```vba
Sub Size_Debt_By_DSCR()
    Dim targetDSCR As Double
    Dim cfads As Double
    Dim interestRate As Double
    Dim debtTerm As Long
    Dim maxDebtService As Double
    Dim maxDebt As Double
    Dim i As Long
    Dim minCFADS As Double

    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    debtTerm = Range("Debt_Term").Value

    ' 최소 CFADS 찾기
    minCFADS = 999999999
    For i = 1 To debtTerm
        cfads = Range("CFADS_Row").Offset(0, i).Value
        If cfads < minCFADS Then minCFADS = cfads
    Next i

    ' 최대 Debt Service = 최소 CFADS / Target DSCR
    maxDebtService = minCFADS / targetDSCR

    ' 원리금균등상환 가정 시 최대 부채
    ' PMT 공식 역산
    maxDebt = maxDebtService * _
              (1 - (1 + interestRate) ^ (-debtTerm)) / interestRate

    Range("Max_Debt").Value = maxDebt

    MsgBox "Min CFADS: " & Format(minCFADS, "#,##0") & vbCrLf & _
           "Max Debt Service: " & Format(maxDebtService, "#,##0") & vbCrLf & _
           "Max Debt (at " & Format(targetDSCR, "0.00x") & "): " & _
           Format(maxDebt, "#,##0")
End Sub
```

## 실전 예제: DSCR 민감도 분석

```vba
Sub DSCR_Sensitivity()
    Dim originalDebt As Double
    Dim debtRatios(1 To 5) As Double
    Dim i As Long

    originalDebt = Range("Total_Debt").Value

    ' 부채 비율 시나리오
    debtRatios(1) = 0.5
    debtRatios(2) = 0.6
    debtRatios(3) = 0.7
    debtRatios(4) = 0.8
    debtRatios(5) = 0.9

    For i = 1 To 5
        Range("Total_Debt").Value = Range("Project_Cost").Value * debtRatios(i)
        Calculate

        Range("Sensitivity_Output").Offset(i, 0).Value = debtRatios(i)
        Range("Sensitivity_Output").Offset(i, 1).Value = Range("Min_DSCR").Value
        Range("Sensitivity_Output").Offset(i, 2).Value = Range("Equity_IRR").Value

        Debug.Print "Debt Ratio: " & Format(debtRatios(i), "0%") & _
                    " -> Min DSCR: " & Format(Range("Min_DSCR").Value, "0.00x") & _
                    ", IRR: " & Format(Range("Equity_IRR").Value, "0.00%")
    Next i

    ' 원본 복원
    Range("Total_Debt").Value = originalDebt
    Calculate
End Sub
```

## 실습

### 과제 1: DSCR 계산

다음 데이터로 DSCR을 계산하세요:

| 연도 | CFADS | Debt Service |
|------|-------|--------------|
| 1 | 12,000 | 10,000 |
| 2 | 13,000 | 10,000 |
| 3 | 14,000 | 10,000 |

```vba
Sub DSCR_Exercise()
    Dim cfads(1 To 3) As Double
    Dim ds(1 To 3) As Double
    Dim dscr As Double
    Dim minDSCR As Double
    Dim i As Long

    cfads(1) = 12000: cfads(2) = 13000: cfads(3) = 14000
    ds(1) = 10000: ds(2) = 10000: ds(3) = 10000

    minDSCR = 999

    For i = 1 To 3
        dscr = cfads(i) / ds(i)
        Debug.Print "Year " & i & ": " & Format(dscr, "0.00x")

        If dscr < minDSCR Then minDSCR = dscr
    Next i

    MsgBox "Min DSCR: " & Format(minDSCR, "0.00x")
End Sub
```

### 과제 2: Covenant 체크

Min DSCR이 1.25x 이상인지 확인하는 매크로를 작성하세요.

## 핵심 정리

```vba
' DSCR 공식
DSCR = CFADS / Debt Service
Debt Service = 원금 + 이자

' Min DSCR (가장 중요!)
minDSCR = Application.WorksheetFunction.Min(Range("DSCR"))

' Covenant 체크
If minDSCR < covenantDSCR Then "위반!"

' Debt Sizing
Max Debt Service = Min CFADS / Target DSCR
```

## 다음 단계

[2.5 LLCR / PLCR →](./llcr-plcr)
