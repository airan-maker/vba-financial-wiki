# 2.5 LLCR / PLCR

## 개념 이해

### LLCR이란?

**LLCR(Loan Life Coverage Ratio)**은 대출 잔여 기간 동안의 상환 능력을 나타냅니다.

$$LLCR = \frac{NPV(CFADS) + DSRA}{Outstanding\ Debt}$$

- **NPV(CFADS)**: 남은 기간 CFADS의 현재가치
- **DSRA**: Debt Service Reserve Account (적립금)
- **Outstanding Debt**: 미상환 원금 잔액

### PLCR이란?

**PLCR(Project Life Coverage Ratio)**은 프로젝트 전체 기간의 상환 능력을 나타냅니다.

$$PLCR = \frac{NPV(CFADS,\ 프로젝트\ 전체) + DSRA}{Outstanding\ Debt}$$

### DSCR vs LLCR vs PLCR

| 지표 | 관점 | 기간 |
|------|------|------|
| **DSCR** | 단기 (1년) | 해당 연도 |
| **LLCR** | 중기 | 대출 잔여기간 |
| **PLCR** | 장기 | 프로젝트 전체 |

### 실무 기준

| 프로젝트 유형 | LLCR 기준 | PLCR 기준 |
|--------------|-----------|-----------|
| 인프라 | 1.10x ~ 1.20x | 1.20x ~ 1.30x |
| 발전소 | 1.15x ~ 1.25x | 1.25x ~ 1.40x |
| 부동산 | 1.20x ~ 1.30x | 1.30x ~ 1.50x |

### 왜 LLCR/PLCR이 중요한가?

- DSCR은 **단년도**만 봄 → 전체 그림 놓칠 수 있음
- LLCR은 **대출 상환 전체**를 봄 → 대출 안정성 평가
- PLCR은 **프로젝트 전체**를 봄 → 종합적 평가

## Excel 수식

### LLCR

```excel
=(NPV(할인율, 남은기간CFADS) + DSRA) / 미상환원금
```

### PLCR

```excel
=(NPV(할인율, 전체CFADS) + DSRA) / 미상환원금
```

### 예시

| 연도 | CFADS | 원금상환 | 미상환잔액 |
|------|-------|----------|------------|
| 1 | 15,000 | 8,000 | 72,000 |
| 2 | 16,000 | 8,000 | 64,000 |
| 3 | 17,000 | 8,000 | 56,000 |
| 4 | 18,000 | 8,000 | 48,000 |
| 5 | 19,000 | 8,000 | 40,000 |

할인율 8%, DSRA = 10,000

1년차 시점 LLCR:
```
NPV(8%, 15000, 16000, 17000, 18000, 19000) = 67,542
LLCR = (67,542 + 10,000) / 80,000 = 0.97x
```

## VBA 매크로

### 기본: LLCR 계산

```vba
Sub Calculate_LLCR()
    Dim npvCFADS As Double
    Dim dsra As Double
    Dim outstandingDebt As Double
    Dim discountRate As Double
    Dim llcr As Double

    discountRate = Range("Discount_Rate").Value
    dsra = Range("DSRA").Value
    outstandingDebt = Range("Outstanding_Debt").Value

    ' 남은 기간 CFADS의 NPV
    npvCFADS = Application.WorksheetFunction.NPV( _
        discountRate, _
        Range("Remaining_CFADS"))

    If outstandingDebt = 0 Then
        MsgBox "Outstanding Debt가 0입니다!"
        Exit Sub
    End If

    llcr = (npvCFADS + dsra) / outstandingDebt

    Range("Calculated_LLCR").Value = llcr

    MsgBox "LLCR: " & Format(llcr, "0.00x")
End Sub
```

### 기간별 LLCR 계산

```vba
Sub Calculate_Period_LLCR()
    Dim i As Long, j As Long
    Dim periods As Long
    Dim debtPeriods As Long
    Dim npvCFADS As Double
    Dim dsra As Double
    Dim outstandingDebt As Double
    Dim discountRate As Double
    Dim llcr As Double
    Dim minLLCR As Double

    periods = Range("Total_Periods").Value
    debtPeriods = Range("Debt_Periods").Value
    discountRate = Range("Discount_Rate").Value
    dsra = Range("DSRA").Value
    minLLCR = 999

    For i = 1 To debtPeriods
        ' 미상환 원금
        outstandingDebt = Range("Debt_Balance_Row").Offset(0, i).Value

        If outstandingDebt > 0 Then
            ' 남은 기간 CFADS의 NPV
            npvCFADS = 0
            For j = i To debtPeriods
                npvCFADS = npvCFADS + _
                    Range("CFADS_Row").Offset(0, j).Value / _
                    ((1 + discountRate) ^ (j - i + 1))
            Next j

            llcr = (npvCFADS + dsra) / outstandingDebt
            Range("LLCR_Row").Offset(0, i).Value = llcr

            If llcr < minLLCR Then minLLCR = llcr
        Else
            Range("LLCR_Row").Offset(0, i).Value = "N/A"
        End If
    Next i

    Range("Min_LLCR").Value = minLLCR

    MsgBox "Min LLCR: " & Format(minLLCR, "0.00x")
End Sub
```

### PLCR 계산

```vba
Sub Calculate_PLCR()
    Dim i As Long, j As Long
    Dim projectPeriods As Long
    Dim debtPeriods As Long
    Dim npvCFADS As Double
    Dim dsra As Double
    Dim outstandingDebt As Double
    Dim discountRate As Double
    Dim plcr As Double
    Dim minPLCR As Double

    projectPeriods = Range("Project_Periods").Value
    debtPeriods = Range("Debt_Periods").Value
    discountRate = Range("Discount_Rate").Value
    dsra = Range("DSRA").Value
    minPLCR = 999

    For i = 1 To debtPeriods
        outstandingDebt = Range("Debt_Balance_Row").Offset(0, i).Value

        If outstandingDebt > 0 Then
            ' 프로젝트 전체 기간 CFADS의 NPV
            npvCFADS = 0
            For j = i To projectPeriods
                npvCFADS = npvCFADS + _
                    Range("CFADS_Row").Offset(0, j).Value / _
                    ((1 + discountRate) ^ (j - i + 1))
            Next j

            plcr = (npvCFADS + dsra) / outstandingDebt
            Range("PLCR_Row").Offset(0, i).Value = plcr

            If plcr < minPLCR Then minPLCR = plcr
        Else
            Range("PLCR_Row").Offset(0, i).Value = "N/A"
        End If
    Next i

    Range("Min_PLCR").Value = minPLCR

    MsgBox "Min PLCR: " & Format(minPLCR, "0.00x")
End Sub
```

### Coverage Ratio 종합 대시보드

```vba
Sub Coverage_Dashboard()
    Dim minDSCR As Double
    Dim avgDSCR As Double
    Dim minLLCR As Double
    Dim minPLCR As Double

    ' 각 지표 계산
    Calculate_Period_DSCR  ' 별도 Sub
    Calculate_Period_LLCR
    Calculate_PLCR

    ' 결과 읽기
    minDSCR = Range("Min_DSCR").Value
    avgDSCR = Range("Avg_DSCR").Value
    minLLCR = Range("Min_LLCR").Value
    minPLCR = Range("Min_PLCR").Value

    ' Covenant 체크
    Dim covenantDSCR As Double
    Dim covenantLLCR As Double
    Dim covenantPLCR As Double

    covenantDSCR = Range("Covenant_DSCR").Value
    covenantLLCR = Range("Covenant_LLCR").Value
    covenantPLCR = Range("Covenant_PLCR").Value

    Dim result As String
    result = "=== Coverage Ratio Summary ===" & vbCrLf & vbCrLf

    result = result & "DSCR (Min): " & Format(minDSCR, "0.00x")
    If minDSCR >= covenantDSCR Then
        result = result & " ✓" & vbCrLf
    Else
        result = result & " ✗ (Covenant: " & Format(covenantDSCR, "0.00x") & ")" & vbCrLf
    End If

    result = result & "LLCR (Min): " & Format(minLLCR, "0.00x")
    If minLLCR >= covenantLLCR Then
        result = result & " ✓" & vbCrLf
    Else
        result = result & " ✗ (Covenant: " & Format(covenantLLCR, "0.00x") & ")" & vbCrLf
    End If

    result = result & "PLCR (Min): " & Format(minPLCR, "0.00x")
    If minPLCR >= covenantPLCR Then
        result = result & " ✓"
    Else
        result = result & " ✗ (Covenant: " & Format(covenantPLCR, "0.00x") & ")"
    End If

    MsgBox result
End Sub
```

## 실습

### 과제 1: LLCR 직접 계산

다음 데이터로 1년차 시점 LLCR을 계산하세요:

| 연도 | CFADS |
|------|-------|
| 1 | 10,000 |
| 2 | 11,000 |
| 3 | 12,000 |

- 할인율: 10%
- DSRA: 5,000
- Outstanding Debt: 50,000

```vba
Sub LLCR_Exercise()
    Dim npv As Double
    Dim llcr As Double

    ' NPV 계산
    npv = 10000 / 1.1 + 11000 / (1.1 ^ 2) + 12000 / (1.1 ^ 3)
    ' = 9091 + 9091 + 9016 = 27,198

    llcr = (npv + 5000) / 50000
    ' = 32,198 / 50,000 = 0.64x

    MsgBox "NPV(CFADS): " & Format(npv, "#,##0") & vbCrLf & _
           "LLCR: " & Format(llcr, "0.00x")
End Sub
```

### 과제 2: DSCR vs LLCR 비교

같은 프로젝트에서 DSCR은 1.5x로 양호하지만 LLCR이 1.0x 미만인 경우를 만들어보세요. (힌트: 후반부 CFADS가 급감하는 경우)

## 핵심 정리

```vba
' LLCR 공식
LLCR = (NPV(남은기간 CFADS) + DSRA) / Outstanding Debt

' PLCR 공식
PLCR = (NPV(전체기간 CFADS) + DSRA) / Outstanding Debt

' 3가지 Coverage Ratio
' DSCR: 단년도 (매년 확인)
' LLCR: 대출기간 전체 (대출 안정성)
' PLCR: 프로젝트 전체 (종합 평가)

' 일반적으로
DSCR < LLCR < PLCR  (프로젝트 기간 > 대출 기간인 경우)
```

## 다음 단계

[2.6 Circular Reference →](./circular-reference)
