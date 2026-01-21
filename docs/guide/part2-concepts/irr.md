# 2.2 IRR (내부수익률)

## 개념 이해

### IRR이란?

**IRR(Internal Rate of Return, 내부수익률)**은 NPV를 0으로 만드는 할인율입니다.

$$0 = -C_0 + \sum_{t=1}^{n} \frac{C_t}{(1+IRR)^t}$$

쉽게 말해: **이 투자의 실제 수익률**

### NPV vs IRR

| 지표 | NPV | IRR |
|------|-----|-----|
| 결과 | 금액 (원) | 비율 (%) |
| 해석 | 얼마나 이득인가 | 몇 %로 수익 나는가 |
| 비교 | 금액 직접 비교 | 요구수익률과 비교 |

### 의사결정 기준

| 조건 | 의미 | 결정 |
|------|------|------|
| IRR > 요구수익률 | 목표 초과 달성 | ✅ 투자 |
| IRR = 요구수익률 | 목표 달성 | ⚖️ 무차별 |
| IRR < 요구수익률 | 목표 미달 | ❌ 기각 |

### 실무에서의 IRR

- **Equity IRR**: 자기자본 기준 수익률
- **Project IRR**: 프로젝트 전체 수익률
- **Leveraged IRR**: 레버리지 효과 포함

## Excel 수식

### 기본 수식

```excel
=IRR(현금흐름범위, [추정값])
```

### 예시

| 기간 | 현금흐름 |
|------|----------|
| 0 | -100,000,000 |
| 1 | 30,000,000 |
| 2 | 35,000,000 |
| 3 | 40,000,000 |
| 4 | 50,000,000 |

```excel
=IRR(A1:A5)
= 15.24%
```

::: tip
`IRR` 함수는 0기부터 포함된 범위를 사용합니다.
NPV와 다르게 별도 처리 불필요!
:::

### 추정값 사용

```excel
=IRR(A1:A5, 0.1)    ' 10%를 초기 추정값으로
```

- 복잡한 현금흐름에서 여러 IRR이 존재할 수 있음
- 추정값으로 원하는 IRR 근처에서 탐색

## VBA 매크로

### 기본: IRR 계산

```vba
Sub Calculate_IRR()
    Dim irr As Double

    irr = Application.WorksheetFunction.IRR( _
        Range("Cash_Flows"))

    Range("Calculated_IRR").Value = irr

    MsgBox "IRR: " & Format(irr, "0.00%")
End Sub
```

### Target IRR 달성 여부 체크

```vba
Sub Check_IRR_Target()
    Dim calcIRR As Double
    Dim targetIRR As Double

    Calculate  ' 수식 재계산

    calcIRR = Range("Calculated_IRR").Value
    targetIRR = Range("Target_IRR").Value

    If calcIRR >= targetIRR Then
        Range("IRR_Status").Value = "PASS"
        MsgBox "Target 달성!" & vbCrLf & _
               "IRR: " & Format(calcIRR, "0.00%") & vbCrLf & _
               "Target: " & Format(targetIRR, "0.00%")
    Else
        Range("IRR_Status").Value = "FAIL"
        MsgBox "Target 미달" & vbCrLf & _
               "IRR: " & Format(calcIRR, "0.00%") & vbCrLf & _
               "Target: " & Format(targetIRR, "0.00%") & vbCrLf & _
               "Gap: " & Format(targetIRR - calcIRR, "0.00%")
    End If
End Sub
```

### IRR 맞추는 가격 찾기 (Binary Search)

```vba
Sub Find_Price_For_Target_IRR()
    Dim targetIRR As Double
    Dim calcIRR As Double
    Dim priceLow As Double, priceHigh As Double
    Dim priceMid As Double
    Dim i As Long

    targetIRR = Range("Target_IRR").Value
    priceLow = 50000000    ' 최소 가격
    priceHigh = 150000000  ' 최대 가격

    For i = 1 To 50  ' 최대 50회 반복
        priceMid = (priceLow + priceHigh) / 2

        Range("Purchase_Price").Value = priceMid
        Calculate
        calcIRR = Range("Calculated_IRR").Value

        ' 수렴 확인
        If Abs(calcIRR - targetIRR) < 0.0001 Then
            MsgBox "Found!" & vbCrLf & _
                   "Price: " & Format(priceMid, "#,##0") & vbCrLf & _
                   "IRR: " & Format(calcIRR, "0.00%")
            Exit For
        End If

        ' 범위 조정
        If calcIRR > targetIRR Then
            priceLow = priceMid   ' 가격 올려야 IRR 낮아짐
        Else
            priceHigh = priceMid  ' 가격 내려야 IRR 높아짐
        End If
    Next i
End Sub
```

### Goal Seek로 IRR 맞추기

```vba
Sub GoalSeek_IRR()
    Dim targetIRR As Double

    targetIRR = Range("Target_IRR").Value

    ' Goal Seek 실행
    Range("Calculated_IRR").GoalSeek _
        Goal:=targetIRR, _
        ChangingCell:=Range("Purchase_Price")

    MsgBox "완료!" & vbCrLf & _
           "Price: " & Format(Range("Purchase_Price").Value, "#,##0") & vbCrLf & _
           "IRR: " & Format(Range("Calculated_IRR").Value, "0.00%")
End Sub
```

## 실전 예제: IRR 수렴 루프

```vba
Sub Converge_To_Target_IRR()
    Dim targetIRR As Double
    Dim calcIRR As Double
    Dim gap As Double
    Dim price As Double
    Dim increment As Double
    Dim i As Long

    targetIRR = Range("Target_IRR").Value
    price = Range("Purchase_Price").Value

    For i = 1 To 200
        Range("Purchase_Price").Value = price
        Calculate
        calcIRR = Range("Calculated_IRR").Value

        gap = calcIRR - targetIRR

        ' 수렴 확인
        If Abs(gap) < 0.0001 Then
            MsgBox "Converged in " & i & " iterations!" & vbCrLf & _
                   "Price: " & Format(price, "#,##0") & vbCrLf & _
                   "IRR: " & Format(calcIRR, "0.00%")
            Exit For
        End If

        ' 증분 결정 (Gap 크기에 따라)
        If Abs(gap) > 0.02 Then
            increment = 1000000
        ElseIf Abs(gap) > 0.005 Then
            increment = 100000
        Else
            increment = 10000
        End If

        ' 가격 조정
        If gap > 0 Then
            price = price + increment  ' IRR 높으면 가격 올림
        Else
            price = price - increment  ' IRR 낮으면 가격 내림
        End If
    Next i

    If i > 200 Then
        MsgBox "Warning: Max iterations reached!"
    End If
End Sub
```

### IRR Sensitivity Table

```vba
Sub IRR_Sensitivity_Table()
    Dim prices(1 To 5) As Double
    Dim exitCaps(1 To 5) As Double
    Dim i As Long, j As Long
    Dim originalPrice As Double, originalCap As Double

    ' 원본 저장
    originalPrice = Range("Purchase_Price").Value
    originalCap = Range("Exit_Cap_Rate").Value

    ' 시나리오 설정
    prices(1) = 70000000: prices(2) = 80000000: prices(3) = 90000000
    prices(4) = 100000000: prices(5) = 110000000

    exitCaps(1) = 0.04: exitCaps(2) = 0.045: exitCaps(3) = 0.05
    exitCaps(4) = 0.055: exitCaps(5) = 0.06

    ' 2차원 민감도
    For i = 1 To 5
        For j = 1 To 5
            Range("Purchase_Price").Value = prices(i)
            Range("Exit_Cap_Rate").Value = exitCaps(j)
            Calculate

            Range("IRR_Matrix").Offset(i, j).Value = _
                Range("Calculated_IRR").Value
        Next j
    Next i

    ' 원본 복원
    Range("Purchase_Price").Value = originalPrice
    Range("Exit_Cap_Rate").Value = originalCap
    Calculate

    MsgBox "Sensitivity Table 완료!"
End Sub
```

## 실습

### 과제 1: IRR 계산기

```vba
Sub IRR_Calculator()
    ' 현금흐름: -80M, 20M, 25M, 30M, 35M
    Dim cfs(0 To 4) As Double
    Dim irr As Double

    cfs(0) = -80000000
    cfs(1) = 20000000
    cfs(2) = 25000000
    cfs(3) = 30000000
    cfs(4) = 35000000

    ' Range에 써서 IRR 계산
    Dim i As Long
    For i = 0 To 4
        Cells(1, i + 1).Value = cfs(i)
    Next i

    irr = Application.WorksheetFunction.IRR(Range("A1:E1"))

    MsgBox "IRR: " & Format(irr, "0.00%")
End Sub
```

### 과제 2: Target IRR 달성 가격

Target IRR 12%를 달성하는 Purchase Price를 찾는 매크로를 작성하세요.

## 핵심 정리

```vba
' IRR 계산
irr = Application.WorksheetFunction.IRR(Range("CFs"))

' Target 체크
If calcIRR >= targetIRR Then "PASS" Else "FAIL"

' Goal Seek
Range("IRR_Cell").GoalSeek Goal:=targetIRR, _
    ChangingCell:=Range("Price_Cell")

' 수동 수렴
Do While Abs(gap) > 0.0001
    ' 가격 조정
    ' Calculate
Loop
```

## 다음 단계

[2.3 XIRR / XNPV →](./xirr-xnpv)
