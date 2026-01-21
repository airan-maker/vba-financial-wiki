# 2.3 XIRR / XNPV

## 개념 이해

### IRR vs XIRR

| 항목 | IRR | XIRR |
|------|-----|------|
| 현금흐름 주기 | 일정 (연간/월간) | 불규칙 |
| 날짜 필요 | ❌ | ✅ |
| 실무 활용 | 정기 현금흐름 | 실제 거래일 기준 |

### 왜 XIRR을 쓰는가?

실제 투자에서는 현금흐름이 정확히 1년 단위로 발생하지 않습니다.

```
실제 상황:
- 2024-03-15: 투자금 지출
- 2024-07-01: 중간 배당
- 2025-01-20: 중간 배당
- 2026-06-30: 매각
```

이런 경우 IRR은 부정확하고, **XIRR**을 써야 합니다.

### XNPV

**XNPV**는 불규칙한 날짜의 현금흐름을 할인하여 NPV를 계산합니다.

$$XNPV = \sum_{i=1}^{n} \frac{C_i}{(1+r)^{\frac{d_i - d_1}{365}}}$$

## Excel 수식

### XIRR

```excel
=XIRR(현금흐름범위, 날짜범위, [추정값])
```

### XNPV

```excel
=XNPV(할인율, 현금흐름범위, 날짜범위)
```

### 예시

| 날짜 | 현금흐름 |
|------|----------|
| 2024-01-15 | -100,000,000 |
| 2024-07-15 | 10,000,000 |
| 2025-01-15 | 15,000,000 |
| 2025-07-15 | 20,000,000 |
| 2026-01-15 | 120,000,000 |

```excel
=XIRR(B2:B6, A2:A6)
= 24.87%

=XNPV(0.1, B2:B6, A2:A6)
= 34,521,089
```

::: warning 주의
- 날짜와 현금흐름의 순서가 일치해야 함
- 첫 날짜가 가장 이른 날짜여야 함
- 최소 하나의 양수와 하나의 음수 현금흐름 필요
:::

## VBA 매크로

### 기본: XIRR 계산

```vba
Sub Calculate_XIRR()
    Dim xirr As Double

    xirr = Application.WorksheetFunction.XIrr( _
        Range("Cash_Flows"), _
        Range("Dates"))

    Range("Calculated_XIRR").Value = xirr

    MsgBox "XIRR: " & Format(xirr, "0.00%")
End Sub
```

### 기본: XNPV 계산

```vba
Sub Calculate_XNPV()
    Dim xnpv As Double
    Dim discountRate As Double

    discountRate = Range("Discount_Rate").Value

    xnpv = Application.WorksheetFunction.XNpv( _
        discountRate, _
        Range("Cash_Flows"), _
        Range("Dates"))

    Range("Calculated_XNPV").Value = xnpv

    MsgBox "XNPV: " & Format(xnpv, "#,##0")
End Sub
```

### XIRR 에러 처리

XIRR은 수렴하지 않으면 에러가 발생합니다.

```vba
Sub Safe_XIRR()
    Dim xirr As Variant

    On Error Resume Next
    xirr = Application.WorksheetFunction.XIrr( _
        Range("Cash_Flows"), _
        Range("Dates"), _
        0.1)  ' 초기 추정값 10%
    On Error GoTo 0

    If IsError(xirr) Then
        MsgBox "XIRR 계산 실패!" & vbCrLf & _
               "현금흐름을 확인하세요."
        Range("Calculated_XIRR").Value = "N/A"
    Else
        Range("Calculated_XIRR").Value = xirr
        MsgBox "XIRR: " & Format(xirr, "0.00%")
    End If
End Sub
```

### Target XIRR 달성 가격 찾기

```vba
Sub Find_Price_For_XIRR()
    Dim targetXIRR As Double
    Dim calcXIRR As Double
    Dim price As Double
    Dim priceLow As Double, priceHigh As Double
    Dim i As Long

    targetXIRR = Range("Target_XIRR").Value
    priceLow = 50000000
    priceHigh = 150000000

    For i = 1 To 50
        price = (priceLow + priceHigh) / 2

        ' 투자금(첫 현금흐름)을 음수로 설정
        Range("CF_Investment").Value = -price
        Calculate

        On Error Resume Next
        calcXIRR = Application.WorksheetFunction.XIrr( _
            Range("Cash_Flows"), _
            Range("Dates"), _
            0.1)
        On Error GoTo 0

        If Abs(calcXIRR - targetXIRR) < 0.0001 Then
            MsgBox "Found!" & vbCrLf & _
                   "Price: " & Format(price, "#,##0") & vbCrLf & _
                   "XIRR: " & Format(calcXIRR, "0.00%")
            Exit For
        End If

        If calcXIRR > targetXIRR Then
            priceLow = price
        Else
            priceHigh = price
        End If
    Next i
End Sub
```

## 실전 예제: 부동산 XIRR

```vba
Sub Real_Estate_XIRR()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim investDate As Date
    Dim exitDate As Date
    Dim holdingDays As Long

    Dim purchasePrice As Double
    Dim annualNOI As Double
    Dim exitPrice As Double

    Dim i As Long
    Dim cfRow As Long

    ' 입력값
    investDate = Range("Investment_Date").Value
    exitDate = Range("Exit_Date").Value
    purchasePrice = Range("Purchase_Price").Value
    annualNOI = Range("Annual_NOI").Value
    exitPrice = Range("Exit_Price").Value

    ' 현금흐름 테이블 초기화
    cfRow = Range("CF_Table").Row

    ' 투자금
    Cells(cfRow, 1).Value = investDate
    Cells(cfRow, 2).Value = -purchasePrice
    cfRow = cfRow + 1

    ' 연간 NOI (매년 투자 기념일)
    Dim currentDate As Date
    currentDate = DateAdd("yyyy", 1, investDate)

    Do While currentDate < exitDate
        Cells(cfRow, 1).Value = currentDate
        Cells(cfRow, 2).Value = annualNOI
        cfRow = cfRow + 1
        currentDate = DateAdd("yyyy", 1, currentDate)
    Loop

    ' 매각 (Exit 날짜에 NOI + 매각대금)
    Cells(cfRow, 1).Value = exitDate
    Cells(cfRow, 2).Value = annualNOI + exitPrice

    ' XIRR 계산
    Dim xirr As Double
    On Error Resume Next
    xirr = Application.WorksheetFunction.XIrr( _
        Range(Cells(Range("CF_Table").Row, 2), Cells(cfRow, 2)), _
        Range(Cells(Range("CF_Table").Row, 1), Cells(cfRow, 1)))
    On Error GoTo 0

    Range("Calculated_XIRR").Value = xirr

    MsgBox "Holding Period: " & _
           DateDiff("d", investDate, exitDate) & " days" & vbCrLf & _
           "XIRR: " & Format(xirr, "0.00%")
End Sub
```

### IRR vs XIRR 비교

```vba
Sub Compare_IRR_XIRR()
    Dim irr As Double
    Dim xirr As Double

    ' 같은 현금흐름으로 비교
    irr = Application.WorksheetFunction.IRR(Range("Annual_CFs"))

    xirr = Application.WorksheetFunction.XIrr( _
        Range("Cash_Flows"), _
        Range("Dates"))

    MsgBox "IRR (연간 가정): " & Format(irr, "0.00%") & vbCrLf & _
           "XIRR (실제 날짜): " & Format(xirr, "0.00%") & vbCrLf & _
           "차이: " & Format(Abs(irr - xirr), "0.00%")
End Sub
```

## 실습

### 과제 1: XIRR 계산

다음 현금흐름의 XIRR을 계산하세요:

| 날짜 | 현금흐름 |
|------|----------|
| 2024-03-01 | -50,000,000 |
| 2024-09-01 | 5,000,000 |
| 2025-03-01 | 8,000,000 |
| 2025-09-01 | 10,000,000 |
| 2026-03-01 | 60,000,000 |

```vba
Sub XIRR_Exercise()
    ' 엑셀에 데이터 작성 후
    Dim xirr As Double

    xirr = Application.WorksheetFunction.XIrr( _
        Range("B1:B5"), _
        Range("A1:A5"))

    MsgBox "XIRR: " & Format(xirr, "0.00%")
End Sub
```

### 과제 2: XNPV 민감도

할인율 8%, 10%, 12%, 14%, 16%에서 XNPV를 계산하세요.

## 핵심 정리

```vba
' XIRR (날짜 기반 IRR)
xirr = Application.WorksheetFunction.XIrr( _
    Range("현금흐름"), Range("날짜"), [추정값])

' XNPV (날짜 기반 NPV)
xnpv = Application.WorksheetFunction.XNpv( _
    할인율, Range("현금흐름"), Range("날짜"))

' 에러 처리 필수!
On Error Resume Next
xirr = ...
If IsError(xirr) Then ...

' IRR vs XIRR
' - IRR: 정기 현금흐름
' - XIRR: 불규칙 날짜 (실무 표준)
```

## 다음 단계

[2.4 DSCR (부채상환비율) →](./dscr)
