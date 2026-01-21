# 2.1 NPV (순현재가치)

## 개념 이해

### NPV란?

**NPV(Net Present Value, 순현재가치)**는 미래 현금흐름의 현재가치 합계에서 초기 투자금을 뺀 값입니다.

$$NPV = -C_0 + \sum_{t=1}^{n} \frac{C_t}{(1+r)^t}$$

- $C_0$: 초기 투자금
- $C_t$: t기의 현금흐름
- $r$: 할인율
- $n$: 기간

### 의사결정 기준

| NPV | 의미 | 투자 결정 |
|-----|------|-----------|
| NPV > 0 | 투자 수익 > 요구 수익 | ✅ 투자 |
| NPV = 0 | 투자 수익 = 요구 수익 | ⚖️ 무차별 |
| NPV < 0 | 투자 수익 < 요구 수익 | ❌ 기각 |

### 실무 활용

- 투자 프로젝트 평가
- 여러 대안 비교
- 적정 가격 산정

## Excel 수식

### 기본 수식

```excel
=NPV(할인율, 현금흐름범위) + 초기투자금
```

::: warning 주의
Excel의 `NPV` 함수는 1기부터 할인을 시작합니다.
0기(초기투자)는 별도로 더해야 합니다!
:::

### 올바른 사용법

```excel
' 잘못된 사용 ❌
=NPV(10%, A1:A5)

' 올바른 사용 ✅
=A1 + NPV(10%, A2:A5)
' 또는
=NPV(10%, B2:B6) + B1    ' B1이 0기 현금흐름
```

### 예시

| 기간 | 현금흐름 |
|------|----------|
| 0 | -100,000,000 |
| 1 | 30,000,000 |
| 2 | 35,000,000 |
| 3 | 40,000,000 |
| 4 | 45,000,000 |

할인율 10%:
```excel
=-100000000 + NPV(0.1, 30000000, 35000000, 40000000, 45000000)
= 17,434,918
```

## VBA 매크로

### 기본: NPV 계산

```vba
Sub Calculate_NPV()
    Dim npv As Double
    Dim discountRate As Double

    discountRate = Range("Discount_Rate").Value

    ' Excel 함수 사용
    npv = Application.WorksheetFunction.NPV( _
        discountRate, _
        Range("Cash_Flows"))

    ' 초기 투자금 더하기
    npv = npv + Range("Initial_Investment").Value

    Range("Calculated_NPV").Value = npv

    MsgBox "NPV: " & Format(npv, "#,##0")
End Sub
```

### 수동 계산 (원리 이해용)

```vba
Sub Calculate_NPV_Manual()
    Dim i As Long
    Dim npv As Double
    Dim cf As Double
    Dim r As Double
    Dim periods As Long

    r = Range("Discount_Rate").Value
    periods = Range("Num_Periods").Value

    ' 초기 투자 (0기)
    npv = Range("CF_Year0").Value

    ' 미래 현금흐름의 현재가치
    For i = 1 To periods
        cf = Range("CF_Row").Offset(0, i).Value
        npv = npv + cf / ((1 + r) ^ i)
    Next i

    Range("Calculated_NPV").Value = npv
End Sub
```

### NPV 민감도 분석

```vba
Sub NPV_Sensitivity()
    Dim rates(1 To 5) As Double
    Dim i As Long
    Dim npv As Double

    ' 할인율 시나리오
    rates(1) = 0.08
    rates(2) = 0.10
    rates(3) = 0.12
    rates(4) = 0.14
    rates(5) = 0.16

    For i = 1 To 5
        Range("Discount_Rate").Value = rates(i)
        Calculate

        npv = Range("Calculated_NPV").Value

        Range("Sensitivity_Output").Offset(i, 0).Value = rates(i)
        Range("Sensitivity_Output").Offset(i, 1).Value = npv

        Debug.Print "Rate: " & Format(rates(i), "0%") & _
                    " -> NPV: " & Format(npv, "#,##0")
    Next i
End Sub
```

### NPV = 0 되는 할인율 찾기 (= IRR)

```vba
Sub Find_IRR_From_NPV()
    Dim rate As Double
    Dim npv As Double
    Dim i As Long

    ' 0%부터 50%까지 탐색
    For i = 0 To 500
        rate = i / 1000  ' 0.1% 단위

        Range("Discount_Rate").Value = rate
        Calculate
        npv = Range("Calculated_NPV").Value

        If Abs(npv) < 1000 Then  ' NPV가 거의 0
            MsgBox "IRR ≈ " & Format(rate, "0.0%") & _
                   vbCrLf & "NPV = " & Format(npv, "#,##0")
            Exit For
        End If
    Next i
End Sub
```

## 실전 예제: 부동산 투자 NPV

```vba
Sub Real_Estate_NPV()
    Dim purchasePrice As Double
    Dim annualNOI As Double
    Dim exitPrice As Double
    Dim holdingPeriod As Long
    Dim discountRate As Double
    Dim npv As Double
    Dim i As Long

    ' 입력값
    purchasePrice = Range("Purchase_Price").Value
    annualNOI = Range("Annual_NOI").Value
    exitPrice = Range("Exit_Price").Value
    holdingPeriod = Range("Holding_Period").Value
    discountRate = Range("Discount_Rate").Value

    ' NPV 계산
    npv = -purchasePrice  ' 초기 투자

    ' 연간 NOI
    For i = 1 To holdingPeriod
        npv = npv + annualNOI / ((1 + discountRate) ^ i)
    Next i

    ' 매각 대금
    npv = npv + exitPrice / ((1 + discountRate) ^ holdingPeriod)

    ' 결과
    Range("Calculated_NPV").Value = npv

    If npv > 0 Then
        MsgBox "투자 추천" & vbCrLf & _
               "NPV: " & Format(npv, "#,##0")
    Else
        MsgBox "투자 비추천" & vbCrLf & _
               "NPV: " & Format(npv, "#,##0")
    End If
End Sub
```

## 실습

### 과제 1: NPV 계산기

아래 현금흐름의 NPV를 계산하는 매크로를 작성하세요.

| 기간 | 현금흐름 |
|------|----------|
| 0 | -50,000,000 |
| 1~5 | 15,000,000/년 |

할인율: 8%

```vba
Sub NPV_Exercise()
    Dim npv As Double
    Dim r As Double
    Dim i As Long

    r = 0.08

    npv = -50000000  ' 초기 투자

    For i = 1 To 5
        npv = npv + 15000000 / ((1 + r) ^ i)
    Next i

    MsgBox "NPV: " & Format(npv, "#,##0")
    ' 정답: 약 9,927,100
End Sub
```

### 과제 2: Break-even 할인율

NPV가 0이 되는 할인율을 찾으세요 (= IRR).

## 핵심 정리

```vba
' NPV 공식
NPV = 초기투자 + Σ(CFt / (1+r)^t)

' Excel 함수 (VBA에서)
npv = Application.WorksheetFunction.NPV(rate, Range("CFs"))
npv = npv + Range("CF0").Value  ' 0기 더하기!

' 의사결정
NPV > 0 → 투자
NPV < 0 → 기각
```

## 다음 단계

[2.2 IRR (내부수익률) →](./irr)
