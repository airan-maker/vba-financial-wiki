# 4.1 부동산 투자 모델

## 프로젝트 개요

### 목표

부동산 투자 분석 모델을 처음부터 끝까지 구축하고, VBA 매크로로 자동화합니다.

### 학습 내용

- NOI 기반 가치 평가
- Equity IRR / Cash-on-Cash Return
- Goal Seek로 Target IRR 달성 가격 찾기
- 민감도 분석

### 모델 구조

```
[입력값]
├── Purchase Price
├── Equity / Debt 구조
├── NOI (Year 1)
├── NOI Growth Rate
├── Exit Cap Rate
└── Holding Period

[계산]
├── 연도별 NOI
├── 연도별 Cash Flow
├── Exit Value
└── Total Return

[출력]
├── Equity IRR
├── NPV
├── Cash-on-Cash Return
└── Multiple
```

## Excel 구조 설계

### Named Ranges

```
Input Section:
- Purchase_Price
- Equity_Amount
- Debt_Amount
- Interest_Rate
- NOI_Year1
- NOI_Growth
- Exit_Cap_Rate
- Holding_Period

Output Section:
- Calculated_IRR
- Calculated_NPV
- Cash_Multiple
- Avg_CoC
```

### 기본 수식

```excel
' Exit Value
=NOI_Year(HoldingPeriod+1) / Exit_Cap_Rate

' Equity Cash Flow (마지막 해)
=NOI - Debt_Service + Exit_Value - Debt_Balance

' IRR
=IRR(Equity_Cash_Flows)
```

## VBA 매크로

### 1. 모델 초기화

```vba
Sub Initialize_Model()
    ' 기본값 설정
    Range("Purchase_Price").Value = 100000000
    Range("Equity_Ratio").Value = 0.3
    Range("Interest_Rate").Value = 0.05
    Range("NOI_Year1").Value = 7000000
    Range("NOI_Growth").Value = 0.02
    Range("Exit_Cap_Rate").Value = 0.05
    Range("Holding_Period").Value = 5

    Calculate

    MsgBox "Model initialized with default values"
End Sub
```

### 2. 연도별 Cash Flow 생성

```vba
Sub Generate_Cash_Flows()
    Dim period As Long
    Dim holdingPeriod As Long
    Dim noi As Double
    Dim noiGrowth As Double
    Dim debtService As Double
    Dim equityCF As Double

    holdingPeriod = Range("Holding_Period").Value
    noi = Range("NOI_Year1").Value
    noiGrowth = Range("NOI_Growth").Value
    debtService = Range("Annual_Debt_Service").Value

    ' Year 0: Equity Investment
    Range("CF_Row").Offset(0, 0).Value = -Range("Equity_Amount").Value

    ' Years 1 to Holding Period
    For period = 1 To holdingPeriod
        If period > 1 Then
            noi = noi * (1 + noiGrowth)
        End If

        Range("NOI_Row").Offset(0, period).Value = noi

        If period < holdingPeriod Then
            equityCF = noi - debtService
        Else
            ' Last year: include exit
            Dim exitNOI As Double
            Dim exitValue As Double
            Dim debtBalance As Double

            exitNOI = noi * (1 + noiGrowth)
            exitValue = exitNOI / Range("Exit_Cap_Rate").Value
            debtBalance = Range("Debt_Balance_Row").Offset(0, period).Value

            equityCF = noi - debtService + exitValue - debtBalance
        End If

        Range("CF_Row").Offset(0, period).Value = equityCF
    Next period

    Calculate
    MsgBox "Cash Flows Generated"
End Sub
```

### 3. Target IRR 달성 가격 찾기

```vba
Sub Find_Target_Price()
    Dim targetIRR As Double
    Dim tolerance As Double
    Dim priceLow As Double, priceHigh As Double, priceMid As Double
    Dim calcIRR As Double
    Dim i As Long

    targetIRR = Range("Target_IRR").Value
    tolerance = 0.0001

    ' 탐색 범위
    priceLow = 50000000
    priceHigh = 200000000

    For i = 1 To 50
        priceMid = (priceLow + priceHigh) / 2

        ' 가격 업데이트 (Equity도 연동)
        Range("Purchase_Price").Value = priceMid
        Range("Equity_Amount").Value = priceMid * Range("Equity_Ratio").Value
        Range("Debt_Amount").Value = priceMid * (1 - Range("Equity_Ratio").Value)

        Call Generate_Cash_Flows
        Calculate

        calcIRR = Range("Calculated_IRR").Value

        If Abs(calcIRR - targetIRR) < tolerance Then
            MsgBox "Target IRR 달성!" & vbCrLf & vbCrLf & _
                   "Price: " & Format(priceMid, "#,##0") & vbCrLf & _
                   "IRR: " & Format(calcIRR, "0.00%") & vbCrLf & _
                   "Iterations: " & i
            Exit Sub
        End If

        ' Binary Search
        If calcIRR > targetIRR Then
            priceLow = priceMid
        Else
            priceHigh = priceMid
        End If
    Next i

    MsgBox "Max iterations reached"
End Sub
```

### 4. 민감도 분석

```vba
Sub Price_Cap_Sensitivity()
    Dim prices(1 To 5) As Double
    Dim caps(1 To 5) As Double
    Dim origPrice As Double, origCap As Double
    Dim i As Long, j As Long

    ' 원본 저장
    origPrice = Range("Purchase_Price").Value
    origCap = Range("Exit_Cap_Rate").Value

    ' 시나리오
    prices(1) = origPrice * 0.9
    prices(2) = origPrice * 0.95
    prices(3) = origPrice
    prices(4) = origPrice * 1.05
    prices(5) = origPrice * 1.1

    caps(1) = 0.04
    caps(2) = 0.045
    caps(3) = 0.05
    caps(4) = 0.055
    caps(5) = 0.06

    ' 헤더
    Range("Sens_Matrix").Offset(0, 0).Value = "Price \ Cap"
    For j = 1 To 5
        Range("Sens_Matrix").Offset(0, j).Value = caps(j)
    Next j
    For i = 1 To 5
        Range("Sens_Matrix").Offset(i, 0).Value = prices(i)
    Next i

    ' 매트릭스
    Application.ScreenUpdating = False

    For i = 1 To 5
        For j = 1 To 5
            Range("Purchase_Price").Value = prices(i)
            Range("Exit_Cap_Rate").Value = caps(j)

            ' Equity도 연동
            Range("Equity_Amount").Value = prices(i) * Range("Equity_Ratio").Value
            Range("Debt_Amount").Value = prices(i) * (1 - Range("Equity_Ratio").Value)

            Call Generate_Cash_Flows
            Calculate

            Range("Sens_Matrix").Offset(i, j).Value = Range("Calculated_IRR").Value
        Next j
    Next i

    ' 복원
    Range("Purchase_Price").Value = origPrice
    Range("Exit_Cap_Rate").Value = origCap
    Range("Equity_Amount").Value = origPrice * Range("Equity_Ratio").Value
    Range("Debt_Amount").Value = origPrice * (1 - Range("Equity_Ratio").Value)
    Call Generate_Cash_Flows
    Calculate

    Application.ScreenUpdating = True

    MsgBox "Sensitivity Matrix Complete!"
End Sub
```

### 5. 전체 실행 버튼

```vba
Sub Run_Full_Analysis()
    Dim startTime As Double
    startTime = Timer

    Application.ScreenUpdating = False

    ' 1. Cash Flow 생성
    Call Generate_Cash_Flows

    ' 2. 기본 지표 계산
    Calculate

    ' 3. 민감도 분석
    Call Price_Cap_Sensitivity

    Application.ScreenUpdating = True

    ' 결과 요약
    MsgBox "=== Real Estate Model Analysis ===" & vbCrLf & vbCrLf & _
           "Purchase Price: " & Format(Range("Purchase_Price").Value, "#,##0") & vbCrLf & _
           "Equity: " & Format(Range("Equity_Amount").Value, "#,##0") & vbCrLf & _
           "Debt: " & Format(Range("Debt_Amount").Value, "#,##0") & vbCrLf & vbCrLf & _
           "Equity IRR: " & Format(Range("Calculated_IRR").Value, "0.00%") & vbCrLf & _
           "NPV: " & Format(Range("Calculated_NPV").Value, "#,##0") & vbCrLf & _
           "Multiple: " & Format(Range("Cash_Multiple").Value, "0.00x") & vbCrLf & vbCrLf & _
           "Time: " & Format(Timer - startTime, "0.00") & " seconds"
End Sub
```

## 실습 과제

1. 위 매크로들을 실제 Excel 파일에 구현하세요
2. Target IRR 15%를 달성하는 가격을 찾으세요
3. NOI Growth Rate에 대한 1D 민감도 분석을 추가하세요

## 다음 단계

[4.2 프로젝트 파이낸스 →](./project-finance)
