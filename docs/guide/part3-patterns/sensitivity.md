# 3.4 Sensitivity Table

## 개념 이해

### Sensitivity Analysis란?

**민감도 분석(Sensitivity Analysis)**은 입력 변수의 변화가 결과에 미치는 영향을 분석하는 기법입니다.

### 유형

| 유형 | 설명 | 용도 |
|------|------|------|
| **1차원** | 하나의 변수 변화 | 단순 분석 |
| **2차원** | 두 변수 동시 변화 | 매트릭스 |
| **Tornado** | 여러 변수 영향도 비교 | 우선순위 |
| **Monte Carlo** | 확률적 시뮬레이션 | 리스크 |

## VBA 매크로

### 1차원 Sensitivity

```vba
Sub Sensitivity_1D()
    Dim baseValue As Double
    Dim i As Long
    Dim variations(1 To 11) As Double
    Dim originalValue As Double

    ' 원본 저장
    originalValue = Range("Input_Variable").Value

    ' -25% ~ +25% (5% 단위)
    For i = 1 To 11
        variations(i) = originalValue * (0.75 + (i - 1) * 0.05)
    Next i

    ' Sensitivity 실행
    For i = 1 To 11
        Range("Input_Variable").Value = variations(i)
        Calculate

        ' 결과 저장
        Range("Sens_Output").Offset(i, 0).Value = variations(i)
        Range("Sens_Output").Offset(i, 1).Value = (variations(i) / originalValue) - 1
        Range("Sens_Output").Offset(i, 2).Value = Range("Output_IRR").Value
        Range("Sens_Output").Offset(i, 3).Value = Range("Output_NPV").Value
    Next i

    ' 원본 복원
    Range("Input_Variable").Value = originalValue
    Calculate

    MsgBox "1D Sensitivity Complete!"
End Sub
```

### 2차원 Sensitivity (매트릭스)

```vba
Sub Sensitivity_2D()
    Dim var1Values(1 To 5) As Double
    Dim var2Values(1 To 5) As Double
    Dim i As Long, j As Long
    Dim originalVar1 As Double
    Dim originalVar2 As Double

    ' 원본 저장
    originalVar1 = Range("Variable_1").Value  ' Purchase Price
    originalVar2 = Range("Variable_2").Value  ' Exit Cap Rate

    ' 시나리오 설정
    var1Values(1) = originalVar1 * 0.9
    var1Values(2) = originalVar1 * 0.95
    var1Values(3) = originalVar1
    var1Values(4) = originalVar1 * 1.05
    var1Values(5) = originalVar1 * 1.1

    var2Values(1) = originalVar2 - 0.01
    var2Values(2) = originalVar2 - 0.005
    var2Values(3) = originalVar2
    var2Values(4) = originalVar2 + 0.005
    var2Values(5) = originalVar2 + 0.01

    Application.ScreenUpdating = False

    ' 헤더 작성
    For i = 1 To 5
        Range("Matrix_Output").Offset(0, i).Value = var2Values(i)
        Range("Matrix_Output").Offset(i, 0).Value = var1Values(i)
    Next i

    ' 매트릭스 채우기
    For i = 1 To 5
        For j = 1 To 5
            Range("Variable_1").Value = var1Values(i)
            Range("Variable_2").Value = var2Values(j)
            Calculate

            Range("Matrix_Output").Offset(i, j).Value = _
                Range("Output_IRR").Value
        Next j
    Next i

    ' 원본 복원
    Range("Variable_1").Value = originalVar1
    Range("Variable_2").Value = originalVar2
    Calculate

    Application.ScreenUpdating = True

    MsgBox "2D Sensitivity Matrix Complete!"
End Sub
```

### Tornado Chart 데이터

```vba
Sub Tornado_Analysis()
    Dim variables() As String
    Dim baseValues() As Double
    Dim lowResults() As Double
    Dim highResults() As Double
    Dim baseResult As Double
    Dim i As Long
    Dim numVars As Long
    Dim variation As Double

    numVars = 6
    variation = 0.1  ' ±10%

    ReDim variables(1 To numVars)
    ReDim baseValues(1 To numVars)
    ReDim lowResults(1 To numVars)
    ReDim highResults(1 To numVars)

    ' 변수 목록
    variables(1) = "Purchase_Price"
    variables(2) = "Exit_Price"
    variables(3) = "NOI_Growth"
    variables(4) = "Interest_Rate"
    variables(5) = "Holding_Period"
    variables(6) = "Debt_Ratio"

    ' 기준값 저장
    For i = 1 To numVars
        baseValues(i) = Range(variables(i)).Value
    Next i

    ' 기준 IRR
    Calculate
    baseResult = Range("Output_IRR").Value

    ' 각 변수의 영향도 측정
    For i = 1 To numVars
        ' Low Case (-10%)
        Range(variables(i)).Value = baseValues(i) * (1 - variation)
        Calculate
        lowResults(i) = Range("Output_IRR").Value

        ' High Case (+10%)
        Range(variables(i)).Value = baseValues(i) * (1 + variation)
        Calculate
        highResults(i) = Range("Output_IRR").Value

        ' 복원
        Range(variables(i)).Value = baseValues(i)

        ' 결과 저장
        Range("Tornado_Output").Offset(i, 0).Value = variables(i)
        Range("Tornado_Output").Offset(i, 1).Value = lowResults(i)
        Range("Tornado_Output").Offset(i, 2).Value = baseResult
        Range("Tornado_Output").Offset(i, 3).Value = highResults(i)
        Range("Tornado_Output").Offset(i, 4).Value = highResults(i) - lowResults(i)  ' Range
    Next i

    Calculate
    MsgBox "Tornado Analysis Complete!"
End Sub
```

### 시나리오 자동화

```vba
Sub Run_Scenarios()
    Dim scenarios As Variant
    Dim i As Long
    Dim numScenarios As Long

    ' 시나리오 정의 (Price, Cap Rate, Growth)
    scenarios = Array( _
        Array("Base", 100000000, 0.05, 0.02), _
        Array("Upside", 95000000, 0.045, 0.025), _
        Array("Downside", 110000000, 0.055, 0.015), _
        Array("Stress", 120000000, 0.06, 0.01))

    numScenarios = UBound(scenarios) + 1

    ' 헤더
    Range("Scenario_Table").Offset(0, 0).Value = "Scenario"
    Range("Scenario_Table").Offset(0, 1).Value = "Price"
    Range("Scenario_Table").Offset(0, 2).Value = "Cap Rate"
    Range("Scenario_Table").Offset(0, 3).Value = "Growth"
    Range("Scenario_Table").Offset(0, 4).Value = "IRR"
    Range("Scenario_Table").Offset(0, 5).Value = "NPV"

    ' 각 시나리오 실행
    For i = 0 To numScenarios - 1
        Range("Purchase_Price").Value = scenarios(i)(1)
        Range("Exit_Cap_Rate").Value = scenarios(i)(2)
        Range("NOI_Growth").Value = scenarios(i)(3)

        Calculate

        ' 결과 저장
        Range("Scenario_Table").Offset(i + 1, 0).Value = scenarios(i)(0)
        Range("Scenario_Table").Offset(i + 1, 1).Value = scenarios(i)(1)
        Range("Scenario_Table").Offset(i + 1, 2).Value = scenarios(i)(2)
        Range("Scenario_Table").Offset(i + 1, 3).Value = scenarios(i)(3)
        Range("Scenario_Table").Offset(i + 1, 4).Value = Range("Output_IRR").Value
        Range("Scenario_Table").Offset(i + 1, 5).Value = Range("Output_NPV").Value
    Next i

    ' Base로 복원
    Range("Purchase_Price").Value = scenarios(0)(1)
    Range("Exit_Cap_Rate").Value = scenarios(0)(2)
    Range("NOI_Growth").Value = scenarios(0)(3)
    Calculate

    MsgBox "Scenario Analysis Complete!"
End Sub
```

## 실전 예제: 완전한 Sensitivity 모듈

```vba
Sub Complete_Sensitivity_Analysis()
    Dim startTime As Double
    startTime = Timer

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' 원본 저장
    Dim origPrice As Double, origCap As Double, origRate As Double
    origPrice = Range("Purchase_Price").Value
    origCap = Range("Exit_Cap_Rate").Value
    origRate = Range("Interest_Rate").Value

    ' 1. 1D Sensitivity - Price
    Dim priceVar As Double
    Dim row As Long
    row = 1

    For priceVar = 0.8 To 1.2 Step 0.05
        Range("Purchase_Price").Value = origPrice * priceVar
        Calculate

        Range("Sens1D_Price").Offset(row, 0).Value = priceVar - 1
        Range("Sens1D_Price").Offset(row, 1).Value = Range("Output_IRR").Value
        row = row + 1
    Next priceVar

    Range("Purchase_Price").Value = origPrice

    ' 2. 2D Matrix - Price x Cap Rate
    Dim i As Long, j As Long
    Dim priceVars(1 To 5) As Double
    Dim capVars(1 To 5) As Double

    priceVars(1) = 0.9: priceVars(2) = 0.95: priceVars(3) = 1
    priceVars(4) = 1.05: priceVars(5) = 1.1

    capVars(1) = -0.01: capVars(2) = -0.005: capVars(3) = 0
    capVars(4) = 0.005: capVars(5) = 0.01

    For i = 1 To 5
        Range("Matrix_2D").Offset(0, i).Value = origCap + capVars(i)
        Range("Matrix_2D").Offset(i, 0).Value = origPrice * priceVars(i)
    Next i

    For i = 1 To 5
        For j = 1 To 5
            Range("Purchase_Price").Value = origPrice * priceVars(i)
            Range("Exit_Cap_Rate").Value = origCap + capVars(j)
            Calculate

            Range("Matrix_2D").Offset(i, j).Value = Range("Output_IRR").Value
        Next j
    Next i

    ' 복원
    Range("Purchase_Price").Value = origPrice
    Range("Exit_Cap_Rate").Value = origCap
    Range("Interest_Rate").Value = origRate
    Calculate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "Complete Sensitivity Analysis Done!" & vbCrLf & _
           "Time: " & Format(Timer - startTime, "0.00") & " seconds"
End Sub
```

## 핵심 정리

```vba
' 1D Sensitivity
For variation = -20% To +20%
    Input = Base × (1 + variation)
    Calculate
    Save Result
Next

' 2D Matrix
For i = 1 To 5 (Var1)
    For j = 1 To 5 (Var2)
        Set both variables
        Calculate
        Matrix(i,j) = Result
    Next
Next

' 항상 원본 복원!
Range("Input").Value = originalValue
```

## 다음 단계

[3.5 Solver 자동화 →](./solver)
