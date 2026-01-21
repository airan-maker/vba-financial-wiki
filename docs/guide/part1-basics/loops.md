# 1.5 반복문 (Loop)

## 개념 이해

### 반복문이란?

**반복문**은 특정 코드를 여러 번 실행하는 구조입니다. Financial Modeling에서 **매크로의 심장**입니다.

### 왜 중요한가?

| 용도 | 설명 |
|------|------|
| 수렴(Convergence) | IRR이 Target에 맞을 때까지 반복 |
| Goal Seek | 원하는 값이 나올 때까지 조정 |
| Sensitivity | 여러 시나리오 자동 계산 |
| Debt Sculpting | 기간별 원금 계산 |

## Do While Loop (조건 먼저)

### 문법

```vba
Do While 조건
    ' 조건이 참인 동안 반복
Loop
```

### 예시: Gap이 클 동안 반복

```vba
Sub Converge_IRR()
    Dim gap As Double

    gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)

    Do While gap > 0.0001
        Calculate
        gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)
    Loop

    MsgBox "Converged!"
End Sub
```

## Do ... Loop While (실행 후 조건)

### 문법

```vba
Do
    ' 최소 한 번은 실행
Loop While 조건
```

### 예시

```vba
Sub Iterate_Model()
    Dim gap As Double

    Do
        Calculate
        gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)
    Loop While gap > 0.0001

    MsgBox "Done!"
End Sub
```

## Exit Do - 생명줄 🚨

### 왜 필요한가?

반복문이 끝나지 않으면 Excel이 멈춥니다!

### 실무 표준 패턴

```vba
Sub Safe_Loop()
    Dim i As Long
    Dim gap As Double

    i = 0

    Do
        Calculate
        gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)

        ' 수렴 조건
        If gap < 0.0001 Then Exit Do

        ' 무한루프 방지
        i = i + 1
        If i > 200 Then
            MsgBox "Warning: Max iterations reached!"
            Exit Do
        End If
    Loop

    MsgBox "Completed in " & i & " iterations"
End Sub
```

::: danger 필수 규칙
모든 Loop에는 **탈출 조건 + 카운터** 둘 다 넣으세요!
:::

## For Next Loop (횟수 지정)

### 문법

```vba
For 변수 = 시작 To 끝
    ' 반복 실행
Next 변수
```

### 예시: 10번 반복

```vba
Sub Loop_10_Times()
    Dim i As Long

    For i = 1 To 10
        Debug.Print "Iteration: " & i
    Next i
End Sub
```

### Step - 증가값 지정

```vba
' 2씩 증가
For i = 0 To 10 Step 2
    Debug.Print i    ' 0, 2, 4, 6, 8, 10
Next i

' 거꾸로
For i = 10 To 1 Step -1
    Debug.Print i    ' 10, 9, 8, ... 1
Next i
```

## 실전 패턴

### 패턴 1: Goal Seek 구현

```vba
Sub Find_Target_Price()
    Dim price As Double
    Dim irr As Double
    Dim targetIRR As Double
    Dim i As Long

    price = Range("Purchase_Price").Value
    targetIRR = Range("Target_IRR").Value

    For i = 1 To 100
        Range("Purchase_Price").Value = price
        Calculate
        irr = Range("Calculated_IRR").Value

        If Abs(irr - targetIRR) < 0.0001 Then
            MsgBox "Found! Price: " & Format(price, "#,##0")
            Exit For
        End If

        ' IRR이 높으면 가격 올리고, 낮으면 가격 내림
        If irr > targetIRR Then
            price = price + 100000
        Else
            price = price - 100000
        End If
    Next i
End Sub
```

### 패턴 2: Sensitivity Table

```vba
Sub Run_Sensitivity()
    Dim basePrice As Double
    Dim i As Long

    basePrice = Range("Purchase_Price").Value

    For i = -5 To 5
        Range("Purchase_Price").Value = basePrice * (1 + i * 0.02)  ' ±10%
        Calculate
        Range("Sensitivity_Output").Offset(i + 5, 0).Value = _
            Range("Calculated_IRR").Value
    Next i

    ' 원래 값 복원
    Range("Purchase_Price").Value = basePrice
    Calculate
End Sub
```

### 패턴 3: 기간별 처리 (Debt Sculpting)

```vba
Sub Calculate_Debt_Service()
    Dim period As Long
    Dim cfads As Double
    Dim targetDSCR As Double
    Dim debtService As Double

    targetDSCR = Range("Target_DSCR").Value

    For period = 1 To 20  ' 20년
        cfads = Range("CFADS_Row").Offset(0, period).Value
        debtService = cfads / targetDSCR

        Range("Debt_Service_Row").Offset(0, period).Value = debtService
    Next period

    Calculate
    MsgBox "Debt Sculpting Complete!"
End Sub
```

## 중첩 Loop (2차원)

### Sensitivity Matrix 예시

```vba
Sub Run_2D_Sensitivity()
    Dim i As Long, j As Long
    Dim prices(1 To 5) As Double
    Dim rates(1 To 5) As Double

    ' 시나리오 설정
    prices(1) = 60000000: prices(2) = 70000000: prices(3) = 80000000
    prices(4) = 90000000: prices(5) = 100000000

    rates(1) = 0.03: rates(2) = 0.04: rates(3) = 0.05
    rates(4) = 0.06: rates(5) = 0.07

    For i = 1 To 5
        For j = 1 To 5
            Range("Input_Price").Value = prices(i)
            Range("Input_Rate").Value = rates(j)
            Calculate

            Range("Output_Matrix").Offset(i, j).Value = _
                Range("Calculated_IRR").Value
        Next j
    Next i

    MsgBox "Sensitivity Analysis Complete!"
End Sub
```

## 무한루프 탈출 (Ctrl + Break)

만약 무한루프에 빠지면:
- **Windows**: `Ctrl + Break` 또는 `Ctrl + Pause`
- **Mac**: `Cmd + .` (period)

::: warning
그래도 안 되면 작업관리자에서 Excel 강제 종료해야 합니다.
항상 **무한루프 방지 코드**를 넣으세요!
:::

## 실습

### 과제 1: 수렴 Loop 완성

```vba
Sub Converge_Model()
    Dim i As Long
    Dim gap As Double

    i = 0

    Do
        Calculate
        gap = Abs(Range("Check_Cell").Value)

        i = i + 1

        ' TODO: gap이 0.001 미만이면 탈출
        If gap < 0.001 Then Exit Do

        ' TODO: 100회 초과면 경고 후 탈출
        If i > 100 Then
            MsgBox "Max iterations!"
            Exit Do
        End If
    Loop

    MsgBox "Done in " & i & " iterations"
End Sub
```

### 과제 2: 가격 스캔

50M부터 100M까지 5M 단위로 IRR 출력:

```vba
Sub Scan_Prices()
    Dim price As Double

    For price = 50000000 To 100000000 Step 5000000
        Range("Purchase_Price").Value = price
        Calculate
        Debug.Print "Price: " & price & " -> IRR: " & _
            Format(Range("Calculated_IRR").Value, "0.00%")
    Next price
End Sub
```

## 핵심 정리

```vba
' Do While (조건 먼저)
Do While 조건
    ...
Loop

' Do Loop While (실행 후 조건)
Do
    ...
Loop While 조건

' For Next (횟수)
For i = 1 To 10
    ...
Next i

' 탈출
Exit Do    ' Do Loop 탈출
Exit For   ' For Loop 탈출

' 필수 패턴: 무한루프 방지
i = i + 1
If i > 200 Then Exit Do
```

## 다음 단계

[1.6 디버깅 기초 →](./debugging)
