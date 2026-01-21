# 2.6 Circular Reference (순환참조)

## 개념 이해

### 순환참조란?

**순환참조(Circular Reference)**는 수식이 직접 또는 간접적으로 자기 자신을 참조하는 경우입니다.

```
A1 = B1 + 100
B1 = A1 * 0.1    ← A1을 참조하지만, A1은 B1을 참조
```

### Financial Model에서 왜 발생하는가?

**이자 ↔ 현금흐름 순환**

```
현금흐름 = 수익 - 비용 - 이자
    ↑
이자 = 부채잔액 × 이자율
    ↑
부채잔액 = f(현금흐름)  ← 현금흐름이 부족하면 추가 차입
```

이런 구조에서 **이자**가 **현금흐름**에 영향을 주고, **현금흐름**이 다시 **이자**에 영향을 줍니다.

### 순환참조의 종류

| 유형 | 예시 | 해결 방법 |
|------|------|-----------|
| 이자-현금흐름 | 이자 비용 ↔ 현금 잔액 | Iteration |
| 세금-이익 | 법인세 ↔ 당기순이익 | Iteration |
| 운전자본 | 매출채권 ↔ 매출 | Iteration |

## Excel 설정

### 반복 계산 활성화

1. 파일 → 옵션 → 수식
2. "반복 계산 사용" 체크
3. 최대 반복 횟수: 100 (기본값)
4. 최대 변화량: 0.001

::: warning 주의
반복 계산을 켜면 Excel이 자동으로 수렴을 시도합니다.
그러나 **복잡한 모델에서는 VBA로 직접 제어**하는 것이 안전합니다.
:::

### 수동 계산 모드

```
수식 → 계산 옵션 → 수동
```

- F9: 전체 재계산
- Shift+F9: 현재 시트만 재계산

## VBA로 순환참조 해결

### 핵심 원리

1. 순환 고리를 **끊을 셀** 선택 (Plug Cell)
2. 이전 값과 현재 값의 **차이(Gap)** 계산
3. Gap이 허용 오차 이하가 될 때까지 **반복**

### 기본 Convergence Loop

```vba
Sub Solve_Circular()
    Dim i As Long
    Dim prevValue As Double
    Dim currValue As Double
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 0.01  ' 허용 오차

    ' 초기값 설정
    Range("Plug_Cell").Value = 0

    For i = 1 To 100
        prevValue = Range("Check_Cell").Value
        Calculate
        currValue = Range("Check_Cell").Value

        gap = Abs(currValue - prevValue)

        If gap < tolerance Then
            MsgBox "Converged in " & i & " iterations!" & vbCrLf & _
                   "Final value: " & Format(currValue, "#,##0")
            Exit For
        End If
    Next i

    If i > 100 Then
        MsgBox "Warning: Did not converge after 100 iterations"
    End If
End Sub
```

### 실전: 이자-현금흐름 순환

```vba
Sub Solve_Interest_Circular()
    Dim i As Long
    Dim prevCash As Double
    Dim currCash As Double
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 1  ' 1원 이내로 수렴

    ' 반복 계산 끄기 (VBA로 직접 제어)
    Application.Iteration = False

    ' 초기값: 이자를 0으로
    Range("Interest_Expense").Value = 0

    For i = 1 To 200
        prevCash = Range("Cash_Balance").Value

        ' 이자 계산 (부채잔액 × 이자율)
        Range("Interest_Expense").Value = _
            Range("Debt_Balance").Value * Range("Interest_Rate").Value

        Calculate
        currCash = Range("Cash_Balance").Value

        gap = Abs(currCash - prevCash)

        Debug.Print "Iteration " & i & ": Cash=" & _
                    Format(currCash, "#,##0") & ", Gap=" & Format(gap, "#,##0")

        If gap < tolerance Then
            MsgBox "Converged!" & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Cash Balance: " & Format(currCash, "#,##0")
            Exit For
        End If
    Next i

    If i > 200 Then
        MsgBox "Warning: Max iterations reached!"
    End If
End Sub
```

### Copy-Paste Macro 방식

더 안정적인 방법: **이전 값을 별도 셀에 복사**

```vba
Sub Solve_Circular_CopyPaste()
    Dim i As Long
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 0.001

    ' 순환 시작 전 초기화
    Range("Prev_Value").Value = 0

    For i = 1 To 100
        ' 현재 값을 이전 값 셀에 복사
        Range("Prev_Value").Value = Range("Curr_Value").Value

        Calculate

        ' Gap 계산 (Check Cell에 =ABS(Curr-Prev) 수식)
        gap = Range("Gap_Cell").Value

        If gap < tolerance Then
            MsgBox "Converged in " & i & " iterations!"
            Exit For
        End If
    Next i
End Sub
```

### 여러 순환참조 동시 해결

```vba
Sub Solve_Multiple_Circulars()
    Dim i As Long
    Dim gap1 As Double, gap2 As Double, gap3 As Double
    Dim maxGap As Double
    Dim tolerance As Double

    tolerance = 0.01

    ' 모든 Plug Cell 초기화
    Range("Plug_Interest").Value = 0
    Range("Plug_Tax").Value = 0
    Range("Plug_WC").Value = 0

    For i = 1 To 200
        Calculate

        ' 각 순환의 Gap 확인
        gap1 = Abs(Range("Check_Interest").Value)
        gap2 = Abs(Range("Check_Tax").Value)
        gap3 = Abs(Range("Check_WC").Value)

        maxGap = Application.WorksheetFunction.Max(gap1, gap2, gap3)

        Debug.Print "Iteration " & i & ": Max Gap = " & Format(maxGap, "0.0000")

        If maxGap < tolerance Then
            MsgBox "All circulars converged!" & vbCrLf & _
                   "Iterations: " & i
            Exit For
        End If
    Next i

    If i > 200 Then
        MsgBox "Warning: Not all circulars converged!"
    End If
End Sub
```

## 모델 설계 팁

### Circular Breaker Switch

모델에 순환참조 ON/OFF 스위치 만들기:

```excel
' Circular_Switch 셀: 1 또는 0

' 이자 수식
=IF(Circular_Switch=1, Debt_Balance*Rate, 0)
```

```vba
Sub Toggle_Circular()
    If Range("Circular_Switch").Value = 1 Then
        Range("Circular_Switch").Value = 0
        MsgBox "Circular OFF"
    Else
        Range("Circular_Switch").Value = 1
        Call Solve_Circular  ' 수렴 실행
        MsgBox "Circular ON & Solved"
    End If
End Sub
```

### Check Cell 설계

```excel
' 수렴 확인용 Check Cell
=Current_Value - Previous_Value

' 또는 백분율
=ABS(Current_Value - Previous_Value) / Previous_Value
```

## 실전 예제: 완전한 Convergence Macro

```vba
Sub Full_Model_Convergence()
    Dim i As Long
    Dim maxGap As Double
    Dim tolerance As Double
    Dim startTime As Double

    tolerance = 0.0001
    startTime = Timer

    ' 계산 모드 설정
    Application.Calculation = xlCalculationManual
    Application.Iteration = False

    ' 초기화
    Range("All_Plugs").Value = 0

    For i = 1 To 500
        ' 이전 값 저장
        Range("Prev_Values").Value = Range("Curr_Values").Value

        ' 재계산
        Calculate

        ' 최대 Gap 확인
        maxGap = Application.WorksheetFunction.Max(Range("All_Gaps"))

        ' 진행 상황 (10회마다)
        If i Mod 10 = 0 Then
            Application.StatusBar = "Converging... Iteration " & i & _
                                   ", Gap: " & Format(maxGap, "0.000000")
        End If

        ' 수렴 확인
        If maxGap < tolerance Then
            Application.StatusBar = False
            Application.Calculation = xlCalculationAutomatic

            MsgBox "Model Converged!" & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Time: " & Format(Timer - startTime, "0.00") & " seconds" & vbCrLf & _
                   "Final Gap: " & Format(maxGap, "0.000000")
            Exit Sub
        End If
    Next i

    ' 수렴 실패
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic

    MsgBox "Warning: Model did not converge!" & vbCrLf & _
           "Max iterations: 500" & vbCrLf & _
           "Final Gap: " & Format(maxGap, "0.000000")
End Sub
```

## 실습

### 과제 1: 간단한 순환참조

A1과 B1이 서로 참조하는 순환을 VBA로 해결하세요:

```
A1 = B1 + 100
B1 = A1 * 0.1
```

이론적 해: A1 = 111.11, B1 = 11.11

```vba
Sub Simple_Circular()
    Dim i As Long
    Dim a As Double, b As Double
    Dim prevA As Double

    a = 0
    b = 0

    For i = 1 To 100
        prevA = a
        a = b + 100
        b = a * 0.1

        If Abs(a - prevA) < 0.001 Then
            MsgBox "A = " & Format(a, "0.00") & vbCrLf & _
                   "B = " & Format(b, "0.00") & vbCrLf & _
                   "Iterations: " & i
            Exit For
        End If
    Next i
End Sub
```

### 과제 2: 이자-현금 순환

초기 현금 100, 부채 50, 이자율 10%인 모델에서 순환을 해결하세요.

## 핵심 정리

```vba
' 순환참조 해결 패턴
For i = 1 To MaxIterations
    prevValue = checkCell.Value
    Calculate
    currValue = checkCell.Value

    If Abs(currValue - prevValue) < tolerance Then
        Exit For
    End If
Next i

' 필수 설정
Application.Iteration = False  ' VBA가 직접 제어
Application.Calculation = xlCalculationManual

' 수렴 확인
gap = Abs(현재값 - 이전값)
If gap < tolerance Then "수렴!"

' 무한루프 방지
If i > MaxIterations Then "경고!"
```

## Part 2 완료! 🎉

Financial Modeling의 핵심 개념을 모두 배웠습니다.

### 배운 내용 요약

| 개념 | 용도 |
|------|------|
| NPV | 투자 가치 평가 |
| IRR | 수익률 측정 |
| XIRR/XNPV | 실제 날짜 기준 |
| DSCR | 부채 상환 능력 |
| LLCR/PLCR | 장기 상환 능력 |
| Circular | 모델 수렴 |

## 다음 단계

[Part 3: 핵심 매크로 패턴 →](../part3-patterns/goal-seek)
