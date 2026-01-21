# 3.2 Convergence Loop

## 개념 이해

### Convergence란?

**Convergence(수렴)**는 반복 계산을 통해 값이 안정된 상태에 도달하는 것입니다. Financial Model에서 순환참조를 해결할 때 필수입니다.

### 왜 필요한가?

순환참조가 있는 모델:
```
이자 비용 → 현금흐름 → 부채잔액 → 이자 비용 → ...
```

Excel의 반복 계산만으로는 불안정할 수 있어, VBA로 직접 제어합니다.

## 기본 Convergence 패턴

### 패턴 1: 단순 반복

```vba
Sub Simple_Convergence()
    Dim i As Long
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 0.0001

    For i = 1 To 100
        Calculate
        gap = Abs(Range("Check_Cell").Value)

        If gap < tolerance Then
            MsgBox "Converged in " & i & " iterations"
            Exit Sub
        End If
    Next i

    MsgBox "Warning: Did not converge"
End Sub
```

### 패턴 2: 이전값 비교

```vba
Sub Convergence_PrevValue()
    Dim i As Long
    Dim prevValue As Double
    Dim currValue As Double
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 0.01

    prevValue = 0

    For i = 1 To 200
        Calculate
        currValue = Range("Target_Cell").Value

        gap = Abs(currValue - prevValue)

        If gap < tolerance Then
            MsgBox "Converged!" & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Final Value: " & Format(currValue, "#,##0")
            Exit Sub
        End If

        prevValue = currValue
    Next i

    MsgBox "Warning: Max iterations reached" & vbCrLf & _
           "Final Gap: " & Format(gap, "0.0000")
End Sub
```

### 패턴 3: 백분율 수렴

```vba
Sub Convergence_Percentage()
    Dim i As Long
    Dim prevValue As Double
    Dim currValue As Double
    Dim pctChange As Double
    Dim tolerance As Double

    tolerance = 0.0001  ' 0.01%

    prevValue = Range("Target_Cell").Value
    If prevValue = 0 Then prevValue = 0.0001  ' 0 나누기 방지

    For i = 1 To 200
        Calculate
        currValue = Range("Target_Cell").Value

        If currValue <> 0 Then
            pctChange = Abs((currValue - prevValue) / currValue)
        Else
            pctChange = Abs(currValue - prevValue)
        End If

        If pctChange < tolerance Then
            MsgBox "Converged!" & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Change: " & Format(pctChange, "0.0000%")
            Exit Sub
        End If

        prevValue = currValue
    Next i
End Sub
```

## 고급 Convergence 패턴

### 패턴 4: 다중 셀 수렴

```vba
Sub Multi_Cell_Convergence()
    Dim i As Long
    Dim maxGap As Double
    Dim tolerance As Double
    Dim checkRange As Range
    Dim cell As Range
    Dim prevValues As Object
    Dim gap As Double

    Set prevValues = CreateObject("Scripting.Dictionary")
    Set checkRange = Range("Check_Cells")  ' 여러 셀
    tolerance = 0.001

    ' 초기값 저장
    For Each cell In checkRange
        prevValues(cell.Address) = cell.Value
    Next cell

    For i = 1 To 300
        Calculate

        maxGap = 0

        ' 각 셀의 Gap 확인
        For Each cell In checkRange
            gap = Abs(cell.Value - prevValues(cell.Address))
            If gap > maxGap Then maxGap = gap
            prevValues(cell.Address) = cell.Value
        Next cell

        If maxGap < tolerance Then
            MsgBox "All cells converged!" & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Max Gap: " & Format(maxGap, "0.000000")
            Exit Sub
        End If

        ' 진행 상황 (50회마다)
        If i Mod 50 = 0 Then
            Debug.Print "Iteration " & i & ": Max Gap = " & maxGap
        End If
    Next i

    MsgBox "Warning: Not fully converged" & vbCrLf & _
           "Max Gap: " & Format(maxGap, "0.000000")
End Sub
```

### 패턴 5: Copy-Paste 방식

가장 안정적인 방법:

```vba
Sub CopyPaste_Convergence()
    Dim i As Long
    Dim gap As Double
    Dim tolerance As Double

    tolerance = 0.0001

    ' 초기화: 이전값 = 0
    Range("Prev_Values").Value = 0

    For i = 1 To 200
        ' 현재값 → 이전값 복사
        Range("Curr_Values").Copy
        Range("Prev_Values").PasteSpecial xlPasteValues
        Application.CutCopyMode = False

        Calculate

        ' Gap = MAX(ABS(현재 - 이전))
        gap = Application.WorksheetFunction.Max(Range("Gap_Range"))

        If gap < tolerance Then
            MsgBox "Converged!" & vbCrLf & _
                   "Iterations: " & i
            Exit Sub
        End If
    Next i

    MsgBox "Warning: Max iterations reached"
End Sub
```

### 패턴 6: Damping Factor (진동 방지)

값이 진동할 때 안정화:

```vba
Sub Damped_Convergence()
    Dim i As Long
    Dim prevValue As Double
    Dim currValue As Double
    Dim dampedValue As Double
    Dim dampingFactor As Double
    Dim gap As Double
    Dim tolerance As Double

    dampingFactor = 0.7  ' 0~1, 높을수록 느리지만 안정적
    tolerance = 0.001
    prevValue = Range("Input_Cell").Value

    For i = 1 To 500
        Calculate
        currValue = Range("Output_Cell").Value

        ' Damped 업데이트
        dampedValue = prevValue * dampingFactor + currValue * (1 - dampingFactor)

        Range("Input_Cell").Value = dampedValue

        gap = Abs(currValue - prevValue)

        If gap < tolerance Then
            MsgBox "Converged with damping!" & vbCrLf & _
                   "Iterations: " & i
            Exit Sub
        End If

        prevValue = dampedValue
    Next i
End Sub
```

## 실전 예제: 완전한 Model Convergence

```vba
Sub Full_Model_Convergence()
    Dim i As Long
    Dim maxGap As Double
    Dim tolerance As Double
    Dim startTime As Double
    Dim elapsedTime As Double

    tolerance = 0.0001
    startTime = Timer

    ' 설정
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Circular Switch ON
    Range("Circular_Switch").Value = 1

    ' 초기화
    Range("All_Prev_Values").Value = 0

    For i = 1 To 500
        ' Copy current to previous
        Range("All_Curr_Values").Copy
        Range("All_Prev_Values").PasteSpecial xlPasteValues
        Application.CutCopyMode = False

        ' Calculate
        Calculate

        ' Check convergence
        maxGap = Application.WorksheetFunction.Max(Range("All_Gaps"))

        ' Progress (every 50 iterations)
        If i Mod 50 = 0 Then
            Application.StatusBar = "Converging... " & i & " iterations, Gap: " & Format(maxGap, "0.000000")
            DoEvents
        End If

        If maxGap < tolerance Then
            elapsedTime = Timer - startTime

            ' Restore settings
            Application.ScreenUpdating = True
            Application.Calculation = xlCalculationAutomatic
            Application.StatusBar = False

            ' Results
            Range("Convergence_Status").Value = "CONVERGED"
            Range("Convergence_Iterations").Value = i
            Range("Convergence_Time").Value = elapsedTime
            Range("Convergence_Gap").Value = maxGap

            MsgBox "Model Converged!" & vbCrLf & vbCrLf & _
                   "Iterations: " & i & vbCrLf & _
                   "Time: " & Format(elapsedTime, "0.00") & " seconds" & vbCrLf & _
                   "Final Gap: " & Format(maxGap, "0.000000")
            Exit Sub
        End If
    Next i

    ' Failed to converge
    elapsedTime = Timer - startTime

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False

    Range("Convergence_Status").Value = "FAILED"
    Range("Convergence_Iterations").Value = i
    Range("Convergence_Gap").Value = maxGap

    MsgBox "Warning: Model did not converge!" & vbCrLf & vbCrLf & _
           "Max Iterations: 500" & vbCrLf & _
           "Time: " & Format(elapsedTime, "0.00") & " seconds" & vbCrLf & _
           "Final Gap: " & Format(maxGap, "0.000000")
End Sub
```

## 실습

### 과제 1: 기본 수렴

Check_Cell의 값이 0.001 미만이 될 때까지 반복하는 매크로를 작성하세요.

### 과제 2: 진동 해결

값이 100 → 50 → 100 → 50으로 진동할 때 Damping Factor로 해결하세요.

## 핵심 정리

```vba
' 기본 패턴
For i = 1 To MaxIterations
    Calculate
    gap = Abs(curr - prev)
    If gap < tolerance Then Exit For
    prev = curr
Next i

' Copy-Paste 방식 (안정적)
Range("Curr").Copy
Range("Prev").PasteSpecial xlPasteValues

' Damping (진동 방지)
dampedValue = prev * 0.7 + curr * 0.3

' 필수 설정
Application.Calculation = xlCalculationManual
Application.ScreenUpdating = False
```

## 다음 단계

[3.3 Debt Sculpting →](./debt-sculpting)
