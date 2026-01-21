# VBA 코드 라이브러리

## 기본 패턴

### 셀 읽기/쓰기

```vba
' 읽기
Dim value As Double
value = Range("Named_Range").Value

' 쓰기
Range("Named_Range").Value = 100

' 재계산
Calculate
```

### 안전한 IRR 계산

```vba
Function SafeIRR(cfRange As Range) As Variant
    On Error Resume Next
    SafeIRR = Application.WorksheetFunction.IRR(cfRange)
    If Err.Number <> 0 Then
        SafeIRR = CVErr(xlErrNA)
    End If
    On Error GoTo 0
End Function
```

### 안전한 XIRR 계산

```vba
Function SafeXIRR(cfRange As Range, dateRange As Range) As Variant
    On Error Resume Next
    SafeXIRR = Application.WorksheetFunction.XIrr(cfRange, dateRange, 0.1)
    If Err.Number <> 0 Then
        SafeXIRR = CVErr(xlErrNA)
    End If
    On Error GoTo 0
End Function
```

## 반복 패턴

### Convergence Loop

```vba
Sub Converge()
    Dim i As Long
    Dim prev As Double, curr As Double
    Dim tolerance As Double: tolerance = 0.0001

    For i = 1 To 200
        prev = Range("Check").Value
        Calculate
        curr = Range("Check").Value

        If Abs(curr - prev) < tolerance Then Exit For
    Next i
End Sub
```

### Binary Search

```vba
Sub BinarySearch(target As Double)
    Dim low As Double, high As Double, mid As Double
    Dim result As Double
    Dim i As Long

    low = 0: high = 200000000

    For i = 1 To 50
        mid = (low + high) / 2
        Range("Input").Value = mid
        Calculate
        result = Range("Output").Value

        If Abs(result - target) < 0.0001 Then Exit For

        If result > target Then
            low = mid
        Else
            high = mid
        End If
    Next i
End Sub
```

## Goal Seek & Solver

### Goal Seek

```vba
Sub GoalSeekIRR(targetIRR As Double)
    Range("Calculated_IRR").GoalSeek _
        Goal:=targetIRR, _
        ChangingCell:=Range("Purchase_Price")
End Sub
```

### Solver 기본

```vba
Sub BasicSolver()
    SolverReset
    SolverOk SetCell:=Range("Objective"), _
             MaxMinVal:=1, _
             ByChange:=Range("Variables")
    SolverAdd CellRef:=Range("Constraint"), Relation:=3, FormulaText:="1.3"
    SolverSolve UserFinish:=True
End Sub
```

## 유틸리티

### 성능 최적화

```vba
Sub OptimizeOn()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
End Sub

Sub OptimizeOff()
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
End Sub
```

### 진행률 표시

```vba
Sub ShowProgress(current As Long, total As Long)
    Application.StatusBar = "Processing: " & current & "/" & total & _
                           " (" & Format(current / total, "0%") & ")"
End Sub

Sub ClearProgress()
    Application.StatusBar = False
End Sub
```

### 타이머

```vba
Dim startTime As Double

Sub StartTimer()
    startTime = Timer
End Sub

Function ElapsedTime() As String
    ElapsedTime = Format(Timer - startTime, "0.00") & " seconds"
End Function
```

## 에러 처리

### 기본 에러 처리

```vba
Sub SafeExecution()
    On Error GoTo ErrorHandler

    ' 코드 실행

    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description
End Sub
```

### 값 검증

```vba
Function IsValidInput(value As Variant) As Boolean
    IsValidInput = Not IsEmpty(value) And _
                   Not IsError(value) And _
                   IsNumeric(value) And _
                   value <> 0
End Function
```

## 배열 처리

### 범위를 배열로

```vba
Dim arr As Variant
arr = Range("A1:A10").Value

' 사용
For i = LBound(arr, 1) To UBound(arr, 1)
    Debug.Print arr(i, 1)
Next i
```

### 배열을 범위로

```vba
Dim results(1 To 10) As Double
' ... 계산 ...
Range("B1:B10").Value = Application.Transpose(results)
```
