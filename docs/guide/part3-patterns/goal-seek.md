# 3.1 Goal Seek 자동화

## 개념 이해

### Goal Seek란?

**Goal Seek**는 원하는 결과를 얻기 위해 입력값을 자동으로 조정하는 Excel 기능입니다.

예: "IRR이 15%가 되려면 Purchase Price가 얼마여야 하나?"

### 수동 Goal Seek vs VBA

| 방법 | 장점 | 단점 |
|------|------|------|
| 수동 (메뉴) | 간단 | 반복 불가, 기록 안 됨 |
| VBA | 자동화, 재사용 | 코드 작성 필요 |

## Excel 수동 Goal Seek

1. 데이터 → 가상 분석 → 목표값 찾기
2. 수식 셀: IRR 셀
3. 찾는 값: 0.15
4. 값을 바꿀 셀: Purchase Price 셀

## VBA Goal Seek

### 기본 문법

```vba
Range("결과셀").GoalSeek Goal:=목표값, ChangingCell:=Range("입력셀")
```

### 예제: Target IRR 달성 가격

```vba
Sub GoalSeek_IRR()
    Dim targetIRR As Double

    targetIRR = Range("Target_IRR").Value

    Range("Calculated_IRR").GoalSeek _
        Goal:=targetIRR, _
        ChangingCell:=Range("Purchase_Price")

    MsgBox "완료!" & vbCrLf & _
           "Purchase Price: " & Format(Range("Purchase_Price").Value, "#,##0") & vbCrLf & _
           "IRR: " & Format(Range("Calculated_IRR").Value, "0.00%")
End Sub
```

### 결과 검증 포함

```vba
Sub GoalSeek_With_Validation()
    Dim targetIRR As Double
    Dim resultIRR As Double
    Dim tolerance As Double

    targetIRR = Range("Target_IRR").Value
    tolerance = 0.0001

    ' Goal Seek 실행
    Range("Calculated_IRR").GoalSeek _
        Goal:=targetIRR, _
        ChangingCell:=Range("Purchase_Price")

    Calculate
    resultIRR = Range("Calculated_IRR").Value

    ' 검증
    If Abs(resultIRR - targetIRR) < tolerance Then
        Range("Status").Value = "SUCCESS"
        MsgBox "Goal Seek 성공!" & vbCrLf & _
               "Target: " & Format(targetIRR, "0.00%") & vbCrLf & _
               "Result: " & Format(resultIRR, "0.00%")
    Else
        Range("Status").Value = "FAILED"
        MsgBox "Goal Seek 실패!" & vbCrLf & _
               "Target: " & Format(targetIRR, "0.00%") & vbCrLf & _
               "Result: " & Format(resultIRR, "0.00%") & vbCrLf & _
               "Gap: " & Format(Abs(resultIRR - targetIRR), "0.00%")
    End If
End Sub
```

### 여러 시나리오 Goal Seek

```vba
Sub GoalSeek_Multiple_Targets()
    Dim targets(1 To 5) As Double
    Dim i As Long
    Dim originalPrice As Double

    originalPrice = Range("Purchase_Price").Value

    targets(1) = 0.10
    targets(2) = 0.12
    targets(3) = 0.15
    targets(4) = 0.18
    targets(5) = 0.20

    For i = 1 To 5
        ' 초기값 복원
        Range("Purchase_Price").Value = originalPrice

        ' Goal Seek
        Range("Calculated_IRR").GoalSeek _
            Goal:=targets(i), _
            ChangingCell:=Range("Purchase_Price")

        ' 결과 저장
        Range("Result_Table").Offset(i, 0).Value = targets(i)
        Range("Result_Table").Offset(i, 1).Value = Range("Purchase_Price").Value
        Range("Result_Table").Offset(i, 2).Value = Range("Calculated_IRR").Value

        Debug.Print "Target IRR: " & Format(targets(i), "0%") & _
                    " -> Price: " & Format(Range("Purchase_Price").Value, "#,##0")
    Next i

    ' 원본 복원
    Range("Purchase_Price").Value = originalPrice
    Calculate

    MsgBox "Multiple Goal Seek 완료!"
End Sub
```

## 수동 Binary Search (Goal Seek 대안)

Goal Seek가 실패하거나 더 정밀한 제어가 필요할 때:

```vba
Sub Manual_GoalSeek()
    Dim target As Double
    Dim current As Double
    Dim low As Double, high As Double, mid As Double
    Dim i As Long

    target = Range("Target_IRR").Value
    low = 10000000      ' 최소 가격
    high = 200000000    ' 최대 가격

    For i = 1 To 50
        mid = (low + high) / 2

        Range("Purchase_Price").Value = mid
        Calculate
        current = Range("Calculated_IRR").Value

        ' 수렴 확인
        If Abs(current - target) < 0.0001 Then
            MsgBox "Found in " & i & " iterations!" & vbCrLf & _
                   "Price: " & Format(mid, "#,##0") & vbCrLf & _
                   "IRR: " & Format(current, "0.00%")
            Exit Sub
        End If

        ' 범위 조정 (IRR은 가격과 반비례)
        If current > target Then
            low = mid   ' IRR 높으면 가격 올림
        Else
            high = mid  ' IRR 낮으면 가격 내림
        End If
    Next i

    MsgBox "Max iterations reached"
End Sub
```

## 실전 예제: 종합 Goal Seek 도구

```vba
Sub Advanced_GoalSeek()
    Dim goalCell As Range
    Dim changeCell As Range
    Dim targetValue As Double
    Dim originalValue As Double
    Dim success As Boolean

    ' 사용자 입력 또는 Named Range에서 가져오기
    Set goalCell = Range("Goal_Cell")           ' IRR 등 결과 셀
    Set changeCell = Range("Change_Cell")       ' Price 등 입력 셀
    targetValue = Range("Target_Value").Value

    ' 원본 백업
    originalValue = changeCell.Value

    ' Goal Seek 시도
    On Error Resume Next
    goalCell.GoalSeek Goal:=targetValue, ChangingCell:=changeCell
    On Error GoTo 0

    Calculate

    ' 결과 검증
    If Abs(goalCell.Value - targetValue) < 0.001 Then
        success = True
        Range("GoalSeek_Status").Value = "SUCCESS"
        Range("GoalSeek_Result").Value = changeCell.Value
    Else
        ' Goal Seek 실패 시 Binary Search
        changeCell.Value = originalValue

        Dim low As Double, high As Double, mid As Double
        Dim i As Long

        low = originalValue * 0.5
        high = originalValue * 1.5

        For i = 1 To 100
            mid = (low + high) / 2
            changeCell.Value = mid
            Calculate

            If Abs(goalCell.Value - targetValue) < 0.0001 Then
                success = True
                Exit For
            End If

            ' 결과 셀이 목표보다 크면 (IRR 기준)
            If goalCell.Value > targetValue Then
                low = mid
            Else
                high = mid
            End If
        Next i

        If success Then
            Range("GoalSeek_Status").Value = "SUCCESS (Binary)"
            Range("GoalSeek_Result").Value = mid
        Else
            Range("GoalSeek_Status").Value = "FAILED"
            changeCell.Value = originalValue
        End If
    End If

    ' 결과 메시지
    If success Then
        MsgBox "Goal Seek 완료!" & vbCrLf & _
               "Target: " & targetValue & vbCrLf & _
               "Result: " & goalCell.Value & vbCrLf & _
               "Change Cell: " & Format(changeCell.Value, "#,##0")
    Else
        MsgBox "Goal Seek 실패" & vbCrLf & _
               "수동으로 확인하세요."
    End If
End Sub
```

## 실습

### 과제 1: 기본 Goal Seek

Target IRR 12%를 달성하는 Purchase Price를 찾는 매크로를 작성하세요.

```vba
Sub Exercise_GoalSeek()
    Range("Calculated_IRR").GoalSeek _
        Goal:=0.12, _
        ChangingCell:=Range("Purchase_Price")

    MsgBox "Price: " & Format(Range("Purchase_Price").Value, "#,##0")
End Sub
```

### 과제 2: Sensitivity + Goal Seek

Exit Cap Rate가 4%, 5%, 6%일 때 각각 IRR 15%를 달성하는 가격을 찾으세요.

## 핵심 정리

```vba
' 기본 Goal Seek
Range("결과셀").GoalSeek Goal:=목표값, ChangingCell:=Range("입력셀")

' Goal Seek 실패 시 Binary Search
Do
    mid = (low + high) / 2
    ' ...
    If result > target Then low = mid Else high = mid
Loop

' 항상 검증!
If Abs(result - target) < tolerance Then "성공"
```

## 다음 단계

[3.2 Convergence Loop →](./convergence)
