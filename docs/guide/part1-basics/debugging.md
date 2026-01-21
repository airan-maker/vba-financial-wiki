# 1.6 디버깅 기초

## 개념 이해

### 디버깅이란?

**디버깅**은 코드의 오류를 찾아 수정하는 과정입니다. VBA에서는 간단한 도구로도 효과적인 디버깅이 가능합니다.

### 실무에서 흔한 문제들

| 증상 | 원인 |
|------|------|
| 값이 안 바뀜 | `Calculate` 누락 |
| 무한루프 | 탈출 조건 오류 |
| 예상과 다른 결과 | 변수값 확인 필요 |
| 에러 팝업 | Named Range 오타 |

## MsgBox - 가장 간단한 디버깅

### 기본 사용

```vba
MsgBox "여기까지 실행됨"
```

### 변수값 확인

```vba
Sub Debug_With_MsgBox()
    Dim irr As Double
    irr = Range("Calculated_IRR").Value

    MsgBox "IRR 값: " & irr

    MsgBox "IRR 포맷: " & Format(irr, "0.00%")
End Sub
```

### Loop 안에서 확인

```vba
Sub Debug_Loop()
    Dim i As Long
    Dim gap As Double

    For i = 1 To 5
        Calculate
        gap = Abs(Range("Check").Value)

        MsgBox "Iteration " & i & ": gap = " & gap

    Next i
End Sub
```

::: warning 주의
Loop 안의 MsgBox는 반복 횟수만큼 클릭해야 합니다.
많은 반복에서는 `Debug.Print` 사용!
:::

## Debug.Print - 즉시 창 출력

### 즉시 창(Immediate Window) 열기

VBA 편집기에서: `Ctrl + G` 또는 보기 → 즉시 창

### 기본 사용

```vba
Sub Use_Debug_Print()
    Dim i As Long
    Dim irr As Double

    For i = 1 To 10
        Range("Input").Value = i * 1000000
        Calculate
        irr = Range("IRR").Value

        Debug.Print "i=" & i & ", IRR=" & Format(irr, "0.00%")
    Next i
End Sub
```

### 출력 예시

```
i=1, IRR=8.50%
i=2, IRR=10.23%
i=3, IRR=12.15%
...
```

### MsgBox vs Debug.Print

| 특징 | MsgBox | Debug.Print |
|------|--------|-------------|
| 클릭 필요 | ✅ 매번 | ❌ 불필요 |
| 대량 출력 | ❌ 비효율 | ✅ 적합 |
| 즉시 확인 | ✅ 눈에 띔 | ❌ 창 열어야 |
| 실행 중단 | ✅ 일시정지 | ❌ 계속 진행 |

## 중단점(Breakpoint) 사용

### 중단점 설정

1. 멈추고 싶은 줄 클릭
2. `F9` 또는 회색 여백 클릭
3. 빨간 점 표시됨

### 디버깅 진행

| 키 | 동작 |
|----|------|
| `F5` | 실행 / 계속 |
| `F8` | 한 줄씩 실행 |
| `F9` | 중단점 토글 |
| 마우스 올리기 | 변수값 확인 |

### 예시

```vba
Sub Debug_With_Breakpoint()
    Dim price As Double
    Dim irr As Double

    price = 70000000        ' ← 여기에 중단점

    Range("Price").Value = price
    Calculate

    irr = Range("IRR").Value  ' ← 마우스 올려서 값 확인

    MsgBox "Done"
End Sub
```

## 조사식 창(Watch Window)

### 열기

보기 → 조사식 창

### 변수 추가

1. 변수 우클릭 → 조사식 추가
2. 또는 조사식 창에서 직접 입력

### 활용

- 변수값 실시간 모니터링
- 조건 만족 시 자동 중단

## 에러 처리 (On Error)

### 에러 무시하고 계속

```vba
Sub Ignore_Errors()
    On Error Resume Next

    ' 에러 발생해도 다음 줄 실행
    Range("없는이름").Value = 100

    On Error GoTo 0  ' 에러 처리 해제
End Sub
```

### 에러 발생 시 특정 위치로

```vba
Sub Handle_Errors()
    On Error GoTo ErrorHandler

    Dim irr As Double
    irr = Range("Calculated_IRR").Value

    If irr = 0 Then Err.Raise 1001, , "IRR is zero!"

    MsgBox "IRR: " & Format(irr, "0.00%")
    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description
End Sub
```

## 실전 디버깅 체크리스트

### 1. 값이 안 바뀔 때

```vba
' ✅ Calculate 있는지 확인
Range("Input").Value = 100
Calculate                      ' ← 이거 빠졌나?
result = Range("Output").Value
```

### 2. Named Range 오류

```vba
' 이름이 맞는지 확인
On Error Resume Next
Debug.Print Range("Target_IRR").Value
If Err.Number <> 0 Then
    MsgBox "Named Range 'Target_IRR'가 없습니다!"
End If
On Error GoTo 0
```

### 3. Loop 문제 진단

```vba
Sub Debug_Loop_Issue()
    Dim i As Long
    Dim gap As Double

    i = 0

    Do
        i = i + 1
        Calculate
        gap = Abs(Range("Check").Value)

        ' 첫 10번만 출력
        If i <= 10 Then
            Debug.Print "i=" & i & ", gap=" & gap
        End If

        If gap < 0.0001 Then Exit Do
        If i > 200 Then
            Debug.Print "Max reached!"
            Exit Do
        End If
    Loop

    Debug.Print "Final: i=" & i & ", gap=" & gap
End Sub
```

### 4. 단계별 확인

```vba
Sub Step_By_Step_Debug()
    Dim price As Double
    Dim irr As Double

    price = Range("Purchase_Price").Value
    Debug.Print "1. Price read: " & price

    Range("Test_Input").Value = price * 1.1
    Debug.Print "2. Input written"

    Calculate
    Debug.Print "3. Calculated"

    irr = Range("Calculated_IRR").Value
    Debug.Print "4. IRR read: " & irr

    MsgBox "Complete"
End Sub
```

## 실습

### 과제 1: 디버깅 연습

아래 코드의 문제를 찾아 수정하세요:

```vba
Sub Buggy_Code()
    Dim i As Long
    Dim gap As Double

    ' 버그 1: i 초기화 누락
    ' 버그 2: Calculate 누락
    ' 버그 3: 탈출 조건 오류

    Do
        gap = Range("Gap_Cell").Value

        If gap > 0.0001 Then Exit Do  ' 버그: 부등호 방향

        i = i + 1
        If i > 100 Then Exit Do
    Loop

    MsgBox "Done in " & i & " iterations"
End Sub
```

수정된 코드:

```vba
Sub Fixed_Code()
    Dim i As Long
    Dim gap As Double

    i = 0  ' 수정 1: 초기화

    Do
        Calculate  ' 수정 2: Calculate 추가

        gap = Range("Gap_Cell").Value

        If gap < 0.0001 Then Exit Do  ' 수정 3: 부등호 방향

        i = i + 1
        If i > 100 Then Exit Do
    Loop

    MsgBox "Done in " & i & " iterations"
End Sub
```

### 과제 2: Debug.Print 활용

```vba
Sub Debug_Practice()
    Dim prices(1 To 5) As Double
    Dim i As Long

    prices(1) = 50000000
    prices(2) = 60000000
    prices(3) = 70000000
    prices(4) = 80000000
    prices(5) = 90000000

    For i = 1 To 5
        Range("Input_Price").Value = prices(i)
        Calculate

        ' TODO: Debug.Print로 가격과 IRR 출력
        Debug.Print "Price: " & prices(i) & _
                    " -> IRR: " & Format(Range("IRR").Value, "0.00%")
    Next i
End Sub
```

## 핵심 정리

```vba
' 메시지 박스
MsgBox "확인: " & 변수

' 즉시 창 출력 (Ctrl+G로 확인)
Debug.Print "값: " & 변수

' 중단점
F9로 설정/해제
F8로 한 줄씩 실행

' 에러 처리
On Error Resume Next  ' 에러 무시
On Error GoTo 0       ' 에러 처리 해제

' 디버깅 체크리스트
1. Calculate 있나?
2. Named Range 맞나?
3. Loop 탈출 조건 맞나?
4. 변수 초기화 했나?
```

## Part 1 완료! 🎉

축하합니다! VBA 기초를 모두 배웠습니다.

### 배운 내용 요약

1. **Sub/End Sub** - 매크로 구조
2. **Dim** - 변수 선언
3. **Range** - 셀 읽기/쓰기
4. **If/ElseIf** - 조건 분기
5. **Do Loop/For Next** - 반복
6. **MsgBox/Debug.Print** - 디버깅

## 다음 단계

[Part 2: Financial Modeling 개념 →](../part2-concepts/npv)
