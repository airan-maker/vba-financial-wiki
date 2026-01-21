# 1.3 Range로 셀 다루기

## 개념 이해

### Range란?

`Range`는 Excel 셀을 VBA에서 다루는 객체입니다. 셀에서 값을 읽거나, 셀에 값을 쓸 때 사용합니다.

```vba
Range("A1").Value = 100        ' A1 셀에 100 쓰기
Dim x As Double
x = Range("B2").Value          ' B2 셀 값 읽기
```

## 셀 지정 방법

### 방법 1: 셀 주소

```vba
Range("A1").Value = 100
Range("B2:D5").Value = 0       ' 범위
```

### 방법 2: Named Range (강력 추천)

```vba
Range("Purchase_Price").Value = 70000000
Range("Target_IRR").Value = 0.15
```

::: tip Named Range가 필수인 이유
| 상황 | 셀 주소 | Named Range |
|------|---------|-------------|
| 행 삽입 | ❌ 깨짐 | ✅ 유지 |
| 코드 가독성 | ❌ `Range("B15")` ? | ✅ `Range("Target_IRR")` |
| 실수 방지 | ❌ 오타 찾기 어려움 | ✅ 명확 |
:::

### Named Range 만들기

1. 셀 선택
2. 이름 상자(수식 입력줄 왼쪽)에 이름 입력
3. Enter

또는: 수식 → 이름 관리자

## 셀 값 읽기 (Read)

### 기본 읽기

```vba
Dim irr As Double
irr = Range("Calculated_IRR").Value
```

### 변수에 저장 후 사용

```vba
Sub Check_Model()
    Dim calcIRR As Double
    Dim targetIRR As Double
    Dim gap As Double

    ' 셀에서 읽기
    calcIRR = Range("Calculated_IRR").Value
    targetIRR = Range("Target_IRR").Value

    ' 계산
    gap = Abs(calcIRR - targetIRR)

    MsgBox "Gap: " & Format(gap, "0.00%")
End Sub
```

## 셀 값 쓰기 (Write)

### 기본 쓰기

```vba
Range("Purchase_Price").Value = 75000000
```

### 계산 결과 쓰기

```vba
Dim result As Double
result = 100 * 1.15
Range("Output_Cell").Value = result
```

### 여러 셀에 쓰기

```vba
' 범위 전체에 같은 값
Range("A1:A10").Value = 0

' 배열로 쓰기
Range("A1:C1").Value = Array(100, 200, 300)
```

## Calculate - 수식 다시 계산

### 왜 필요한가?

VBA로 셀 값을 바꾸면, 의존하는 수식이 바로 업데이트되지 않을 수 있습니다.

```vba
Range("Input").Value = 100
Calculate                    ' 수식 재계산 강제 실행
result = Range("Output").Value
```

::: warning 이거 빠지면
"왜 값이 안 변하지?" 현상 발생!

Loop 안에서는 **거의 항상** `Calculate` 필요
:::

### 사용 예시

```vba
Sub Iterate_Model()
    Dim i As Long

    For i = 1 To 10
        Range("Input_Price").Value = 50000000 + i * 1000000
        Calculate    ' ← 이거 없으면 IRR이 안 바뀜
        Debug.Print Range("Calculated_IRR").Value
    Next i
End Sub
```

## 실전 패턴

### 패턴 1: 읽고 → 계산 → 쓰기

```vba
Sub Adjust_Price()
    Dim currentPrice As Double
    Dim newPrice As Double

    ' 읽기
    currentPrice = Range("Purchase_Price").Value

    ' 계산
    newPrice = currentPrice * 1.05  ' 5% 인상

    ' 쓰기
    Range("Purchase_Price").Value = newPrice

    ' 재계산
    Calculate

    MsgBox "새 IRR: " & Format(Range("Calculated_IRR").Value, "0.00%")
End Sub
```

### 패턴 2: 조건부 업데이트

```vba
Sub Check_And_Update()
    Dim irr As Double

    Calculate
    irr = Range("Calculated_IRR").Value

    If irr < 0.1 Then
        Range("Status").Value = "Below Target"
    Else
        Range("Status").Value = "OK"
    End If
End Sub
```

## Offset - 상대 위치 참조

### 기본 문법

```vba
Range("A1").Offset(행, 열).Value
```

- `Offset(1, 0)` → 한 행 아래
- `Offset(0, 1)` → 한 열 오른쪽
- `Offset(-1, 0)` → 한 행 위

### 사용 예시

```vba
Sub Fill_Prices()
    Dim i As Long

    For i = 0 To 9
        Range("Price_Start").Offset(i, 0).Value = 50000000 + i * 1000000
    Next i
End Sub
```

## Cells - 숫자로 셀 지정

### 기본 문법

```vba
Cells(행번호, 열번호).Value
```

### 사용 예시

```vba
Cells(1, 1).Value = 100    ' A1
Cells(2, 3).Value = 200    ' C2

' 반복문과 함께
For i = 1 To 10
    Cells(i, 1).Value = i * 100
Next i
```

## 실습

### 과제 1: Named Range 연습

1. Excel에서 다음 Named Range 생성:
   - `Input_Price` (입력 가격)
   - `Output_IRR` (계산된 IRR)

2. 아래 매크로 완성:

```vba
Sub Test_Range()
    ' Input_Price에 80,000,000 쓰기
    Range("Input_Price").Value = 80000000

    ' 재계산
    Calculate

    ' Output_IRR 읽어서 메시지 박스로 출력
    MsgBox "IRR: " & Range("Output_IRR").Value
End Sub
```

### 과제 2: Offset 연습

```vba
Sub Fill_Schedule()
    Dim i As Long

    For i = 0 To 11  ' 12개월
        ' Month_Start 셀부터 아래로 월별 금액 채우기
        Range("Month_Start").Offset(i, 0).Value = (i + 1) * 1000000
    Next i
End Sub
```

## 핵심 정리

```vba
' 읽기
변수 = Range("이름").Value

' 쓰기
Range("이름").Value = 값

' 재계산 (중요!)
Calculate

' 상대 위치
Range("이름").Offset(행, 열).Value

' 숫자로 지정
Cells(행, 열).Value
```

## 다음 단계

[1.4 조건문 (If) →](./if-statement)
