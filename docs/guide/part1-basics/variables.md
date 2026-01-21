# 1.2 변수와 데이터 타입

## 개념 이해

### 변수(Variable)란?

**변수**는 값을 담는 상자입니다. 이름을 붙여서 나중에 다시 사용할 수 있습니다.

```vba
Dim price As Double     ' price라는 상자 만들기
price = 70000000        ' 상자에 7천만 넣기
```

### 왜 변수를 쓰는가?

```vba
' ❌ 변수 없이
Range("A1").Value = Range("B1").Value * 1.1 + Range("C1").Value * 0.9

' ✅ 변수 사용
Dim revenue As Double
Dim cost As Double

revenue = Range("B1").Value
cost = Range("C1").Value
Range("A1").Value = revenue * 1.1 + cost * 0.9
```

변수를 쓰면:
- 코드가 읽기 쉬워짐
- 디버깅이 쉬워짐
- 같은 값을 여러 번 사용할 때 효율적

## 변수 선언 (Dim)

### 기본 문법

```vba
Dim 변수이름 As 데이터타입
```

### 주요 데이터 타입

| 타입 | 용도 | 예시 |
|------|------|------|
| `Long` | 정수 (반복 횟수, 카운터) | `Dim i As Long` |
| `Double` | 소수점 숫자 (금액, IRR, 비율) | `Dim irr As Double` |
| `String` | 텍스트 | `Dim name As String` |
| `Boolean` | 참/거짓 | `Dim isValid As Boolean` |
| `Date` | 날짜 | `Dim startDate As Date` |

::: tip 실무에서는
**Long + Double**만 알면 90% 커버됩니다.
:::

## 변수에 값 넣기

### 숫자

```vba
Dim price As Double
price = 70000000

Dim count As Long
count = 10
```

### 셀에서 읽어오기

```vba
Dim irr As Double
irr = Range("Calculated_IRR").Value
```

### 계산 결과 저장

```vba
Dim gap As Double
gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)
```

## Named Range와 함께 사용

### 추천 패턴

```vba
' ✅ Named Range 사용 (추천)
Dim targetIRR As Double
targetIRR = Range("Target_IRR").Value

' ❌ 셀 주소 직접 사용 (비추천)
targetIRR = Range("B5").Value
```

::: warning 왜 Named Range인가?
- 행/열 추가해도 깨지지 않음
- 코드 읽기가 쉬움
- 실수 방지
:::

## 여러 변수 선언

### 한 줄에 하나씩 (추천)

```vba
Dim price As Double
Dim irr As Double
Dim count As Long
```

### 한 줄에 여러 개

```vba
Dim price As Double, irr As Double, count As Long
```

::: tip
한 줄에 하나씩 선언하는 게 가독성이 좋습니다.
:::

## 실전 예제

### Financial Model 변수들

```vba
Sub Calculate_Returns()
    ' 입력값
    Dim purchasePrice As Double
    Dim exitPrice As Double
    Dim holdingPeriod As Long

    ' 계산값
    Dim totalReturn As Double
    Dim annualReturn As Double

    ' 셀에서 읽기
    purchasePrice = Range("Purchase_Price").Value
    exitPrice = Range("Exit_Price").Value
    holdingPeriod = Range("Holding_Period").Value

    ' 계산
    totalReturn = (exitPrice - purchasePrice) / purchasePrice
    annualReturn = totalReturn / holdingPeriod

    ' 결과 출력
    MsgBox "연평균 수익률: " & Format(annualReturn, "0.00%")
End Sub
```

## 변수 이름 규칙

### 좋은 이름

```vba
Dim purchasePrice As Double    ' ✅ 의미 명확
Dim targetIRR As Double        ' ✅ 의미 명확
Dim loopCounter As Long        ' ✅ 의미 명확
```

### 나쁜 이름

```vba
Dim x As Double      ' ❌ 의미 불명
Dim temp As Double   ' ❌ 임시? 뭐가 임시?
Dim a1 As Double     ' ❌ 셀 주소 같음
```

### 명명 규칙

| 규칙 | 예시 |
|------|------|
| camelCase | `purchasePrice`, `targetIRR` |
| 의미 있는 이름 | `debtService`, `cashFlow` |
| 약어는 대문자 | `IRR`, `NPV`, `DSCR` |

## 실습

### 과제: IRR Gap 계산기

```vba
Sub Check_IRR_Gap()
    Dim calculatedIRR As Double
    Dim targetIRR As Double
    Dim gap As Double

    ' TODO: 셀에서 값 읽어오기
    calculatedIRR = Range("Calculated_IRR").Value
    targetIRR = Range("Target_IRR").Value

    ' TODO: Gap 계산 (절댓값)
    gap = Abs(calculatedIRR - targetIRR)

    ' 결과 출력
    MsgBox "IRR Gap: " & Format(gap, "0.00%")
End Sub
```

## 핵심 정리

```vba
' 1. 선언
Dim 변수명 As 타입

' 2. 주요 타입
Long    ' 정수 (카운터, 반복)
Double  ' 실수 (금액, 비율)

' 3. 값 할당
변수명 = 값
변수명 = Range("이름").Value

' 4. 계산
결과 = 변수1 + 변수2
```

## 다음 단계

[1.3 Range로 셀 다루기 →](./range)
