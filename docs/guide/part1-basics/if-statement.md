# 1.4 조건문 (If)

## 개념 이해

### 조건문이란?

**조건문**은 "만약 ~라면" 특정 코드를 실행하는 구조입니다.

```vba
If IRR > 0.15 Then
    MsgBox "Target 달성!"
End If
```

### Financial Modeling에서의 활용

| 상황 | 조건 | 동작 |
|------|------|------|
| IRR 체크 | IRR > Target | "달성" 표시 |
| DSCR 검증 | DSCR < 1.3 | 경고 메시지 |
| 수렴 확인 | Gap < 0.0001 | Loop 종료 |
| 에러 방지 | 값 = 0 | 매크로 중단 |

## 기본 형태

### If ... Then ... End If

```vba
If 조건 Then
    ' 조건이 참일 때 실행
End If
```

### 예시

```vba
Sub Check_IRR()
    Dim irr As Double
    irr = Range("Calculated_IRR").Value

    If irr > 0.15 Then
        MsgBox "IRR이 15%를 초과했습니다!"
    End If
End Sub
```

## If ... Else

### 문법

```vba
If 조건 Then
    ' 조건이 참일 때
Else
    ' 조건이 거짓일 때
End If
```

### 예시

```vba
Sub Check_Target()
    Dim irr As Double
    Dim target As Double

    irr = Range("Calculated_IRR").Value
    target = Range("Target_IRR").Value

    If irr >= target Then
        Range("Result").Value = "PASS"
    Else
        Range("Result").Value = "FAIL"
    End If
End Sub
```

## ElseIf - 여러 조건 (실무에서 가장 많이 씀)

### 문법

```vba
If 조건1 Then
    ' 조건1이 참
ElseIf 조건2 Then
    ' 조건2가 참
ElseIf 조건3 Then
    ' 조건3이 참
Else
    ' 모두 거짓
End If
```

### 실전 예시: 증분값 결정

```vba
Sub Set_Increment()
    Dim gap As Double
    Dim increment As Double

    gap = Abs(Range("Calculated_IRR").Value - Range("Target_IRR").Value)

    If gap > 0.02 Then
        increment = 1000000      ' Gap 크면 100만 단위
    ElseIf gap > 0.005 Then
        increment = 100000       ' Gap 중간이면 10만 단위
    Else
        increment = 10000        ' Gap 작으면 1만 단위
    End If

    Range("Price_Increment").Value = increment
End Sub
```

## 비교 연산자

| 연산자 | 의미 | 예시 |
|--------|------|------|
| `=` | 같다 | `If x = 0 Then` |
| `<>` | 다르다 | `If x <> 0 Then` |
| `>` | 크다 | `If irr > 0.15 Then` |
| `<` | 작다 | `If dscr < 1.3 Then` |
| `>=` | 크거나 같다 | `If irr >= target Then` |
| `<=` | 작거나 같다 | `If gap <= 0.0001 Then` |

## 논리 연산자

### And - 둘 다 참

```vba
If irr > 0.12 And dscr > 1.3 Then
    MsgBox "투자 적합"
End If
```

### Or - 하나라도 참

```vba
If irr < 0.1 Or dscr < 1.2 Then
    MsgBox "경고: 기준 미달"
End If
```

### Not - 부정

```vba
If Not (irr > 0.15) Then
    MsgBox "목표 미달성"
End If
```

## 에러 방지 패턴

### 0으로 나누기 방지

```vba
Sub Safe_Division()
    Dim revenue As Double
    Dim cost As Double
    Dim margin As Double

    revenue = Range("Revenue").Value
    cost = Range("Cost").Value

    If revenue = 0 Then
        MsgBox "Revenue가 0입니다!"
        Exit Sub    ' 매크로 종료
    End If

    margin = (revenue - cost) / revenue
    Range("Margin").Value = margin
End Sub
```

### 값 검증

```vba
Sub Validate_Input()
    Dim irr As Double
    irr = Range("Calculated_IRR").Value

    ' IRR이 비정상적인 경우 중단
    If irr = 0 Then
        MsgBox "IRR이 0입니다. 모델을 확인하세요."
        Exit Sub
    End If

    If irr > 1 Then  ' 100% 초과
        MsgBox "IRR이 비정상적으로 높습니다: " & Format(irr, "0.0%")
        Exit Sub
    End If

    ' 정상 처리 계속
    MsgBox "IRR 검증 통과: " & Format(irr, "0.00%")
End Sub
```

## 한 줄 If문

간단한 경우 한 줄로 작성 가능:

```vba
If gap < 0.0001 Then Exit Do

If irr > target Then Range("Status").Value = "PASS"
```

::: tip
복잡한 로직은 여러 줄로 쓰는 게 가독성이 좋습니다.
:::

## 실전 예제: IRR 수렴 체크

```vba
Sub Check_Convergence()
    Dim calcIRR As Double
    Dim targetIRR As Double
    Dim gap As Double
    Dim tolerance As Double

    calcIRR = Range("Calculated_IRR").Value
    targetIRR = Range("Target_IRR").Value
    tolerance = 0.0001  ' 0.01%

    gap = Abs(calcIRR - targetIRR)

    If gap <= tolerance Then
        Range("Status").Value = "Converged"
        Range("Status").Interior.Color = RGB(144, 238, 144)  ' 연두색
    ElseIf gap <= 0.01 Then
        Range("Status").Value = "Close"
        Range("Status").Interior.Color = RGB(255, 255, 150)  ' 노란색
    Else
        Range("Status").Value = "Not Converged"
        Range("Status").Interior.Color = RGB(255, 150, 150)  ' 분홍색
    End If

    MsgBox "Gap: " & Format(gap, "0.0000%")
End Sub
```

## 실습

### 과제 1: DSCR 체크

```vba
Sub Check_DSCR()
    Dim dscr As Double
    dscr = Range("Min_DSCR").Value

    ' TODO: DSCR이 1.3 미만이면 "FAIL", 이상이면 "PASS" 출력
    If dscr < 1.3 Then
        MsgBox "FAIL - DSCR: " & Format(dscr, "0.00x")
    Else
        MsgBox "PASS - DSCR: " & Format(dscr, "0.00x")
    End If
End Sub
```

### 과제 2: 등급 판정

IRR에 따라 등급 부여:
- 20% 이상: A
- 15% 이상: B
- 10% 이상: C
- 10% 미만: D

```vba
Sub Rate_Investment()
    Dim irr As Double
    Dim grade As String

    irr = Range("Calculated_IRR").Value

    ' TODO: ElseIf로 등급 판정
    If irr >= 0.2 Then
        grade = "A"
    ElseIf irr >= 0.15 Then
        grade = "B"
    ElseIf irr >= 0.1 Then
        grade = "C"
    Else
        grade = "D"
    End If

    Range("Grade").Value = grade
End Sub
```

## 핵심 정리

```vba
' 기본
If 조건 Then
    실행문
End If

' Else
If 조건 Then
    참일 때
Else
    거짓일 때
End If

' ElseIf (여러 조건)
If 조건1 Then
    ...
ElseIf 조건2 Then
    ...
Else
    ...
End If

' 에러 방지
If 값 = 0 Then Exit Sub

' 비교: =, <>, >, <, >=, <=
' 논리: And, Or, Not
```

## 다음 단계

[1.5 반복문 (Loop) →](./loops)
