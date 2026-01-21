# 3.3 Debt Sculpting

## 개념 이해

### Debt Sculpting이란?

**Debt Sculpting**은 각 기간의 현금흐름(CFADS)에 맞춰 원금 상환 스케줄을 설계하는 기법입니다.

$$Debt\ Service_t = \frac{CFADS_t}{Target\ DSCR}$$

### 왜 사용하는가?

| 일반 상환 | Debt Sculpting |
|-----------|----------------|
| 매기 동일 원금 | CFADS에 비례 |
| DSCR 변동 큼 | DSCR 일정 유지 |
| 초기 부담 큼 | 현금흐름 최적화 |

### Project Finance에서의 활용

- 수익이 낮은 초기: 원금 상환 적게
- 수익이 높은 후기: 원금 상환 많이
- **결과: 일정한 DSCR 유지**

## 기본 공식

```
Debt Service = CFADS / Target DSCR
Principal = Debt Service - Interest
Interest = Outstanding Balance × Interest Rate
```

## VBA 매크로

### 기본: DSCR 기반 Sculpting

```vba
Sub Basic_Debt_Sculpting()
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim cfads As Double
    Dim debtService As Double

    periods = Range("Debt_Periods").Value
    targetDSCR = Range("Target_DSCR").Value

    For period = 1 To periods
        cfads = Range("CFADS_Row").Offset(0, period).Value
        debtService = cfads / targetDSCR

        Range("Debt_Service_Row").Offset(0, period).Value = debtService
    Next period

    Calculate

    MsgBox "Debt Sculpting 완료!" & vbCrLf & _
           "Target DSCR: " & Format(targetDSCR, "0.00x")
End Sub
```

### 원금/이자 분리

```vba
Sub Sculpt_With_Interest()
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim cfads As Double
    Dim balance As Double
    Dim interest As Double
    Dim principal As Double
    Dim debtService As Double

    periods = Range("Debt_Periods").Value
    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    balance = Range("Initial_Debt").Value

    For period = 1 To periods
        cfads = Range("CFADS_Row").Offset(0, period).Value

        ' 목표 Debt Service
        debtService = cfads / targetDSCR

        ' 이자
        interest = balance * interestRate

        ' 원금 = DS - 이자
        principal = debtService - interest

        ' 음수 방지
        If principal < 0 Then principal = 0
        If principal > balance Then principal = balance

        ' 결과 저장
        Range("Interest_Row").Offset(0, period).Value = interest
        Range("Principal_Row").Offset(0, period).Value = principal
        Range("DS_Row").Offset(0, period).Value = interest + principal

        ' 잔액 업데이트
        balance = balance - principal
        Range("Balance_Row").Offset(0, period).Value = balance
    Next period

    Calculate

    MsgBox "Sculpting Complete!" & vbCrLf & _
           "Remaining Balance: " & Format(balance, "#,##0")
End Sub
```

### 반복 Sculpting (순환참조 포함)

이자가 CFADS에 영향을 주는 경우:

```vba
Sub Iterative_Sculpting()
    Dim iteration As Long
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim maxGap As Double
    Dim prevDS() As Double
    Dim currDS As Double
    Dim tolerance As Double

    periods = Range("Debt_Periods").Value
    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    tolerance = 100  ' 100원 이내

    ReDim prevDS(1 To periods)

    ' 초기값
    For period = 1 To periods
        prevDS(period) = 0
    Next period

    For iteration = 1 To 50
        Dim balance As Double
        balance = Range("Initial_Debt").Value

        maxGap = 0

        For period = 1 To periods
            Dim cfads As Double
            Dim interest As Double
            Dim principal As Double

            Calculate
            cfads = Range("CFADS_Row").Offset(0, period).Value
            currDS = cfads / targetDSCR

            interest = balance * interestRate
            principal = currDS - interest

            If principal < 0 Then principal = 0
            If principal > balance Then principal = balance

            Range("Interest_Row").Offset(0, period).Value = interest
            Range("Principal_Row").Offset(0, period).Value = principal

            ' Gap 확인
            If Abs(currDS - prevDS(period)) > maxGap Then
                maxGap = Abs(currDS - prevDS(period))
            End If

            prevDS(period) = currDS
            balance = balance - principal
        Next period

        If maxGap < tolerance Then
            MsgBox "Converged in " & iteration & " iterations!" & vbCrLf & _
                   "Max Gap: " & Format(maxGap, "#,##0")
            Exit Sub
        End If
    Next iteration

    MsgBox "Warning: Max iterations reached"
End Sub
```

### Balloon Payment 포함

마지막에 잔액 일시 상환:

```vba
Sub Sculpt_With_Balloon()
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim balance As Double
    Dim cfads As Double
    Dim interest As Double
    Dim principal As Double
    Dim balloonPeriod As Long

    periods = Range("Debt_Periods").Value
    balloonPeriod = Range("Balloon_Period").Value
    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    balance = Range("Initial_Debt").Value

    For period = 1 To periods
        cfads = Range("CFADS_Row").Offset(0, period).Value
        interest = balance * interestRate

        If period = balloonPeriod Then
            ' Balloon: 잔액 전액 상환
            principal = balance
        Else
            ' 일반: DSCR 기반
            principal = (cfads / targetDSCR) - interest
            If principal < 0 Then principal = 0
            If principal > balance Then principal = balance
        End If

        Range("Interest_Row").Offset(0, period).Value = interest
        Range("Principal_Row").Offset(0, period).Value = principal

        balance = balance - principal
        Range("Balance_Row").Offset(0, period).Value = balance
    Next period

    Calculate
    MsgBox "Sculpting with Balloon Complete!"
End Sub
```

## 실전 예제: 완전한 Debt Sculpting 모듈

```vba
Sub Complete_Debt_Sculpting()
    Dim period As Long
    Dim periods As Long
    Dim targetDSCR As Double
    Dim interestRate As Double
    Dim balance As Double
    Dim totalPrincipal As Double
    Dim initialDebt As Double
    Dim minDSCR As Double
    Dim actualDSCR As Double

    ' 입력값
    periods = Range("Debt_Periods").Value
    targetDSCR = Range("Target_DSCR").Value
    interestRate = Range("Interest_Rate").Value
    initialDebt = Range("Initial_Debt").Value

    ' 초기화
    balance = initialDebt
    totalPrincipal = 0
    minDSCR = 999

    Application.ScreenUpdating = False

    For period = 1 To periods
        Dim cfads As Double
        Dim interest As Double
        Dim principal As Double
        Dim debtService As Double

        Calculate
        cfads = Range("CFADS_Row").Offset(0, period).Value

        ' 이자
        interest = balance * interestRate

        ' 원금 (DSCR 기반)
        debtService = cfads / targetDSCR
        principal = debtService - interest

        ' 제약 조건
        If principal < 0 Then
            principal = 0
            debtService = interest
        End If

        If principal > balance Then
            principal = balance
            debtService = principal + interest
        End If

        ' 결과 저장
        Range("Interest_Row").Offset(0, period).Value = interest
        Range("Principal_Row").Offset(0, period).Value = principal
        Range("DS_Row").Offset(0, period).Value = debtService
        Range("Balance_Row").Offset(0, period).Value = balance - principal

        ' DSCR 계산
        If debtService > 0 Then
            actualDSCR = cfads / debtService
            Range("DSCR_Row").Offset(0, period).Value = actualDSCR
            If actualDSCR < minDSCR Then minDSCR = actualDSCR
        End If

        ' 잔액 업데이트
        totalPrincipal = totalPrincipal + principal
        balance = balance - principal
    Next period

    Application.ScreenUpdating = True
    Calculate

    ' 결과 요약
    Range("Total_Principal_Repaid").Value = totalPrincipal
    Range("Remaining_Balance").Value = balance
    Range("Min_DSCR_Result").Value = minDSCR

    MsgBox "=== Debt Sculpting Complete ===" & vbCrLf & vbCrLf & _
           "Initial Debt: " & Format(initialDebt, "#,##0") & vbCrLf & _
           "Total Repaid: " & Format(totalPrincipal, "#,##0") & vbCrLf & _
           "Remaining: " & Format(balance, "#,##0") & vbCrLf & _
           "Min DSCR: " & Format(minDSCR, "0.00x")
End Sub
```

## 실습

### 과제: 기본 Sculpting

다음 CFADS로 DSCR 1.3x 기준 원금 스케줄을 작성하세요:

| 연도 | CFADS |
|------|-------|
| 1 | 10,000 |
| 2 | 12,000 |
| 3 | 15,000 |
| 4 | 18,000 |
| 5 | 20,000 |

## 핵심 정리

```vba
' Debt Sculpting 공식
Debt Service = CFADS / Target DSCR
Principal = Debt Service - Interest
Interest = Balance × Rate

' 기본 루프
For period = 1 To periods
    DS = CFADS(period) / targetDSCR
    Interest = Balance × Rate
    Principal = DS - Interest
    Balance = Balance - Principal
Next

' 제약 조건
If Principal < 0 Then Principal = 0
If Principal > Balance Then Principal = Balance
```

## 다음 단계

[3.4 Sensitivity Table →](./sensitivity)
