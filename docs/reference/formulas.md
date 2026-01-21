# 수식 모음

## 가치평가

### NPV (순현재가치)

```excel
=NPV(할인율, 현금흐름) + 초기투자
```

```vba
npv = Application.WorksheetFunction.NPV(rate, Range("CFs")) + initialInvestment
```

### IRR (내부수익률)

```excel
=IRR(현금흐름, [추정값])
```

```vba
irr = Application.WorksheetFunction.IRR(Range("CFs"))
```

### XIRR / XNPV (날짜 기반)

```excel
=XIRR(현금흐름, 날짜, [추정값])
=XNPV(할인율, 현금흐름, 날짜)
```

```vba
xirr = Application.WorksheetFunction.XIrr(Range("CFs"), Range("Dates"))
xnpv = Application.WorksheetFunction.XNpv(rate, Range("CFs"), Range("Dates"))
```

## Coverage Ratios

### DSCR (부채상환비율)

$$DSCR = \frac{CFADS}{Debt\ Service}$$

```excel
=CFADS / (원금 + 이자)
```

### LLCR (Loan Life Coverage Ratio)

$$LLCR = \frac{NPV(CFADS) + DSRA}{Outstanding\ Debt}$$

```excel
=(NPV(할인율, 남은기간CFADS) + DSRA) / 미상환원금
```

### PLCR (Project Life Coverage Ratio)

$$PLCR = \frac{NPV(전체CFADS) + DSRA}{Outstanding\ Debt}$$

## 부채 계산

### PMT (원리금균등)

```excel
=PMT(이자율, 기간, 원금)
```

### IPMT / PPMT (이자/원금)

```excel
=IPMT(이자율, 기간번호, 총기간, 원금)
=PPMT(이자율, 기간번호, 총기간, 원금)
```

### Debt Balance

$$Balance_t = Balance_{t-1} - Principal_t$$

## 부동산

### Cap Rate

$$Cap\ Rate = \frac{NOI}{Value}$$

### Value (NOI 기반)

$$Value = \frac{NOI}{Cap\ Rate}$$

### Cash-on-Cash Return

$$CoC = \frac{Annual\ Cash\ Flow}{Equity\ Invested}$$

### Equity Multiple (MoIC)

$$Multiple = \frac{Total\ Distributions}{Equity\ Invested}$$

## 통계

### 평균 / 표준편차

```excel
=AVERAGE(범위)
=STDEV(범위)
```

### 백분위

```excel
=PERCENTILE(범위, 백분위)
```

## VBA 수학 함수

| 함수 | 설명 |
|------|------|
| `Abs(x)` | 절댓값 |
| `Round(x, n)` | 반올림 |
| `Int(x)` | 정수 (내림) |
| `Sqr(x)` | 제곱근 |
| `Log(x)` | 자연로그 |
| `Exp(x)` | e^x |

## 날짜 함수

```vba
' 날짜 차이
days = DateDiff("d", startDate, endDate)

' 날짜 더하기
newDate = DateAdd("m", 6, startDate)  ' 6개월 후
```

## 형식 지정

```vba
Format(0.1523, "0.00%")      ' "15.23%"
Format(1000000, "#,##0")     ' "1,000,000"
Format(1.5, "0.00x")         ' "1.50x"
```
