---
layout: home

hero:
  name: "VBA Financial Modeling"
  text: "Excel 매크로로 배우는 금융 모델링"
  tagline: 남이 짜 놓은 매크로를 무섭지 않게 읽고, 직접 수정할 수 있는 실력까지
  image:
    src: /hero-image.svg
    alt: VBA Financial Modeling
  actions:
    - theme: brand
      text: 시작하기 →
      link: /guide/getting-started
    - theme: alt
      text: GitHub
      link: https://github.com/your-repo

features:
  - icon: 📘
    title: Part 1 - VBA 기초
    details: Sub, 변수, Range, If, Loop 등 매크로의 기본 문법을 체계적으로 학습합니다.
    link: /guide/part1-basics/what-is-macro
  - icon: 📗
    title: Part 2 - Financial Modeling 개념
    details: NPV, IRR, DSCR, LLCR 등 금융 모델링의 핵심 개념과 Excel 수식을 배웁니다.
    link: /guide/part2-concepts/npv
  - icon: 📙
    title: Part 3 - 핵심 매크로 패턴
    details: Goal Seek, Convergence, Debt Sculpting 등 실무에서 쓰는 매크로 패턴을 익힙니다.
    link: /guide/part3-patterns/goal-seek
  - icon: 📕
    title: Part 4 - 실전 프로젝트
    details: 부동산, 프로젝트 파이낸스, LBO 등 실제 모델을 처음부터 끝까지 구현합니다.
    link: /guide/part4-projects/real-estate
---

<style>
:root {
  --vp-home-hero-name-color: transparent;
  --vp-home-hero-name-background: -webkit-linear-gradient(120deg, #1a7f37 30%, #2ea043);
}

.dark {
  --vp-home-hero-name-background: -webkit-linear-gradient(120deg, #3fb950 30%, #56d364);
}
</style>

## 🎯 이 사이트의 목표

> **남이 짜 놓은 Finance 매크로를 무섭지 않게 읽고, 아주 조금이라도 고칠 수 있는 상태**

## 📍 학습 로드맵

```
[VBA 기초] → [FM 개념] → [매크로 패턴] → [실전 프로젝트]
    ↓            ↓            ↓              ↓
  2주차        4주차        6주차          8주차
```

## 🔥 빠르게 시작하기

가장 기본적인 Financial Model 매크로 예제입니다:

```vba
Sub Run_Model()
    Dim i As Long
    Dim gap As Double

    i = 0

    Do
        Calculate

        gap = Abs(Range("Calculated_IRR").Value _
                - Range("Target_IRR").Value)

        i = i + 1
        If i > 200 Then
            MsgBox "Stopped: too many loops"
            Exit Sub
        End If

    Loop While gap > 0.0001

    MsgBox "Done"
End Sub
```

이 코드가 이해되면, 모든 고급 로직의 문이 열립니다.

[시작하기 →](/guide/getting-started)
