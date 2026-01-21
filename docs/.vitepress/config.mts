import { defineConfig } from 'vitepress'
import mathjax3 from 'markdown-it-mathjax3'

const customElements = [
  'mjx-container',
  'mjx-assistive-mml',
  'math',
  'maction',
  'maligngroup',
  'malignmark',
  'menclose',
  'merror',
  'mfenced',
  'mfrac',
  'mi',
  'mlongdiv',
  'mmultiscripts',
  'mn',
  'mo',
  'mover',
  'mpadded',
  'mphantom',
  'mroot',
  'mrow',
  'ms',
  'mscarries',
  'mscarry',
  'msgroup',
  'mstack',
  'msline',
  'mspace',
  'msqrt',
  'msrow',
  'mstyle',
  'msub',
  'msup',
  'msubsup',
  'mtable',
  'mtd',
  'mtext',
  'mtr',
  'munder',
  'munderover',
  'semantics',
  'annotation',
  'annotation-xml'
]

export default defineConfig({
  title: "VBA Financial Modeling",
  description: "Excel 매크로로 배우는 Financial Modeling 완벽 가이드",
  lang: 'ko-KR',

  markdown: {
    config: (md) => {
      md.use(mathjax3)
    }
  },

  vue: {
    template: {
      compilerOptions: {
        isCustomElement: (tag) => customElements.includes(tag)
      }
    }
  },

  head: [
    ['link', { rel: 'icon', href: '/favicon.ico' }]
  ],

  themeConfig: {
    logo: '/logo.svg',

    nav: [
      { text: '홈', link: '/' },
      { text: '가이드', link: '/guide/getting-started' },
      { text: 'Reference', link: '/reference/formulas' },
      { text: 'GitHub', link: 'https://github.com/airan-maker/vba-financial-wiki' }
    ],

    sidebar: {
      '/guide/': [
        {
          text: '시작하기',
          items: [
            { text: '소개', link: '/guide/getting-started' },
            { text: '환경 설정', link: '/guide/setup' },
            { text: '로드맵', link: '/guide/roadmap' }
          ]
        },
        {
          text: 'Part 1: VBA 기초',
          collapsed: false,
          items: [
            { text: '1.1 매크로란?', link: '/guide/part1-basics/what-is-macro' },
            { text: '1.2 변수와 데이터 타입', link: '/guide/part1-basics/variables' },
            { text: '1.3 Range로 셀 다루기', link: '/guide/part1-basics/range' },
            { text: '1.4 조건문 (If)', link: '/guide/part1-basics/if-statement' },
            { text: '1.5 반복문 (Loop)', link: '/guide/part1-basics/loops' },
            { text: '1.6 디버깅 기초', link: '/guide/part1-basics/debugging' }
          ]
        },
        {
          text: 'Part 2: Financial Modeling 개념',
          collapsed: false,
          items: [
            { text: '2.1 NPV (순현재가치)', link: '/guide/part2-concepts/npv' },
            { text: '2.2 IRR (내부수익률)', link: '/guide/part2-concepts/irr' },
            { text: '2.3 XIRR / XNPV', link: '/guide/part2-concepts/xirr-xnpv' },
            { text: '2.4 DSCR (부채상환비율)', link: '/guide/part2-concepts/dscr' },
            { text: '2.5 LLCR / PLCR', link: '/guide/part2-concepts/llcr-plcr' },
            { text: '2.6 Circular Reference', link: '/guide/part2-concepts/circular-reference' }
          ]
        },
        {
          text: 'Part 3: 핵심 매크로 패턴',
          collapsed: false,
          items: [
            { text: '3.1 Goal Seek 자동화', link: '/guide/part3-patterns/goal-seek' },
            { text: '3.2 Convergence Loop', link: '/guide/part3-patterns/convergence' },
            { text: '3.3 Debt Sculpting', link: '/guide/part3-patterns/debt-sculpting' },
            { text: '3.4 Sensitivity Table', link: '/guide/part3-patterns/sensitivity' },
            { text: '3.5 Solver 자동화', link: '/guide/part3-patterns/solver' }
          ]
        },
        {
          text: 'Part 4: 실전 프로젝트',
          collapsed: false,
          items: [
            { text: '4.1 부동산 투자 모델', link: '/guide/part4-projects/real-estate' },
            { text: '4.2 프로젝트 파이낸스', link: '/guide/part4-projects/project-finance' },
            { text: '4.3 LBO 모델', link: '/guide/part4-projects/lbo' },
            { text: '4.4 포트폴리오 최적화', link: '/guide/part4-projects/portfolio' }
          ]
        }
      ],
      '/reference/': [
        {
          text: 'Reference',
          items: [
            { text: '수식 모음', link: '/reference/formulas' },
            { text: 'VBA 코드 라이브러리', link: '/reference/code-library' },
            { text: '용어 사전', link: '/reference/glossary' }
          ]
        }
      ]
    },

    socialLinks: [
      { icon: 'github', link: 'https://github.com/airan-maker/vba-financial-wiki' }
    ],

    footer: {
      message: 'VBA Financial Modeling Wiki',
      copyright: 'Copyright © 2025'
    },

    search: {
      provider: 'local',
      options: {
        translations: {
          button: {
            buttonText: '검색',
            buttonAriaLabel: '검색'
          },
          modal: {
            noResultsText: '검색 결과 없음',
            resetButtonTitle: '초기화',
            footer: {
              selectText: '선택',
              navigateText: '이동'
            }
          }
        }
      }
    },

    outline: {
      label: '목차',
      level: [2, 3]
    },

    docFooter: {
      prev: '이전',
      next: '다음'
    },

    lastUpdated: {
      text: '최종 수정'
    }
  }
})
