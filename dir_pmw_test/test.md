---
title: Title 标题
subtitle: Subtitle 副标题
author: Author 作者
data: Date 日期
toc: true
toc-title: "Contents"

tableTitle: "Table S"
figureTitle: "Figure S"

tblPrefix:
  - "Table S"
  - "Table S"
figPrefix:
  - "Figure S"
  - "Figure S"
---



# 1.0 正文写法 {#sec:1}

## 1.1 标题2

### 1.1.1 标题3

#### 1.1.1.1 标题4

##### 1.1.1.1.1 标题5



::: pagebreak
:::



## 引用

一段文字，一段文字[@kuhneCP2KElectronicStructure2020]，一段文字[@vandevondeleQuickstepFastAccurate2005]。

多次文献引用：[@kuhneCP2KElectronicStructure2020;@vandevondeleQuickstepFastAccurate2005]

多次图表引用：**Figure S[-@fig:1]-S[-@fig:1]**， **Table S[-@tbl:1]-S[-@tbl:1]**



## 文字样式

下标写法：CeO~2~

下标写法，使用反斜杆转译@：Zn~1~\@CeO~2-x~

上标写法：1.5×10^-3^

斜体：E *E*

加粗：E **E**

加粗斜体：E ***E***



## 识别中英文字符问题

字符：[ΔE]{custom-style="EngSymbol"} 样式没问题，但是不能把delta显示为英文字符，后续用宏一键替换delta；

左右是空格就能识别为英文字符

左右有空格： ΔE

左没空格：ΔE

还是用宏一键替换，存在遗漏：Δ*E* ，*ΔE*



## 换行符和分页符以及下一页分节符

换行符：

::: linebreak
:::



分页符：

::: pagebreak
:::



下一页分节符

::: sectionbreak
:::



下面是横向纸张，所有横向内容使用 :::landscape 和 ::: 包裹在里面


:::landscape

## 横向纸张

换行符：

::: linebreak
:::



分页符：

::: pagebreak
:::



下一页分节符

::: sectionbreak
:::

:::





# 2.0 数学公式写法 {#sec:2}

一段文字, 如[@eq:1], 如[@eq:2],

一段文字一段文字一段文字: $\int_{0}^{1} x dx = \left[ \frac{1}{2}x^2 \right]_{0}^{1} = \frac{1}{2}$

一段文字一段文字一段文字

$$ e^x = \sum_{n=0}^\infty \frac{x^n}{n!} = \lim_{n\rightarrow\infty} (1+x/n)^n
$$ {#eq:1}

$$ e^x = \sum_{n=0}^\infty \frac{x^n}{n!} = \lim_{n\rightarrow\infty} (1+x/n)^n
$$ {#eq:2}



# 3.0 图片写法 {#sec:3}

一段文字一段文字一段文字, 如[@fig:1]

![图注文字](./dir_pmw_test/LTG-元素周期表.svg){#fig:1}



# 4.0 表格写法 {#sec:4}

一段文字一段文字一段文字，如[@tbl:1]

:表格文字 {#tbl:1}

| 标题1 | 标题2 |
| - | - |
| a | b |
| c | d |


