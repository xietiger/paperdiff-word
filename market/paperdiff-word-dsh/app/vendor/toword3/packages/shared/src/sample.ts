/**
 * 内置示例文稿。
 *
 * 放在 shared 而不是 web/md 里，是因为**小程序也要用它**：
 * 小程序没有构建步骤、import 不了这个包，只能由服务端经
 * `GET /api/render/presets` 下发（见 server/src/routes/render.ts）。
 * 留在 web/md 下就得在小程序里抄一份，两边迟早不一致。
 *
 * 内容特意覆盖了排版链路上最容易出问题的几处：多级标题、行内与独立公式、
 * 带对齐的表格、代码块、有序列表、引用、以及 aligned 多行公式环境。
 */
export const SAMPLE = `# 一元二次方程的求解

## 1 问题背景

在工程计算中，形如 $ax^2 + bx + c = 0\\ (a \\neq 0)$ 的方程反复出现。
本节给出它的闭式解，并讨论判别式的三种情形。

### 1.1 求根公式

对方程两边配方，可得

$$
x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}
$$

其中 $\\Delta = b^2 - 4ac$ 称为判别式。当 $\\Delta > 0$ 时方程有两个不等实根。

### 1.2 判别式的三种情形

表：判别式取值与根的性质对照

| 判别式 $\\Delta$ | 根的个数 | 根的性质 | 示例 |
|:---|:---:|:---:|---:|
| $\\Delta > 0$ | 2 | 两个不等实根 | $x^2 - 3x + 2 = 0$ |
| $\\Delta = 0$ | 1 | 两个相等实根 | $x^2 - 2x + 1 = 0$ |
| $\\Delta < 0$ | 0 | 一对共轭复根 | $x^2 + 1 = 0$ |

## 2 数值实现

实现时要注意 $b$ 与 $\\sqrt{\\Delta}$ 符号相同的那一支会发生**相消误差**，应改用等价形式：

$$
x_1 = \\frac{-b - \\operatorname{sign}(b)\\sqrt{\\Delta}}{2a}, \\qquad x_2 = \\frac{c}{a x_1}
$$

参考实现如下：

\`\`\`python
import math

def solve(a, b, c):
    d = b * b - 4 * a * c
    if d < 0:
        return []
    q = -(b + math.copysign(math.sqrt(d), b)) / 2
    return [q / a, c / q] if q else [0.0]
\`\`\`

要点：

1. 先判断 $\\Delta$ 的符号，再决定走实数还是复数分支
2. 用 \`copysign\` 规避相消误差
3. 当 $q = 0$ 时单独处理退化情形

> 数值稳定性优先于公式的形式美观。一个数学上等价的变形，
> 在浮点运算下可能相差好几个有效数字。

## 3 矩阵形式的推广

对于矩阵方程 $A\\mathbf{x} = \\mathbf{b}$，其解可写作

$$
\\begin{aligned}
\\mathbf{x} &= A^{-1}\\mathbf{b} \\\\
&= \\frac{1}{\\det A} \\operatorname{adj}(A)\\, \\mathbf{b}
\\end{aligned}
$$

当 $A$ 为 $2 \\times 2$ 矩阵时，$\\operatorname{adj}(A) = \\begin{pmatrix} d & -b \\\\ -c & a \\end{pmatrix}$。
`;

/** 英文版示例：网页切到英文时「载入示例」用它（内容与上面一一对应） */
export const SAMPLE_EN = `# Solving Quadratic Equations

## 1 Background

Equations of the form $ax^2 + bx + c = 0\\ (a \\neq 0)$ come up again and again in engineering.
This section gives their closed-form solution and discusses the three cases of the discriminant.

### 1.1 The quadratic formula

Completing the square on both sides gives

$$
x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}
$$

where $\\Delta = b^2 - 4ac$ is called the discriminant. When $\\Delta > 0$ the equation has two distinct real roots.

### 1.2 Three cases of the discriminant

Table: Discriminant values and the nature of the roots

| Discriminant $\\Delta$ | Number of roots | Nature | Example |
|:---|:---:|:---:|---:|
| $\\Delta > 0$ | 2 | Two distinct real roots | $x^2 - 3x + 2 = 0$ |
| $\\Delta = 0$ | 1 | One repeated real root | $x^2 - 2x + 1 = 0$ |
| $\\Delta < 0$ | 0 | A pair of complex conjugates | $x^2 + 1 = 0$ |

## 2 Numerical implementation

In practice, the branch where $b$ and $\\sqrt{\\Delta}$ have the same sign suffers from **catastrophic cancellation**, so use the equivalent form:

$$
x_1 = \\frac{-b - \\operatorname{sign}(b)\\sqrt{\\Delta}}{2a}, \\qquad x_2 = \\frac{c}{a x_1}
$$

A reference implementation:

\`\`\`python
import math

def solve(a, b, c):
    d = b * b - 4 * a * c
    if d < 0:
        return []
    q = -(b + math.copysign(math.sqrt(d), b)) / 2
    return [q / a, c / q] if q else [0.0]
\`\`\`

Key points:

1. Check the sign of $\\Delta$ first, then choose the real or complex branch
2. Use \`copysign\` to avoid cancellation
3. Handle the degenerate case $q = 0$ separately

> Numerical stability matters more than a pretty formula. Two mathematically equivalent forms
> can differ by several significant digits in floating-point arithmetic.

## 3 Generalizing to matrices

For the matrix equation $A\\mathbf{x} = \\mathbf{b}$, the solution can be written as

$$
\\begin{aligned}
\\mathbf{x} &= A^{-1}\\mathbf{b} \\\\
&= \\frac{1}{\\det A} \\operatorname{adj}(A)\\, \\mathbf{b}
\\end{aligned}
$$

When $A$ is a $2 \\times 2$ matrix, $\\operatorname{adj}(A) = \\begin{pmatrix} d & -b \\\\ -c & a \\end{pmatrix}$.
`;
