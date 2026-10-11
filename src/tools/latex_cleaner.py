r"""
latex_cleaner.py
===============================================================================
功能：LaTeX 公式全量清洗工具，兼容 MathJax / KaTeX / texmath / latex2mathml 四引擎
适用场景：
  1. Markdown 转 Word 前的公式预处理（解决 pandoc 公式转换失败、公式降级为纯文本）
  2. latex2mathml 转换前的源码清洗，提升 MathML 转 OMML 的成功率
  3. 批量修复旧版 LaTeX 语法（旧式字体命令、旧分式、全角标点、Unicode 符号等）
-------------------------------------------------------------------------------
覆盖清洗规则（全部可独立开关）：
  1. 旧式开关字体命令替换：{\rm ...} → \mathrm{...} 系列
  2. 旧黑板粗体替换：\Bbb → \mathbb
  3. Plain TeX 旧分式原语替换：\over / \atop / \choose → \frac / \binom
  4. 旧根式语法替换：\root n \of x → \sqrt[n]{x}
  5. TeX 底层盒子原语替换：\hbox → \text
  6. 颜色命令清理（Word 原生公式不支持颜色）
  7. 公式内全角标点转半角
  8. Unicode 数学符号转标准 LaTeX 命令（数理化初高中+本科常用范围）
  9. 公式编号与引用清理
  10. 上下标附近冗余空格清理
-------------------------------------------------------------------------------
使用方式：
  ▶ Python 模块调用：from latex_cleaner import clean_latex, global_config, LatexCleanConfig
  ▶ 命令行工具：python latex_cleaner.py -t "公式文本" / -f 输入文件 [-o 输出文件]
===============================================================================
"""

import re
import argparse
from dataclasses import dataclass


@dataclass
class LatexCleanConfig:
    """
    LaTeX 清洗全局配置类
    所有布尔开关默认开启，可全局修改或单次调用单独传入
    True = 启用该规则，False = 跳过该规则
    """
    # 1. 旧式开关字体命令替换（{\rm ...} → \mathrm{...} 系列）
    enable_old_font: bool = True
    # 2. 旧黑板粗体 \Bbb → \mathbb
    enable_bbb_replace: bool = True
    # 3. Plain TeX 旧分式原语替换（\over / \atop / \choose）
    enable_old_fraction: bool = True
    # 4. 旧根式语法替换（\root n \of）
    enable_old_root: bool = True
    # 5. TeX 盒子原语替换（\hbox → \text）
    enable_hbox_replace: bool = True
    # 6. 颜色命令清理
    enable_color_remove: bool = True
    # 7. 公式内全角标点转半角
    enable_fullwidth_punct: bool = True
    # 8. Unicode 数学符号转标准 LaTeX
    enable_unicode_math: bool = True
    # 9. 公式编号与引用清理
    enable_label_remove: bool = True
    # 10. 上下标冗余空格清理
    enable_space_trim: bool = True


# ========== 全局默认配置实例 ==========
# 工程中直接修改此处属性即可全局生效，无需改动函数逻辑
# 使用示例：
#   global_config.enable_unicode_math = False  # 全局关闭 Unicode 符号转换
#   global_config.enable_color_remove = False  # 全局保留颜色命令
global_config = LatexCleanConfig()

r"""
【常用调用示例】
-------------------------------------------------------------------------------
1. 基础调用（使用全局配置）
    from latex_cleaner import clean_latex
    result = clean_latex(r"{\rm f}(x) = {1 \over x}，x∈(-∞，+∞)")

2. 单次调用自定义配置（不影响全局）
    from latex_cleaner import LatexCleanConfig, clean_latex
    cfg = LatexCleanConfig(
        enable_old_font=True,
        enable_unicode_math=False
    )
    result = clean_latex(r"{\rm f}(x) = x²", config=cfg)

3. 集成到 latex2mathml 转换链路
    import latex2mathml.converter
    from latex_cleaner import clean_latex
    latex_raw = r"{\rm f}(x) = {1 \over x}，x∈(-∞，+∞)"
    latex_clean = clean_latex(latex_raw)    # 先清洗
    mathml = latex2mathml.converter.convert(latex_clean)  # 再转换
-------------------------------------------------------------------------------
"""


def _build_unicode_map() -> dict:
    """
    构建 Unicode 数学符号 → 标准 LaTeX 命令的映射表
    范围：初中、高中、大学本科 数学/物理/化学 常用符号
    """
    return {
        # ===== 1. 基础运算与关系 =====
        '±': r'\pm', '∓': r'\mp',
        '×': r'\times', '÷': r'\div',
        '≠': r'\neq', '≈': r'\approx', '≡': r'\equiv',
        '≤': r'\le', '≥': r'\ge',
        '∝': r'\propto', '∞': r'\infty',

        # ===== 2. 核心希腊字母 =====
        'α': r'\alpha', 'β': r'\beta', 'γ': r'\gamma',
        'δ': r'\delta', 'θ': r'\theta', 'λ': r'\lambda',
        'μ': r'\mu', 'π': r'\pi', 'ρ': r'\rho',
        'σ': r'\sigma', 'φ': r'\varphi', 'ω': r'\omega',
        'Δ': r'\Delta', 'Σ': r'\Sigma', 'Ω': r'\Omega',

        # ===== 3. 集合与逻辑 =====
        '∅': r'\emptyset',
        '∈': r'\in', '∉': r'\notin',
        '⊂': r'\subset', '⊆': r'\subseteq', '⊃': r'\supset',
        '∪': r'\cup', '∩': r'\cap',
        '∀': r'\forall', '∃': r'\exists',
        '¬': r'\neg', '∧': r'\land', '∨': r'\lor',
        '⇒': r'\Rightarrow', '⇔': r'\Leftrightarrow',

        # ===== 4. 微积分与分析 =====
        '∑': r'\sum', '∏': r'\prod',
        '∫': r'\int', '∬': r'\iint', '∭': r'\iiint', '∮': r'\oint',
        '∂': r'\partial', '∇': r'\nabla',
        '′': r'\prime', '″': r'\doubleprime',

        # ===== 5. 几何与箭头 =====
        '°': r'^{\circ}',
        '∥': r'\parallel', '⊥': r'\perp',
        '⟨': r'\langle', '⟩': r'\rangle',
        '→': r'\rightarrow', '←': r'\leftarrow',
        '⟶': r'\longrightarrow', '↦': r'\mapsto',
        '↑': r'\uparrow', '↓': r'\downarrow',

        # ===== 6. 物理/化学专属 =====
        'ħ': r'\hbar',
        '⇌': r'\rightleftharpoons',
        '·': r'\cdot',

        # ===== 7. 上下标与辅助 =====
        '⁰': '^{0}', '¹': '^{1}', '²': '^{2}', '³': '^{3}',
        '⁴': '^{4}', '⁵': '^{5}', '⁶': '^{6}', '⁷': '^{7}',
        '⁸': '^{8}', '⁹': '^{9}', 'ⁿ': '^{n}',
        '₀': '_{0}', '₁': '_{1}', '₂': '_{2}', '₃': '_{3}',
        '₄': '_{4}', '₅': '_{5}', '₆': '_{6}', '₇': '_{7}',
        '₈': '_{8}', '₉': '_{9}',
        '…': r'\dots', '√': r'\sqrt',
    }


def clean_latex(tex: str, config: LatexCleanConfig = None) -> str:
    """
    全量清洗 LaTeX 公式源码
    ---------------------------------------------------------------------------
    :param tex: 原始 LaTeX 公式文本
    :param config: 单次调用的配置对象；不传则使用全局 global_config
    :return: 清洗后的标准 LaTeX 文本，兼容主流公式引擎
    """
    cfg = config if config is not None else global_config
    unicode_map = _build_unicode_map()

    # 1. 旧式开关字体命令替换
    if cfg.enable_old_font:
        tex = re.sub(r'\{\s*\\rm\s+([^}]+)\}', r'\\mathrm{\1}', tex)
        tex = re.sub(r'\{\s*\\bf\s+([^}]+)\}', r'\\mathbf{\1}', tex)
        tex = re.sub(r'\{\s*\\it\s+([^}]+)\}', r'\\mathit{\1}', tex)
        tex = re.sub(r'\{\s*\\sf\s+([^}]+)\}', r'\\mathsf{\1}', tex)
        tex = re.sub(r'\{\s*\\tt\s+([^}]+)\}', r'\\mathtt{\1}', tex)
        # 移除空的 {\rm{ }} 这类无效写法
        tex = re.sub(r'\{\s*\\rm\s*\{\s*\}\s*\}', '', tex)
        tex = re.sub(r'\{\s*\\bf\s*\{\s*\}\s*\}', '', tex)

    # 2. 旧黑板粗体替换
    if cfg.enable_bbb_replace:
        tex = re.sub(r'\\Bbb\b', r'\\mathbb', tex)

    # 3. Plain TeX 旧分式原语替换
    if cfg.enable_old_fraction:
        tex = re.sub(r'\{([^{}]+)\\over([^{}]+)\}', r'\\frac{\1}{\2}', tex)
        tex = re.sub(r'\{([^{}]+)\\atop([^{}]+)\}', r'\\binom{\1}{\2}', tex)
        tex = re.sub(r'\{([^{}]+)\\choose([^{}]+)\}', r'\\binom{\1}{\2}', tex)

    # 4. 旧根式语法替换
    if cfg.enable_old_root:
        tex = re.sub(r'\\root\s*(\d+)\s*\\of\s*\{', r'\\sqrt[\1]{', tex)

    # 5. TeX 盒子原语替换
    if cfg.enable_hbox_replace:
        tex = re.sub(r'\\hbox\s*\{', r'\\text{', tex)

    # 6. 颜色命令清理
    if cfg.enable_color_remove:
        tex = re.sub(r'\\color\s*\{\s*\w+\s*\}', '', tex)
        tex = re.sub(r'\\textcolor\s*\{\s*\w+\s*\}\s*\{([^}]+)\}', r'\1', tex)
        tex = re.sub(r'\\colorbox\s*\{\s*\w+\s*\}\s*\{([^}]+)\}', r'\1', tex)

    # 7. 全角标点转半角
    if cfg.enable_fullwidth_punct:
        tex = (tex
               .replace('，', ',')
               .replace('。', '.')
               .replace('；', ';')
               .replace('：', ':'))

    # 8. Unicode 数学符号转标准 LaTeX
    if cfg.enable_unicode_math:
        # 一次性正则替换：命令型结果（如 \in）后若紧跟 ASCII 字母，
        # 必须补空格分隔，否则 \inR 会被 TeX 当作未定义命令
        uni_pat = re.compile('|'.join(re.escape(ch) for ch in unicode_map))

        def _uni_sub(m):
            cmd = unicode_map[m.group(0)]
            nxt = m.string[m.end():m.end() + 1]
            if re.search(r'\\[a-zA-Z]+$', cmd) and nxt.isascii() and nxt.isalpha():
                cmd += ' '
            return cmd

        tex = uni_pat.sub(_uni_sub, tex)

    # 9. 公式编号与引用清理
    if cfg.enable_label_remove:
        tex = re.sub(r'\\label\s*\{[^}]+\}', '', tex)
        tex = re.sub(r'\\eqref\s*\{[^}]+\}', '', tex)

    # 10. 上下标冗余空格清理
    if cfg.enable_space_trim:
        tex = re.sub(r'\s*\^\s*\{', '^{', tex)
        tex = re.sub(r'\s*_\s*\{', '_{', tex)
        tex = re.sub(r'([a-zA-Z])\s+\^', r'\1^', tex)
        tex = re.sub(r'([a-zA-Z])\s+_', r'\1_', tex)

    return tex


def main():
    r"""
    命令行入口
    ---------------------------------------------------------------------------
    用法示例：
      # 直接清洗文本并打印结果
      python latex_cleaner.py -t "{\rm f}(x) = {1 \over x}，∞"

      # 清洗文件并输出到新文件
      python latex_cleaner.py -f input.md -o cleaned.md

      # 清洗文件并打印到控制台
      python latex_cleaner.py -f input.tex
    """
    parser = argparse.ArgumentParser(
        description='LaTeX 公式全量清洗工具（数理化初高中+本科精选符号版）'
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument('-t', '--text', help='直接输入 LaTeX 公式文本')
    group.add_argument('-f', '--file', help='输入 LaTeX / Markdown 文件路径')
    parser.add_argument('-o', '--output', help='输出文件路径；不指定则打印到控制台')
    args = parser.parse_args()

    if args.text:
        result = clean_latex(args.text)
    else:
        with open(args.file, 'r', encoding='utf-8') as f:
            content = f.read()
        result = clean_latex(content)

    if args.output:
        with open(args.output, 'w', encoding='utf-8') as f:
            f.write(result)
    else:
        print(result)


if __name__ == '__main__':
    main()
