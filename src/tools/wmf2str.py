import random
from typing import Union
from io import BytesIO

def mock_wmf_to_dollar_formula(wmf_data: Union[bytes, BytesIO]) -> str:
    """
    接收wmf图像字节 / BytesIO对象，随机返回被$$包裹的模拟公式字符串
    :param wmf_data: wmf二进制bytes，或者BytesIO实例（函数内部不解析wmf真实内容，仅做入参接收）
    :return: $$xxx$$ 格式字符串
    """
    sample_formulas = [
        r"E = mc^2",
        r"\int_{0}^{\pi} \sin x \, dx",
        r"\sum_{i=1}^{n} x_i",
        r"\frac{-b\pm\sqrt{b^2-4ac}}{2a}",
        r"\lim_{x \to 0} \frac{\sin x}{x}",
        r"x^2 + y^2 = r^2",
        r"\nabla \cdot \vec{E} = \frac{\rho}{\varepsilon_0}",
        r"A = \begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}"
    ]
    selected = random.choice(sample_formulas)
    return f"$${selected}$$"


# ---------- 示例调用 ----------
if __name__ == "__main__":
    # 模拟传入wmf字节，实际使用传入读取出来的preview.wmf bytes
    fake_wmf_bytes = b"dummy wmf binary content"
    res = mock_wmf_to_dollar_formula(fake_wmf_bytes)
    print(res)

    # BytesIO 调用示例
    from io import BytesIO
    bio = BytesIO(fake_wmf_bytes)
    res2 = mock_wmf_to_dollar_formula(bio)
    print(res2)
