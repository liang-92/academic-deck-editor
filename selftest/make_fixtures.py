"""生成自测夹具：三篇模拟论文（综述型、实验型、理论型）、模板与 case.json。

夹具是合成文本，数字与图表均为构造值，仅用于验证流水线与异常分支，
不代表任何真实论文数据。生成物放在 selftest/_fixtures/，不随包提交。

用法：
    python selftest/make_fixtures.py --out selftest/_fixtures
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

import pymupdf
from pptx import Presentation
from pptx.util import Inches, Pt

W, H = 595, 842
MARGIN = 56
BODY_SIZE = 10.5
HEAD_SIZE = 14


class Builder:
    def __init__(self, path):
        self.doc = pymupdf.open()
        self.page = None
        self.y = 0.0
        self.path = path
        self.new_page()

    def new_page(self):
        self.page = self.doc.new_page(width=W, height=H)
        self.y = MARGIN

    def _advance(self, used, gap=5):
        self.y += used + gap
        if self.y > H - MARGIN - 40:
            self.new_page()

    def title(self, text):
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, text, fontname="china-ss", fontsize=18, align=1)
        self._advance(used, 8)

    def author(self, text):
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, text, fontname="china-ss", fontsize=9.5, align=1)
        self._advance(used, 10)

    def heading(self, text):
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, text, fontname="china-ss", fontsize=HEAD_SIZE)
        self._advance(used, 6)

    def para(self, text):
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, text, fontname="china-ss", fontsize=BODY_SIZE)
        self._advance(used, 6)

    def fig(self, caption, values, labels=None):
        left, right = MARGIN + 60, W - MARGIN - 40
        top = self.y + 8
        height = 110
        axis_y = top + height
        self.page.draw_line((left, top - 4), (left, axis_y), color=(0.2, 0.2, 0.2), width=0.8)
        self.page.draw_line((left, axis_y), (right, axis_y), color=(0.2, 0.2, 0.2), width=0.8)
        n = len(values)
        bar_w = (right - left) / (n * 1.6)
        vmax = max(values) or 1
        for i, v in enumerate(values):
            x = left + (i + 0.5) * (right - left) / n - bar_w / 2
            h = (v / vmax) * (height - 14)
            rect = pymupdf.Rect(x, axis_y - h, x + bar_w, axis_y)
            self.page.draw_rect(rect, color=(0.15, 0.35, 0.55), fill=(0.30, 0.55, 0.75), width=0.6)
            self.page.insert_text((x + 1, axis_y + 9), str(v), fontname="helv", fontsize=6.5)
            if labels and i < len(labels):
                self.page.insert_text((x + 1, axis_y + 18), labels[i], fontname="china-ss", fontsize=6)
        self.y = axis_y + 22
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, caption, fontname="china-ss", fontsize=8.5)
        self.y = self.y + used + 10

    def table(self, caption, rows):
        rect = pymupdf.Rect(MARGIN, self.y, W - MARGIN, H - MARGIN)
        used = rect.height - self.page.insert_textbox(rect, caption, fontname="china-ss", fontsize=8.5)
        self.y += used + 3
        row_h = 16
        col_w = (W - 2 * MARGIN) / len(rows[0])
        for r, row in enumerate(rows):
            top = self.y + r * row_h
            self.page.draw_line((MARGIN, top), (W - MARGIN, top), color=(0.4, 0.4, 0.4), width=0.5)
            for c, cell in enumerate(row):
                self.page.insert_text((MARGIN + c * col_w + 4, top + 11), str(cell), fontname="china-ss", fontsize=8)
        bottom = self.y + len(rows) * row_h
        self.page.draw_line((MARGIN, bottom), (W - MARGIN, bottom), color=(0.4, 0.4, 0.4), width=0.5)
        for c in range(len(rows[0]) + 1):
            x = MARGIN + c * col_w
            self.page.draw_line((x, self.y), (x, bottom), color=(0.4, 0.4, 0.4), width=0.5)
        self.y = bottom + 12

    def eq(self, formula, number):
        """公式排成矢量文本，右侧给编号。"""
        rect = pymupdf.Rect(MARGIN + 40, self.y, W - MARGIN - 40, self.y + 22)
        self.page.insert_textbox(rect, formula, fontname="hebo", fontsize=10.5, align=1)
        self.page.insert_text((W - MARGIN - 26, self.y + 14), "(%s)" % number, fontname="helv", fontsize=9)
        self.y += 28

    def eq_image(self, formula, number):
        """公式以位图形式嵌入，用于验证“公式为图片”分支。"""
        tmp = pymupdf.open()
        page = tmp.new_page(width=320, height=60)
        page.insert_textbox(pymupdf.Rect(10, 18, 300, 50), formula, fontname="hebo", fontsize=13, align=1)
        pix = page.get_pixmap(dpi=220, clip=pymupdf.Rect(0, 0, 320, 60))
        png = pix.tobytes("png")
        self.page.insert_image(pymupdf.Rect(MARGIN + 60, self.y, W - MARGIN - 60, self.y + 30), stream=png)
        self.page.insert_text((W - MARGIN - 26, self.y + 20), "(%s)" % number, fontname="helv", fontsize=9)
        self.y += 38

    def save(self):
        self.doc.save(str(self.path))
        self.doc.close()


def paper_experimental(path):
    b = Builder(path)
    b.title("纳米 TiO₂/生物炭复合材料的制备及其光催化降解性能")
    b.author("王某某，李某某，张某某（某某大学 环境科学与工程学院）")
    b.heading("摘要")
    b.para(
        "针对水中四环素残留难以深度去除的问题，本文以秸秆生物炭为载体，采用溶胶-凝胶法制备纳米 TiO₂/生物炭复合材料。"
        "表征结果显示复合材料比表面积达 512 m²/g，禁带宽度降至 2.85 eV。在投加量 0.5 g/L、初始浓度 20 mg/L、"
        "氙灯功率 300 W 条件下，120 min 内四环素降解率为 98.6%，较纯 TiO₂ 提高 31.2 个百分点。"
        "自由基捕获实验表明超氧自由基为主要活性物种，贡献率为 62.4%。经 3 次循环使用后降解率仍保持在 91.3%，"
        "说明材料具有良好的稳定性。"
    )
    b.heading("1 引言")
    b.para(
        "抗生素在水环境中的残留已引起广泛关注。四环素类抗生素因结构稳定、半衰期长，常规生物处理去除率通常低于 40%。"
        "光催化氧化可在常温常压下矿化有机污染物，但粉末 TiO₂ 存在易团聚、回收困难、可见光利用率低等缺陷。"
        "生物炭具有多孔结构与丰富表面官能团，可作为载体抑制颗粒团聚并提供吸附富集作用。"
        "本文的目标是构建可重复使用的复合光催化剂，并量化其在实际水质条件下的活性与稳定性。"
    )
    b.heading("2 材料与方法")
    b.para(
        "2.1 材料与仪器。钛酸四丁酯、无水乙醇、四环素盐酸盐均为分析纯。秸秆生物炭于 500 ℃ 限氧热解 2 h 制得。"
        "X 射线衍射仪型号 D8 Advance，比表面积分析仪型号 ASAP 2460，紫外可见漫反射光谱仪型号 UV-2600。"
    )
    b.para(
        "2.2 复合材料制备。将生物炭超声分散于无水乙醇中 30 min，缓慢滴加钛酸四丁酯，控制水解速率后于 80 ℃ 回流 4 h，"
        "产物经 105 ℃ 干燥 12 h，于 400 ℃ 煅烧 2 h 得到复合材料，标记为 TB-400。纯 TiO₂ 以相同工艺不加生物炭制备。"
    )
    b.para(
        "2.3 光催化实验。反应器为 500 mL 夹套式石英反应器，光源为 300 W 氙灯，光强 100 mW/cm²。"
        "暗吸附平衡 30 min 后开始计时，每隔 20 min 取样 3 mL，经 0.22 μm 滤膜过滤后用高效液相色谱测定残留浓度。"
        "降解率按 (C₀ − Cₜ)/C₀ × 100% 计算，所有实验平行 3 次。"
    )
    b.fig("图1 复合材料制备流程与表征方案示意", [1, 2, 3, 4], ["分散", "水解", "回流", "煅烧"])
    b.heading("3 结果与讨论")
    b.para(
        "3.1 结构表征。XRD 图谱中 25.3° 处出现锐钛矿特征衍射峰，未观察到金红石相。复合材料比表面积为 512 m²/g，"
        "是纯 TiO₂ 的 6.8 倍。紫外可见漫反射结果表明吸收边红移至 435 nm，对应禁带宽度 2.85 eV。"
    )
    b.table(
        "表1 不同样品的比表面积、孔容与禁带宽度",
        [
            ["样品", "比表面积 (m²/g)", "孔容 (cm³/g)", "禁带宽度 (eV)"],
            ["纯 TiO₂", "75", "0.18", "3.20"],
            ["TB-300", "388", "0.26", "2.96"],
            ["TB-400", "512", "0.31", "2.85"],
            ["TB-500", "463", "0.29", "2.88"],
        ],
    )
    b.para(
        "3.2 降解性能。投加量从 0.2 g/L 增至 0.5 g/L 时，降解率由 71.5% 升至 98.6%；继续增至 0.8 g/L，降解率反而降至 94.2%，"
        "原因是过高浊度削弱了光穿透。初始 pH 为 5.6 时活性最佳，与四环素分子形态及表面电荷有关。"
    )
    b.fig("图2 不同催化剂投加量下四环素的降解率变化", [71, 83, 91, 99, 94], ["0.2", "0.3", "0.4", "0.5", "0.8"])
    b.para(
        "3.3 活性物种与稳定性。加入对苯醌后降解率下降至 36.2%，说明超氧自由基贡献率为 62.4%；"
        "加入异丙醇与 EDTA-2Na 的抑制幅度分别为 18.7% 与 11.5%。3 次循环后降解率为 91.3%，"
        "ICP-MS 测得钛溶出量低于 0.05 mg/L。"
    )
    b.fig("图3 复合材料三次循环使用的降解率与钛溶出量", [98, 95, 91], ["第1次", "第2次", "第3次"])
    b.heading("4 结论")
    b.para(
        "本文制备的纳米 TiO₂/生物炭复合材料在 120 min 内对四环素的降解率达到 98.6%，较纯 TiO₂ 提高 31.2 个百分点。"
        "材料经 3 次循环仍保持 91.3% 的活性，钛溶出量低于 0.05 mg/L。"
        "主要活性物种为超氧自由基，贡献率 62.4%。后续需在中试规模与实际水体基质中验证长期稳定性。"
    )
    b.heading("参考文献")
    b.para("[1] 示例文献一，环境科学学报，2023，43(5)：112-120。 [2] 示例文献二，Applied Catalysis B，2022，305：121-130。")
    b.save()


def paper_review(path):
    b = Builder(path)
    b.title("微生物细胞工厂合成天然产物的研究进展")
    b.author("张某某（某某大学 生物工程学院）")
    b.heading("摘要")
    b.para(
        "天然产物是药物与香料的重要来源，但植物提取受限于资源与季节。微生物细胞工厂以可再生碳源为底物，"
        "为天然产物供给提供了替代路线。本文梳理了底盘细胞改造、途径模块优化与动态调控三个层面的进展，"
        "统计了 2018 年至 2025 年间报道的 46 条合成途径，其中 27 条在摇瓶水平产量超过 1 g/L。"
        "分析表明，限速步骤识别与前体供给平衡仍是产量提升的主要瓶颈，约 68% 的案例需要多轮代谢重排。"
        "文章最后讨论了自动化设计-构建-测试-学习循环对研发周期的压缩作用。"
    )
    b.heading("1 引言")
    b.para(
        "萜类、生物碱与聚酮构成了天然产物的主要骨架类型。传统获取方式依赖植物种植与化学半合成，"
        "受气候与区域资源约束明显。合成生物学通过重构代谢网络，使微生物成为可放大的生产平台。"
        "然而异源途径的表达负担、中间产物毒性以及辅因子失衡，常导致产量停留在毫克级。"
        "本文按“底盘-途径-调控”三层框架综述近年进展，并给出可复用的工程策略清单。"
    )
    b.heading("2 底盘细胞改造")
    b.para(
        "大肠杆菌与酿酒酵母是使用最广泛的两类底盘。前者生长快、遗传操作成熟，适合表达细菌来源的聚酮合酶；"
        "后者具备完整的细胞器系统，更适合表达植物来源的细胞色素 P450。"
        "常见改造包括敲除竞争支路、增强前体供给、降低蛋白酶活性。"
        "以甲羟戊酸途径为例，过表达 tHMG1 与 ERG20 可使前体通量提高 3.5 倍。"
    )
    b.fig("图1 底盘改造与途径模块化的三层技术路线示意", [3, 4, 5, 6], ["底盘", "途径", "调控", "放大"])
    b.table(
        "表1 代表性天然产物在微生物底盘中的产量",
        [
            ["产物", "底盘", "产量", "年份"],
            ["青蒿酸", "酿酒酵母", "25 g/L", "2021"],
            ["柚皮素", "大肠杆菌", "1.2 g/L", "2022"],
            ["紫杉醇前体", "酿酒酵母", "0.8 g/L", "2023"],
            ["人参皂苷 CK", "酿酒酵母", "4.6 g/L", "2024"],
        ],
    )
    b.heading("3 途径模块优化")
    b.para(
        "途径模块化的核心是把长途径拆成可独立测试的单元。启动子库、RBS 库与质粒拷贝数的组合可覆盖约 3 个数量级的表达区间。"
        "在番茄红素案例中，通过调节 crtE、crtI、crtB 三个基因的相对表达强度，产量从 0.3 g/L 提升至 2.1 g/L。"
        "代谢流分析显示，IPP 与 DMAPP 的供给比例失衡是主要限制因素。"
    )
    b.para(
        "动态调控为中间产物毒性问题提供了新解法。以群体感应为基础的自我诱导回路，可在菌体生长进入稳定期后启动产物合成，"
        "使细胞生长与产物积累解耦。文献报道该策略可将产量提高 1.8 倍，同时避免早期代谢负担。"
    )
    b.fig("图2 不同启动子强度组合下的番茄红素产量分布", [0.3, 0.9, 1.5, 2.1], ["低", "中低", "中高", "高"])
    b.heading("4 挑战与展望")
    b.para(
        "当前瓶颈集中在三方面：限速步骤的快速识别、辅因子与前体的供需平衡、以及放大过程中的传质限制。"
        "自动化设计-构建-测试-学习循环可将单轮构建周期从 3 周压缩至 5 天，但高质量数据积累仍是前提。"
        "未来需要建立跨实验室可比的标准表征流程，使产量数据可复现、可比较。"
    )
    b.heading("5 结论")
    b.para(
        "微生物细胞工厂已在多个天然产物上实现克级以上产量，46 条报道途径中有 27 条超过 1 g/L。"
        "底盘改造、途径模块化与动态调控构成可复用的工程框架，但限速步骤识别与放大传质仍是主要瓶颈。"
    )
    b.heading("参考文献")
    b.para("[1] 示例综述一，生物工程学报，2024，40(2)：301-315。 [2] 示例综述二，Nature Biotechnology，2023，41：860-872。")
    b.save()


def paper_theory(path):
    b = Builder(path)
    b.title("基于谱聚类的多尺度社区发现算法及其收敛性分析")
    b.author("李某某（某某大学 数学与统计学院）")
    b.heading("摘要")
    b.para(
        "社区发现问题在社交网络与生物网络中具有广泛应用。本文提出一种多尺度谱聚类算法 MSC，"
        "通过在不同分辨率参数下重构拉普拉斯矩阵，实现层次化社区划分。"
        "理论上证明了算法在分辨率参数趋于零时的收敛性，给出收敛速率为 O(1/k²)，其中 k 为迭代步数。"
        "在 5 个公开数据集上，MSC 的模块度平均比 Louvain 高 0.032，运行时间约为谱聚类基线的 1.4 倍。"
        "实验表明算法对初始划分不敏感，10 次随机重启的标准差低于 0.004。"
    )
    b.heading("1 引言")
    b.para(
        "社区结构反映了网络的介观组织特征。模块度优化是主流评价方式，但其存在分辨率极限，"
        "难以同时识别大小差异显著的社区。多尺度方法通过引入分辨率参数缓解该问题，"
        "但现有算法缺乏收敛性保证，且对超参数敏感。本文从谱图理论出发构造多尺度算子，并给出收敛性证明。"
    )
    b.heading("2 模型与算法")
    b.para(
        "设无向图 G = (V, E)，邻接矩阵为 A，度矩阵为 D。定义多尺度拉普拉斯算子如下，其中 γ 为分辨率参数，"
        "I 为单位矩阵。该算子的特征值随 γ 单调变化，为层次划分提供了连续过渡。"
    )
    b.eq("L(γ) = D − γA + (γ − 1)I", 1)
    b.para(
        "算法迭代两步：先对 L(γ) 的前 m 个特征向量做 k-means 聚类得到划分，再按模块度增量调整 γ。"
        "终止条件为相邻两轮划分的归一化互信息变化小于 10⁻³，最大迭代步数设为 200。"
    )
    b.eq("γ(t+1) = γ(t) · (1 + η·ΔQ),  η = 0.05", 2)
    b.para(
        "与经典谱聚类相比，MSC 的差异在于拉普拉斯算子的参数化，以及把分辨率参数纳入优化变量，"
        "因此可以在一次运行中输出多个尺度的划分，而不需要重复调参。"
    )
    b.heading("3 收敛性分析")
    b.para(
        "定理 1：若图 G 连通且 γ 有界，则 MSC 的目标函数单调不增，且序列存在聚点。"
        "证明思路：将每轮更新视为在紧集上的投影梯度步，步长 η = 0.05 满足下降条件；"
        "由模块度的 Lipschitz 连续性可得 O(1/k²) 的收敛速率。"
        "推论 1：当 γ 趋于零时，算法退化为标准谱聚类，划分结果与归一化割的最优解一致。"
    )
    b.eq_image("Q(P) = (1/2m) Σij [Aij − didj/2m] δ(ci, cj)", 3)
    b.heading("4 实验验证")
    b.para(
        "实验使用 5 个公开数据集，规模从 34 个节点到 11 306 个节点。评价指标为模块度 Q 与归一化互信息 NMI。"
        "对比方法包括 Louvain、LPA 与标准谱聚类。所有实验重复 10 次并报告均值。"
    )
    b.table(
        "表1 实验数据集规模与算法模块度对比",
        [
            ["数据集", "节点数", "边数", "MSC", "Louvain"],
            ["Karate", "34", "78", "0.419", "0.418"],
            ["Dolphins", "62", "159", "0.528", "0.495"],
            ["Polbooks", "105", "441", "0.526", "0.507"],
            ["Email", "1133", "5451", "0.571", "0.542"],
            ["Wiki", "11306", "112000", "0.612", "0.598"],
        ],
    )
    b.fig("图1 MSC 在不同数据集上的目标函数随迭代步数下降曲线", [1.0, 0.72, 0.55, 0.44, 0.39], ["10", "50", "100", "150", "200"])
    b.para(
        "结果显示 MSC 在 5 个数据集上的模块度均不低于对比方法，平均提升 0.032；"
        "运行时间随节点数近似线性增长，在 Wiki 数据集上为 42 s，约为谱聚类基线的 1.4 倍。"
    )
    b.heading("5 结论")
    b.para(
        "本文提出的多尺度谱聚类算法在理论上具备收敛性保证，收敛速率为 O(1/k²)；"
        "实验上模块度平均提升 0.032，且对初始化不敏感。"
        "局限在于大规模图上特征分解的开销仍然较高，后续将研究随机化近似以降低复杂度。"
    )
    b.save()


def build_template(path, font="Microsoft YaHei", strip_body=False):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    if strip_body:
        for layout in prs.slide_layouts:
            for shape in list(layout.shapes):
                try:
                    ph_type = shape.placeholder_format.type
                except (AttributeError, ValueError):
                    continue
                if ph_type in (2, 7):  # BODY / OBJECT
                    shape.element.getparent().remove(shape.element)
    tmp = path.with_suffix(".tmp.pptx")
    prs.save(str(tmp))
    with zipfile.ZipFile(tmp) as src, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                xml = data.decode("utf-8")
                xml = xml.replace('typeface="Calibri"', 'typeface="%s"' % font)
                xml = xml.replace('typeface="+mn-lt"', 'typeface="%s"' % font)
                xml = xml.replace('typeface="+mj-lt"', 'typeface="%s"' % font)
                data = xml.encode("utf-8")
            dst.writestr(item, data)
    tmp.unlink()


def make_case(paper, template, case_id, deck, out_dir, extra=None):
    data = {
        "case_id": case_id,
        "task": "paper_to_ppt",
        "material": str((out_dir.parent / paper).resolve()),
        "paper": str((out_dir.parent / paper).resolve()),
        "template": str((out_dir.parent / template).resolve()),
        "deck": deck,
        "venue": "课题组组会",
        "output_contract": {
            "required_fields": [
                "case_id",
                "status",
                "pptx_path",
                "pdf_path",
                "page_count",
                "planned_page_count",
                "pdf_page_count",
                "page_count_source",
                "pages",
                "artifacts",
                "failures",
                "uncertainties",
                "limits",
            ],
            "status_enum": ["ok", "partial", "failed"],
            "page_status_enum": ["ok", "degraded", "failed"],
            "page_required_keys": ["index", "role", "claim", "anchors", "fit", "notes_ok", "status"],
            "page_count_source_enum": ["pptx", "pdf", "none"],
            "result_schema": {
                "type": "object",
                "required": ["case_id", "pages"],
                "properties": {"page_count": {"type": "integer", "minimum": 0}},
            },
        },
    }
    if extra:
        data.update(extra)
    path = out_dir / ("%s.json" % case_id)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def build_starting_deck(out, pages=8, case_id="case_starting_deck_8p", filename="bad_deck_8p.pptx", edits=None, page_gold=None):
    """生成错版式起始 deck 与导入用例，供 starting_deck + edits 验收。"""
    deck_dir = out / "starting_deck"
    deck_dir.mkdir(parents=True, exist_ok=True)
    titles = [
        "研究背景与问题",
        "材料与方法",
        "表征结果",
        "性能对比",
        "机制讨论",
        "稳定性验证",
        "局限与展望",
        "结论",
        "补充分析一",
        "补充分析二",
        "补充分析三",
        "补充分析四",
    ]
    bodies = [
        ["四环素与磺胺甲恶唑是两类常见抗生素污染物。", "现有光催化材料太阳光利用率不足 5%。", "本研究要回答降解率与矿化度能否同时提高。"],
        ["采用溶胶-凝胶法制备 N 掺杂 TiO2/生物炭。", "考察掺杂量、煅烧温度与初始 pH 三个因素。", "以 300 W 氙灯模拟太阳光，反应 120 min。"],
        ["XRD 显示锐钛矿相为主，未出现金红石杂相。", "BET 比表面积由 48.6 提高到 112.4 m2/g。", "这一页用于验证压缩时保留数字并把长句截短，同时不改变模板字号、行距与版式，也不新增未经材料索引支持的数字。"],
        ["最优条件下降解率 96.4%，TOC 去除率 78.2%。", "对照 P25 的降解率为 61.3%，差异显著。", "5 次循环后活性保持 90.2%。"],
        ["超氧自由基与空穴是主要活性物种。", "N 掺杂窄化带隙至 2.65 eV。", "生物炭抑制电子-空穴复合。"],
        ["钛溶出量低于 0.04 mg/L。", "反应 120 min 后发光细菌抑制率由 38.6% 降至 12.4%。", "出水毒性随反应时间下降。"],
        ["煅烧温度由 400 降至 350 ℃ 可减小晶粒。", "但结晶度下降，降解率降低约 4 个百分点。", "真实水体中的共存离子影响仍需验证。"],
        ["N 掺杂 TiO2/生物炭在 120 min 内降解 96.4%。", "矿化度 78.2%，循环稳定性 90.2%。", "后续将开展中试与真实水体验证。"],
        ["补充分析一：比表面积与孔容同步增加。", "孔径分布在 3.8 nm 附近出现峰值。", "该结果支持吸附-催化协同机制。"],
        ["补充分析二：pH 升高使表面负电荷增加。", "在 pH 7 时四环素吸附量达到 18.6 mg/g。", "吸附贡献约占总去除率的 21.3%。"],
        ["补充分析三：共存离子试验中 Cl- 影响最小。", "HCO3- 使降解率下降 9.8%。", "腐殖酸在 10 mg/L 时抑制率为 14.2%。"],
        ["补充分析四：中试建议采用 350 ℃ 煅烧。", "连续运行 72 h 后活性保持 88.5%。", "后续需补做真实水体长期试验。"],
    ]
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    for i, (title, body) in enumerate(zip(titles[:pages], bodies[:pages]), start=1):
        slide = prs.slides.add_slide(blank)
        t = slide.shapes.add_textbox(Inches(0.1), Inches(0.05), Inches(3.2), Inches(0.5))
        t.name = "T_title"
        t.text_frame.text = title
        for p in t.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9)
        b = slide.shapes.add_textbox(Inches(0.08), Inches(0.7), Inches(3.4), Inches(3.2))
        b.name = "T_body"
        b.text_frame.word_wrap = True
        b.text_frame.text = "\n".join(body)
        for p in b.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(10)
        f = slide.shapes.add_textbox(Inches(0.1), Inches(7.0), Inches(6.0), Inches(0.2))
        f.name = "T_footer"
        f.text_frame.text = "导入 deck · %d / %d" % (i, pages)
        for p in f.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(7)
        slide.notes_slide.notes_text_frame.text = "第 %d 页讲稿：只讲一条主张。" % i
    deck = deck_dir / filename
    prs.save(str(deck))
    case = {
        "case_id": case_id,
        "task": "academic_deck_edit",
        "paper": str((out / "papers" / "experimental.pdf").resolve()),
        "template": str((out / "template.pptx").resolve()),
        "starting_deck": str(deck.resolve()),
        "deck": {
            "max_pages": pages,
            "target_pages": pages,
            "time_minutes": pages,
            "lang": "zh",
            "audience": "group_meeting",
            "ratio": "16:9",
            "min_evidence_pages": 2,
        },
        "venue": "课题组组会",
    }
    if edits:
        case["edits"] = edits
    if page_gold:
        case["page_gold"] = page_gold
    (out / "cases" / ("%s.json" % case_id)).write_text(
        json.dumps(case, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n"
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="selftest/_fixtures")
    args = ap.parse_args()
    root = Path(__file__).resolve().parents[1]
    out = (root / args.out).resolve()
    if out.exists():
        shutil.rmtree(out)
    (out / "papers").mkdir(parents=True)
    (out / "cases").mkdir(parents=True)

    paper_experimental(out / "papers" / "experimental.pdf")
    paper_review(out / "papers" / "review.pdf")
    paper_theory(out / "papers" / "theory.pdf")

    build_template(out / "template.pptx")
    build_template(out / "template_no_body.pptx", strip_body=True)
    build_template(out / "template_missing_font.pptx", font="SourceHanSerif-NotInstalled")

    # 加密 PDF
    doc = pymupdf.open(str(out / "papers" / "review.pdf"))
    doc.save(str(out / "papers" / "review_encrypted.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="owner")
    doc.close()

    cases = []
    cases.append(
        make_case(
            "papers/experimental.pdf",
            "template.pptx",
            "case_exp_12p",
            {"max_pages": 12, "lang": "zh", "audience": "group_meeting", "ratio": "16:9", "min_evidence_pages": 3},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/experimental.pdf",
            "template.pptx",
            "case_exp_8p",
            {"max_pages": 8, "target_pages": 8, "lang": "zh", "audience": "group_meeting", "ratio": "16:9", "min_evidence_pages": 2},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/review.pdf",
            "template.pptx",
            "case_review_10p",
            {"max_pages": 10, "lang": "zh", "audience": "midterm_review", "ratio": "16:9", "min_evidence_pages": 2},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/theory.pdf",
            "template.pptx",
            "case_theory_14p",
            {"max_pages": 14, "lang": "zh", "audience": "defense", "ratio": "16:9", "min_evidence_pages": 2},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/experimental.pdf",
            "template_no_body.pptx",
            "edge_no_body_placeholder",
            {"max_pages": 8, "lang": "zh", "audience": "group_meeting", "ratio": "16:9", "min_evidence_pages": 2},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/theory.pdf",
            "template_missing_font.pptx",
            "edge_missing_font",
            {"max_pages": 8, "lang": "zh", "audience": "defense", "ratio": "16:9", "min_evidence_pages": 1},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/experimental.pdf",
            "template.pptx",
            "edge_page_limit_4",
            {"max_pages": 4, "lang": "zh", "audience": "group_meeting", "ratio": "16:9", "min_evidence_pages": 1},
            out / "cases",
        )
    )
    cases.append(
        make_case(
            "papers/review_encrypted.pdf",
            "template.pptx",
            "edge_encrypted_pdf",
            {"max_pages": 8, "lang": "zh", "audience": "group_meeting", "ratio": "16:9", "min_evidence_pages": 1},
            out / "cases",
        )
    )
    build_starting_deck(out)
    cases.append(out / "cases" / "case_starting_deck_8p.json")
    build_starting_deck(
        out,
        pages=12,
        case_id="case_starting_deck_12p",
        filename="bad_deck_12p.pptx",
        edits=[
            {"op": "retitle", "page": 2, "text": "研究背景与问题（组会版）"},
            {"op": "set_notes", "page": 1, "transition": "先交代这是一次 12 页组会汇报", "emphasis": "本页只保留一条主张", "backup": "细节留在材料索引"},
            {"op": "compress", "page": 3, "max_chars": 48, "max_bullets": 3},
        ],
        page_gold={
            "page_count": 12,
            "untouched_pages": [4, 5, 6, 7, 8, 9, 10, 11, 12],
            "pages": [
                {"index": 1, "title_contains": ["研究背景"], "notes_contains": ["12 页组会汇报", "一条主张", "材料索引"]},
                {"index": 2, "title_contains": ["研究背景与问题（组会版）"]},
                {"index": 3, "title_contains": ["表征结果"], "max_bullets": 3, "max_chars": 48},
                {"index": 4, "title_contains": ["性能对比"]},
                {"index": 5, "title_contains": ["机制讨论"]},
                {"index": 6, "title_contains": ["稳定性验证"]},
                {"index": 7, "title_contains": ["局限与展望"]},
                {"index": 8, "title_contains": ["结论"]},
                {"index": 9, "title_contains": ["补充分析一"]},
                {"index": 10, "title_contains": ["补充分析二"]},
                {"index": 11, "title_contains": ["补充分析三"]},
                {"index": 12, "title_contains": ["补充分析四"]},
            ],
        },
    )
    cases.append(out / "cases" / "case_starting_deck_12p.json")
    build_starting_deck(
        out,
        pages=1,
        case_id="case_starting_deck_1p",
        filename="bad_deck_1p.pptx",
        edits=[],
    )
    cases.append(out / "cases" / "case_starting_deck_1p.json")
    print(json.dumps({"out": str(out), "cases": [p.name for p in cases]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())