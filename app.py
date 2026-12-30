import io
import os
import re
from collections import Counter

import jieba
import requests
import streamlit as st
from bs4 import BeautifulSoup
from pyecharts import options as opts
from pyecharts.commons.utils import JsCode
from pyecharts.charts import (
    Bar,
    Line,
    Pie,
    Scatter,
    Radar,
    Boxplot,
    Funnel,
    WordCloud,
)
from streamlit.components.v1 import html

# ---------------------------
# 基础配置
# ---------------------------
st.set_page_config(
    page_title="网页文本分词与可视化分析",
    layout="wide",
)

STOP_WORDS = set("""
的 了 在 是 我 你 他 她 它 我们 你们 他们 这 那 就 都 也 而 及 与 或 等 中 对 为 以 于 从 把 被 让 向
和 有 不 一个 没有 什么 怎么 如何 可以 进行 通过 需要 其中 以及 但是 如果 因为 所以 因此 并且 或者
将 已 已经 会 能 能够 着 过 地 得 上 下 里 之 其 此 该 各 每 某 些 个 条 种 次 万 亿 年 月 日
http https www com cn html 文档 页面 网站 点击 登录 注册 搜索 首页 版权 所有 权利 保留 来源 编辑
""".split())

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


# ---------------------------
# 网页抓取
# ---------------------------
def fetch_text(url: str) -> str:
    try:
        response = requests.get(url, headers=HEADERS, timeout=15)
        response.raise_for_status()

        if response.apparent_encoding:
            response.encoding = response.apparent_encoding

        soup = BeautifulSoup(response.text, "html.parser")

        for tag in soup(["script", "style", "noscript", "nav", "footer", "header"]):
            tag.decompose()

        text = soup.get_text(separator="\n")
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    except requests.exceptions.RequestException as e:
        st.error(f"网页请求失败：{e}")
        return ""


# ---------------------------
# 分词与词频统计
# ---------------------------
def clean_and_cut(text: str):
    text = re.sub(r"[^\u4e00-\u9fa5a-zA-Z0-9]+", " ", text)
    words = jieba.lcut(text)

    result = []
    for word in words:
        word = word.strip()

        if not word:
            continue
        if word in STOP_WORDS:
            continue
        if len(word) < 2:
            continue

        result.append(word)

    return result


def get_top_words(words, top_n=20):
    counter = Counter(words)
    return counter.most_common(top_n)


# ---------------------------
# 前20榜单导出（Excel / CSV）
# ---------------------------
def build_top20_csv(top20) -> bytes:
    """生成带 BOM 的 UTF-8 CSV，Excel 双击打开中文不乱码。"""
    buf = io.StringIO()
    buf.write("排名,词语,出现次数\n")
    for i, (w, c) in enumerate(top20, 1):
        buf.write(f"{i},{w},{c}\n")
    return buf.getvalue().encode("utf-8-sig")


def build_top20_xlsx(top20) -> bytes:
    """用 openpyxl 生成 xlsx 表格文件（内存中构建）。"""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "高频词前20"
    ws.append(["排名", "词语", "出现次数"])
    for i, (w, c) in enumerate(top20, 1):
        ws.append([i, w, c])
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 12
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


# ---------------------------
# 图表绘制（共 8 种：词云图 / 条形图 / 折线图 / 饼图 / 散点图 / 雷达图 / 箱线图 / 漏斗图）
# ---------------------------
# 图表库脚本本地化：把 render_embed 引用的 pyecharts CDN 脚本替换为仓库内
# static/ 目录下的本地副本并内联进 iframe，CDN 波动时图表也不再空白。
_STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")
_JS_CACHE = {}


def _load_js(filename):
    """读取本地缓存的图表库脚本（只读一次，之后走内存缓存）。"""
    if filename not in _JS_CACHE:
        try:
            with open(os.path.join(_STATIC_DIR, filename), "r", encoding="utf-8") as f:
                _JS_CACHE[filename] = f.read()
        except OSError:
            _JS_CACHE[filename] = None
    return _JS_CACHE[filename]


def _inline_assets(html_content):
    """将外部 <script src> 替换为内联脚本；本地文件缺失时保留原 CDN 引用。"""

    def repl(m):
        js = _load_js(m.group(1).rsplit("/", 1)[-1])
        return "<script>" + js + "</script>" if js else m.group(0)

    return re.sub(r'<script[^>]*src="([^"]+)"[^>]*>\s*</script>', repl, html_content)


def show_pyecharts(chart):
    """在 Streamlit 中展示 pyecharts 图表。"""
    chart.width = "100%"
    chart.height = "550px"

    html_content = _inline_assets(chart.render_embed())

    html(
        html_content,
        width=None,
        height=580,
        scrolling=True,
    )


def create_wordcloud(top_words, selected=None):
    """绘制【词云图】：把前 N 个高频词以菱形词云排布，词频越高字号越大，
    直观呈现文本的核心主题词；选中词后置改写为红色加粗高亮。"""
    chart = WordCloud()
    chart.width = "100%"
    chart.height = "550px"
    chart.add(
        "",
        top_words,
        word_size_range=[14, 80],
        shape="diamond",
    )
    if selected:
        # WordCloud.add 会给每个词生成随机颜色；选中词后置改写为红色加粗
        for s in chart.options.get("series", []):
            for d in s.get("data", []):
                if isinstance(d, dict) and d.get("name") == selected:
                    d["textStyle"] = {"color": "#ef4444", "fontWeight": "bold"}
        title = f"高频词词云图（已选中：{selected}）"
    else:
        title = "高频词词云图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title)
    )
    return chart


def create_bar(top_words, selected=None):
    """绘制【条形图】：x 轴为高频词（按排名倒序），y 轴为出现次数，
    每个词对应一根竖直柱条，便于逐词比较词频大小；选中词的柱条变为红色。"""
    words = [item[0] for item in top_words][::-1]
    counts = [item[1] for item in top_words][::-1]

    chart = Bar()
    chart.width = "100%"
    chart.height = "550px"
    chart.add_xaxis(words)
    if selected:
        data = [
            {"value": c, "itemStyle": {"color": "#ef4444"}} if w == selected else c
            for w, c in zip(words, counts)
        ]
        chart.add_yaxis("词频", data)
        title = f"高频词条形图（已选中：{selected}）"
    else:
        chart.add_yaxis("词频", counts)
        title = "高频词条形图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title),
        xaxis_opts=opts.AxisOpts(axislabel_opts=opts.LabelOpts(rotate=45)),
    )
    return chart


def create_line(top_words, selected=None):
    """绘制【折线图】：x 轴为按排名排列的高频词，y 轴为出现次数，
    平滑曲线连接各词频点，展现词频随排名递减的趋势；
    选中词显示为红色大圆点，并在点上方标注数值。"""
    words = [item[0] for item in top_words]
    counts = [item[1] for item in top_words]

    chart = Line()
    chart.width = "100%"
    chart.height = "550px"
    chart.add_xaxis(words)
    if selected:
        # 注意：Line.add_yaxis 对「非全 LineItem」列表会强制与 x 轴 zip 配对，
        # 选中项的 dict 配对后成 [词,{对象}] → NaN 数据点消失，
        # 因此整列必须统一使用 opts.LineItem（pyecharts 原样透传）
        data = [
            opts.LineItem(
                name=w,
                value=c,
                symbol_size=14 if w == selected else 4,
                itemstyle_opts=(
                    opts.ItemStyleOpts(color="#ef4444") if w == selected else None
                ),
                label_opts=(
                    opts.LabelOpts(
                        is_show=True, position="top",
                        color="#ef4444", font_weight="bold",
                    )
                    if w == selected
                    else None
                ),
            )
            for w, c in zip(words, counts)
        ]
        chart.add_yaxis("词频", data, is_smooth=True)
        title = f"高频词折线图（已选中：{selected}）"
    else:
        chart.add_yaxis("词频", counts, is_smooth=True)
        title = "高频词折线图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title),
        xaxis_opts=opts.AxisOpts(axislabel_opts=opts.LabelOpts(rotate=45)),
    )
    return chart


def create_pie(top_words, selected=None):
    """绘制【饼图】（环形）：取前 10 个高频词，每个扇区面积代表该词
    词频占前 10 总量的比例；选中扇区变红、向外弹出并加粗标签。"""
    data = top_words[:10]

    chart = Pie()
    chart.width = "100%"
    chart.height = "550px"
    if selected:
        # Pie.add 对非 PieItem 数据做 for n,v 解包，dict 会崩——统一用 opts.PieItem
        pair = [
            opts.PieItem(
                name=w,
                value=c,
                is_selected=(w == selected),
                itemstyle_opts=(
                    opts.ItemStyleOpts(color="#ef4444") if w == selected else None
                ),
                label_opts=(
                    opts.LabelOpts(font_size=16, font_weight="bold", color="#ef4444")
                    if w == selected
                    else None
                ),
            )
            for w, c in data
        ]
        chart.add("", pair, radius=["35%", "70%"])
        # 让 selected 生效（扇区外弹）
        for s in chart.options.get("series", []):
            s["selectedMode"] = "single"
        title = f"词频饼图（已选中：{selected}）"
    else:
        chart.add("", data, radius=["35%", "70%"])
        title = "词频饼图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title),
        legend_opts=opts.LegendOpts(
            type_="scroll",
            orient="vertical",
            pos_right="5%",
        ),
    )
    chart.set_series_opts(
        label_opts=opts.LabelOpts(formatter="{b}: {d}%")
    )
    return chart


def create_scatter(top_words, selected=None):
    """绘制【散点图】：x 轴为词语排名（1~N），y 轴为出现次数，
    每个散点代表一个高频词；悬停显示「第N名 · 词语：X次」，
    选中词显示为红色放大的散点。"""
    x_data = list(range(1, len(top_words) + 1))
    words = [item[0] for item in top_words]
    counts = [item[1] for item in top_words]

    chart = Scatter()
    chart.width = "100%"
    chart.height = "550px"
    chart.add_xaxis(x_data)
    if selected:
        # 注意：Scatter._parse_data 只看首元素类型——选中词不在榜首时
        # 整列会被 zip 配对，选中点变 NaN 消失；统一 opts.ScatterItem 原样透传
        data = [
            opts.ScatterItem(
                name=w,
                value=c,
                symbol_size=16 if w == selected else 10,
                itemstyle_opts=(
                    opts.ItemStyleOpts(color="#ef4444") if w == selected else None
                ),
            )
            for w, c in zip(words, counts)
        ]
        chart.add_yaxis("词频", data)
        title = f"词频散点图（已选中：{selected}）"
    else:
        chart.add_yaxis("词频", counts)
        title = "词频散点图"

    # 悬停提示显示该点对应的词语：第N名 · 词语：X次
    # 注意：JsCode 内不能用双引号——pyecharts 占位符替换后会残留 \" 转义导致 JS 语法错误、图表空白
    words_js = "[" + ",".join("'" + w.replace("'", "") + "'" for w in words) + "]"
    tip_js = (
        "function(p){var ws=" + words_js + ";"
        "var v=Array.isArray(p.value)?p.value[p.value.length-1]:p.value;"
        "return '第'+(p.dataIndex+1)+'名 · '+ws[p.dataIndex]+'：'+v+'次';}"
    )
    chart.set_series_opts(
        tooltip_opts=opts.TooltipOpts(formatter=JsCode(tip_js)),
        label_opts=opts.LabelOpts(is_show=False),
    )
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title),
        xaxis_opts=opts.AxisOpts(name="词语排名"),
        yaxis_opts=opts.AxisOpts(name="出现次数"),
        tooltip_opts=opts.TooltipOpts(trigger="item"),
    )
    return chart


def create_radar(top_words, selected=None):
    """绘制【雷达图】：取前 8 个高频词作为 8 个维度，多边形顶点
    到中心的距离代表词频大小；选中词的维度标签红色加粗高亮。"""
    data = top_words[:8]
    max_count = max(item[1] for item in data) if data else 1

    def ind_name(word):
        # 选中词维度标签用富文本包裹，样式在 axisName.rich 中定义（红色加粗）
        return "{sel|%s}" % word if selected and word == selected else word

    schema = [
        opts.RadarIndicatorItem(name=ind_name(word), max_=max_count)
        for word, _ in data
    ]

    chart = Radar()
    chart.width = "100%"
    chart.height = "550px"
    chart.add_schema(schema)
    chart.add(
        "词频",
        [[count for _, count in data]],
        color="#5470C6",
    )
    if selected:
        radars = chart.options.get("radar")
        radars = radars if isinstance(radars, list) else [radars]
        for r in radars:
            if isinstance(r, dict):
                r["axisName"] = {
                    "rich": {
                        "sel": {
                            "color": "#ef4444",
                            "fontWeight": "bold",
                            "fontSize": 14,
                        }
                    }
                }
        in_top = selected in [w for w, _ in data]
        suffix = "" if in_top else "，未进前8"
        title = f"前 8 个高频词雷达图（已选中：{selected}{suffix}）"
    else:
        title = "前 8 个高频词雷达图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title)
    )
    return chart


def create_boxplot(words, selected=None):
    """绘制【箱线图】：对全部不同词的出现频次做五数概括
    （最小值 / 下四分位数 / 中位数 / 上四分位数 / 最大值），
    展示词频的整体分布形态；选中词时在其词频处画红色虚线标记，
    指示该词在整体分布中的位置。"""
    counter = Counter(words)
    frequencies = list(counter.values())

    # 至少保留 5 个数据点，便于箱线图绘制
    if len(frequencies) < 5:
        frequencies = frequencies + [1] * (5 - len(frequencies))

    chart = Boxplot()
    chart.width = "100%"
    chart.height = "550px"
    chart.add_xaxis(["词频分布"])
    chart.add_yaxis(
        "词频",
        chart.prepare_data([frequencies]),
    )
    sel_count = counter.get(selected) if selected else None
    if sel_count:
        # 在选中词词频处画红色虚线，直观呈现它在整体分布中的位置
        for s in chart.options.get("series", []):
            if isinstance(s, dict) and s.get("type") == "boxplot":
                s["markLine"] = {
                    "symbol": "none",
                    "silent": True,
                    "lineStyle": {"color": "#ef4444", "type": "dashed", "width": 2},
                    "label": {
                        "formatter": f"{selected}：{sel_count}次",
                        "color": "#ef4444",
                        "fontWeight": "bold",
                        "position": "insideEndTop",
                    },
                    "data": [{"yAxis": sel_count}],
                }
        title = f"词频箱线图（已选中：{selected}，{sel_count}次）"
    else:
        title = "词频箱线图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title)
    )
    return chart


def create_funnel(top_words, selected=None):
    """绘制【漏斗图】：取前 10 个高频词按词频从大到小排列成漏斗，
    每层宽度代表词频大小；选中层变为红色并加深色描边、标签加大。"""
    data = top_words[:10]

    chart = Funnel()
    chart.width = "100%"
    chart.height = "550px"
    inside_label = opts.LabelOpts(position="inside", formatter="{b}: {c}")
    if selected:
        # 整列 FunnelItem：选中扇区红色加粗描边、标签加大
        pair = [
            opts.FunnelItem(
                name=w,
                value=c,
                itemstyle_opts=(
                    opts.ItemStyleOpts(
                        color="#ef4444", border_color="#b91c1c", border_width=2
                    )
                    if w == selected
                    else None
                ),
                label_opts=(
                    opts.LabelOpts(
                        position="inside",
                        formatter="{b}: {c}",
                        color="#ffffff",
                        font_weight="bold",
                        font_size=14,
                    )
                    if w == selected
                    else None
                ),
            )
            for w, c in data
        ]
        chart.add("词频", pair, sort_="descending", label_opts=inside_label)
        in_top = selected in [w for w, _ in data]
        suffix = "" if in_top else "，未进前10"
        title = f"高频词漏斗图（已选中：{selected}{suffix}）"
    else:
        chart.add("词频", data, sort_="descending", label_opts=inside_label)
        title = "高频词漏斗图"
    chart.set_global_opts(
        title_opts=opts.TitleOpts(title=title)
    )
    return chart


# ---------------------------
# Streamlit 页面
# ---------------------------
st.title("网页文本分词与词频可视化分析系统")

st.write("输入网页 URL，系统将抓取正文、分词、过滤停用词并生成多种图表。")

with st.sidebar:
    st.header("功能设置")

    url = st.text_input(
        "请输入文章 URL",
        placeholder="例如：https://example.com/news",
    )

    top_n = st.slider(
        "展示高频词数量",
        min_value=5,
        max_value=50,
        value=20,
        step=1,
    )

    chart_type = st.selectbox(
        "请选择图表类型",
        [
            "词云图",
            "条形图",
            "折线图",
            "饼图",
            "散点图",
            "雷达图",
            "箱线图",
            "漏斗图",
        ],
    )

    show_text = st.checkbox("显示抓取到的网页正文", value=False)

if st.button("开始分析"):
    if not url.strip():
        st.warning("请先输入有效的文章 URL。")
        st.stop()

    with st.spinner("正在抓取网页内容并进行分词分析……"):
        text = fetch_text(url)

    if not text:
        st.error("未获取到有效正文，请检查 URL 或网站访问权限。")
        st.stop()

    words = clean_and_cut(text)

    if not words:
        st.warning("分词结果为空，请尝试更换网页。")
        st.stop()

    # 分析结果存入会话状态：点击词语、切换图表类型等重渲染不丢结果、不重复抓取
    st.session_state["result"] = {"text": text, "words": words, "url": url.strip()}
    st.session_state["sel_word"] = None


def _pick_word(w):
    st.session_state["sel_word"] = w


def _clear_word():
    st.session_state["sel_word"] = None


res = st.session_state.get("result")

if res:
    text = res["text"]
    words = res["words"]
    sel = st.session_state.get("sel_word")

    top_words = get_top_words(words, top_n)
    top20 = get_top_words(words, 20)

    col1, col2, col3 = st.columns(3)
    col1.metric("正文总字符数", len(text))
    col2.metric("总词数", len(words))
    col3.metric("不同词汇", len(set(words)))

    chart_col, rank_col = st.columns([3, 2])

    with chart_col:
        st.subheader(f"当前图表：{chart_type}")
        try:
            if chart_type == "词云图":
                chart = create_wordcloud(top_words, selected=sel)
            elif chart_type == "条形图":
                chart = create_bar(top_words, selected=sel)
            elif chart_type == "折线图":
                chart = create_line(top_words, selected=sel)
            elif chart_type == "饼图":
                chart = create_pie(top_words, selected=sel)
            elif chart_type == "散点图":
                chart = create_scatter(top_words, selected=sel)
            elif chart_type == "雷达图":
                chart = create_radar(top_words, selected=sel)
            elif chart_type == "箱线图":
                chart = create_boxplot(words, selected=sel)
            else:
                chart = create_funnel(top_words, selected=sel)

            show_pyecharts(chart)
        except Exception as e:
            st.error(f"图表生成失败：{e}")
            st.exception(e)

    with rank_col:
        st.subheader("排名前 20")
        st.caption("点击词语：图表联动呈现该词数据")
        for row_start in range(0, len(top20), 2):
            bcols = st.columns(2)
            for j, bc in enumerate(bcols):
                k = row_start + j
                if k >= len(top20):
                    break
                w, c = top20[k]
                bc.button(
                    f"{k + 1}、{w}（{c}次）",
                    key=f"rk_{k}_{w}",
                    on_click=_pick_word,
                    args=(w,),
                    use_container_width=True,
                    type="primary" if sel == w else "secondary",
                )

        ecol1, ecol2 = st.columns(2)
        ecol1.download_button(
            "导出 Excel",
            build_top20_xlsx(top20),
            file_name="高频词前20.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        ecol2.download_button(
            "导出 CSV",
            build_top20_csv(top20),
            file_name="高频词前20.csv",
            mime="text/csv",
            use_container_width=True,
        )

    # 选中词数据卡（点击榜单词语后出现）
    if sel:
        counter = Counter(words)
        if sel in counter:
            cnt = counter[sel]
            rank = next(
                i for i, (w, _) in enumerate(counter.most_common(), 1) if w == sel
            )
            pct = cnt / len(words) * 100
            st.subheader(f"选中词数据：{sel}")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("出现次数", cnt)
            m2.metric("全站排名", f"第 {rank} 名")
            m3.metric("占总词数", f"{pct:.2f}%")
            m4.write("")
            m4.button("清除选择", on_click=_clear_word, use_container_width=True)
        else:
            st.session_state["sel_word"] = None

    if show_text:
        st.subheader("网页正文")
        st.text_area("正文内容", text[:5000], height=300)

else:
    st.info("请在左侧输入 URL，并点击“开始分析”。")
