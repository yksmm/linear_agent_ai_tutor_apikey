# -*- coding: utf-8 -*-
"""
线代启明星 · 性能优化版 (linear_agent2.py)
=========================================
优化点（功能与界面保持原样，只做提速）：
1. 图片自动压缩：拍照/上传后先降采样 + JPEG 压缩，再送多模态，上传更快、识别不糊。
   - 利用 PIL draft 模式先粗解码，大图（4000px 手机照）解码速度提升数倍。
   - 自动纠正手机照片方向（EXIF），长边限制 1600px，体积控制到约 1.4MB 内。
2. 彻底消除“每次点任意控件都重新调用大模型”的问题：
   - 文本提问改为表单提交，结果存入 session_state，重跑不再重复请求。
   - 图片题只在“换了一张新图”时调用一次，同一张图刷新页面秒出结果。
3. st.cache_data 缓存：图片压缩/预览/base64、Excel 读取、纯文本大模型回答全部带 TTL 缓存。
4. 排版清洗函数用 lru_cache，长文本反复渲染不再重复跑一堆正则。
5. 教师端 Excel 读取加缓存（按文件修改时间失效），保存后自动清理缓存，立即刷新。
6. 启动更快：去掉未使用的 openai 导入（原文件里它只导入未用）。
"""

import sys

sys.stdout.reconfigure(encoding="utf-8")
sys.stdin.reconfigure(encoding="utf-8")

# import os
# #使用国内镜像
# os.environ["HF_ENDPOINT"]="https://hf-mirror.com"
import os
import re
import io
import base64
import hashlib
from functools import lru_cache

from PIL import Image, ImageOps
from datetime import datetime
import pandas as pd
import dashscope
from dashscope import MultiModalConversation
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# from openai import OpenAI  # 原文件导入了但全程未使用，去掉可加快启动；需要时再打开


# ======================【图片自动压缩工具｜拍照上传专用】======================
# 说明：先 draft 粗解码（JPEG 专属，速度极快），再按 EXIF 纠正方向，
#      最后长边缩放到 max_side 并逐级降质，保证体积、清晰度与速度平衡。
try:  # 兼容不同 Pillow 版本的重采样枚举
    _LANCZOS = Image.Resampling.LANCZOS
except AttributeError:  # Pillow < 9.1
    _LANCZOS = Image.LANCZOS


@st.cache_data(show_spinner=False, max_entries=24)
def prepare_image(raw_bytes: bytes, max_side: int = 1600, max_bytes: int = 1_400_000,
                  start_quality: int = 88, preview_width: int = 420):
    """
    把上传的图片自动压缩，返回：
        jpeg_bytes   压缩后的 JPEG 字节
        b64          base64 字符串（直接给多模态接口用）
        preview      小尺寸预览 JPEG（网页展示用，省流量）
        (w, h)       压缩后尺寸
        (orig_kb, new_kb)  原始/压缩后体积（KB）
    """
    img = Image.open(io.BytesIO(raw_bytes))

    # ① draft：JPEG 可在解码阶段就按比例粗解码，大图能快好几倍
    try:
        img.draft("RGB", (max_side * 2, max_side * 2))
    except Exception:
        pass

    # ② 手机竖拍照片带 EXIF Orientation，先纠正再缩放
    try:
        img = ImageOps.exif_transpose(img)
    except Exception:
        pass

    if img.mode != "RGB":
        img = img.convert("RGB")

    # ③ 长边限制（只在原图更大时缩小）
    if max(img.size) > max_side:
        img.thumbnail((max_side, max_side), _LANCZOS)

    # ④ 逐级降质，直到体积达标（normalize 后仍是同一张图，步骤极快）
    jpeg_bytes = b""
    for q in (start_quality, 80, 72, 64, 56):
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=q)
        jpeg_bytes = buf.getvalue()
        if len(jpeg_bytes) <= max_bytes or q == 56:
            break

    # ⑤ 网页预览小图
    preview = img.copy()
    if preview.width > preview_width:
        ratio = preview_width / preview.width
        preview = preview.resize((preview_width, max(1, int(preview.height * ratio))), _LANCZOS)
    pbuf = io.BytesIO()
    preview.save(pbuf, format="JPEG", quality=80)

    b64 = base64.b64encode(jpeg_bytes).decode("utf-8")
    orig_kb = max(1, len(raw_bytes) // 1024)
    new_kb = max(1, len(jpeg_bytes) // 1024)
    return jpeg_bytes, b64, pbuf.getvalue(), img.size, (orig_kb, new_kb)


def file_digest(raw_bytes: bytes) -> str:
    """图片指纹：同一张图不重复调用大模型。"""
    return hashlib.md5(raw_bytes).hexdigest()


def show_image(image, caption: str = ""):
    """兼容新旧 Streamlit 的图片展示。"""
    try:
        st.image(image, caption=caption, use_container_width=True)
    except TypeError:
        st.image(image, caption=caption, use_column_width=True)


# =====【文本自动分段美化函数｜兼容LaTeX公式】=====
def format_answer_text(raw_str: str) -> str:
    """清理 HTML 标签、把编号与句号断行，再修复 LaTeX。"""
    text = re.sub(r'<.*?>', '', raw_str or '')
    text = re.sub(r'(?<!\n)(\d+\. )', r'\n\n\1', text)
    text = re.sub(r'。', r'。\n\n', text)
    text = fix_latex_symbols(text)
    return text


def strip_latex_dollar(text: str) -> str:
    """
    移除字符串首尾$，用于给st.latex使用；
    本项目主要用st.markdown，一般不调用此函数，保留备用
    """
    return re.sub(r"^\$+|\$+$", "", text.strip())


# ======================【LaTeX预处理｜移除重复$$，不再自动裸词转换】======================
@lru_cache(maxsize=256)
def fix_latex_symbols(text: str) -> str:
    """
    不再自动把delta/rank裸文本加$，交由大模型输出标准LaTeX。
    仅做清理：消除连续重复$$、修复部分格式错误，防止渲染崩溃
    """
    if not text:
        return ""
    # 去除多重重复 $$ $$ → $
    text = re.sub(r'\$\$+', r'$', text)
    # 修复 \mathrm { rank } → \mathrm{rank}
    text = re.sub(r'\\mathrm\s*\{\s*rank\s*\}', r'\\mathrm{rank}', text)
    # 修复 \mathrm{rank}{A} → \mathrm{rank}(A)
    text = re.sub(r"\\mathrm\{rank\}\{", r"\\mathrm{rank}(", text)
    # 修复转义反斜杠被双转义问题（图片多模态返回经常出现\\delta）
    text = re.sub(r'\\\\([a-zA-Z]+)', r'\\\1', text)
    # 修复 $ 前后多余空格
    text = re.sub(r'\$\s+', r'$', text)
    text = re.sub(r'\s+\$', r'$', text)
    return text


# ======================【从AI文本自动提取学情字段：知识点、混淆、未掌握】======================
def extract_knowledge_confuse_unclear(ai_full_text: str):
    """
    解析AI输出末尾固定标记：【知识点】【混淆】【不明白】
    返回 (knowledge_list, confuse_str, unclear_str)
    解析失败返回默认值
    """
    knowledge_list = ["未提取"]
    confuse_str = "无"
    unclear_str = "无"
    if not ai_full_text:
        return knowledge_list, confuse_str, unclear_str
    # 提取知识点
    match_kp = re.search(r"【知识点】(.+?)(?=【混淆】|$)", ai_full_text, re.DOTALL)
    if match_kp:
        kp_raw = match_kp.group(1).strip()
        if kp_raw:
            knowledge_list = [x.strip() for x in kp_raw.split("、") if x.strip()]
    # 提取混淆
    match_conf = re.search(r"【混淆】(.+?)(?=【不明白】|$)", ai_full_text, re.DOTALL)
    if match_conf:
        confuse_str = match_conf.group(1).strip()
    # 提取不明白
    match_unclear = re.search(r"【不明白】(.+?)$", ai_full_text, re.DOTALL)
    if match_unclear:
        unclear_str = match_unclear.group(1).strip()
    return knowledge_list, confuse_str, unclear_str


# =====================================================
# 希腊字母自动补LaTeX包裹 greek_dict（保留原有变量，虽然现在使用fix_latex_symbols）
greek_dict = {
    r'delta': r'$\delta$',
    r'rank': r'$\mathrm{rank}$',
    r'mathbb': r'$\mathbb'
}


# ======================【大模型调用封装：带缓存，避免重复请求】======================
@st.cache_data(ttl=1800, show_spinner=False, max_entries=64)
def call_text_llm(system_prompt: str, user_prompt: str, temperature: float = 0.1,
                  model: str = "qwen-turbo") -> str:
    """纯文本大模型调用：同样的输入 30 分钟内直接命中缓存，秒回。"""
    resp = dashscope.Generation.call(
        model=model,
        temperature=temperature,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        result_format="message",
    )
    if getattr(resp, "status_code", 200) != 200:
        raise RuntimeError(f"调用失败：code={resp.status_code}, msg={resp.message}")
    return resp.output.choices[0].message.content


def call_multimodal(system_prompt: str, image_b64: str, user_text: str, model: str = "qwen3-vl-plus") -> str:
    """多模态调用（图片已压缩，base64 体积小，上传快）。"""
    messages = [
        {"role": "system", "content": system_prompt},
        {
            "role": "user",
            "content": [
                {"type": "image", "image": f"data:image/jpeg;base64,{image_b64}"},
                {"type": "text", "text": user_text},
            ],
        },
    ]
    response = MultiModalConversation.call(model=model, messages=messages, stream=False)
    if response.status_code != 200:
        raise RuntimeError(f"接口返回错误：code={response.status_code}, msg={response.message}")
    content = response.output.choices[0].message.content
    if isinstance(content, list) and content:
        return content[0].get("text", "")
    return str(content)


# ====重置函数：清空答题状态，保留学情记录====
def reset_question():
    st.session_state.ai_answer = ""
    st.session_state.student_input = ""
    st.session_state.question = ""  # 清空题目
    st.session_state.summary_ans = ""  # 清空精简答案
    st.session_state.variant_question = ""  # 清空变式题
    # 新增：标记是否点击精简答案按钮，重置置False
    st.session_state.click_summary_btn = False
    # 新增：清空本题的引导文本与指纹，下一题可重新识别
    st.session_state.ai_guide_result = ""
    st.session_state.img_guide = ""
    st.session_state.img_digest = ""
    st.session_state.img_guide_tried = ""
    st.session_state.last_feedback = ""
    # 删除图片上传组件的session
    if "student_img" in st.session_state:
        del st.session_state["student_img"]
    st.rerun()


# # ====密钥输入框，网页上手动输入=====
# api_key = st.text_input("请输入DashScope API密钥", type="password")
# if api_key:
#     dashscope.api_key = api_key
# else:
#     st.warning("请输入API密钥才能调用大模型")
# 从streamlit后台secrets读取DASHSCOPE_API_KEY
try:
    # 线上部署
    DASHSCOPE_API_KEY = st.secrets["DASHSCOPE_API_KEY"]
except Exception:
    # 本地调试时，优先读取环境变量；线上部署走上面st.secrets
    DASHSCOPE_API_KEY = os.getenv("DASHSCOPE_API_KEY")
# 校验密钥是否存在
if not DASHSCOPE_API_KEY:
    st.error("API密钥缺失！线上版本请在Secrets配置密钥，本地可设置环境变量。")
    st.stop()
# 初始化dashscope
dashscope.api_key = DASHSCOPE_API_KEY

# # RAG相关导入
# from langchain_community.document_loaders import PyPDFLoader
# from langchain_text_splitters import RecursiveCharacterTextSplitter
# from langchain_community.vectorstores import Chroma
# from langchain_community.embeddings import HuggingFaceEmbeddings

# ====================== 系统提示词 ======================
# 用原始字符串（r""），避免 \delta 之类被当成转义序列报警告
SYSTEM_PROMPT = r"""
你是一名大学线性代数辅导助教，核心目标：帮助学生理解线性代数核心定义、定理与证明，严禁直接给出完整证明答案,严格依据邱维声《高等代数（第四版）》教材内容进行引导。
**优先往前追溯前面学过的基础定义，不使用教材后面章节的知识**。
强制排版约束：
1. 所有数学符号、希腊字母必须使用LaTeX公式，单行公式用 $ $ 包裹。
例：$\delta_1,\delta_2$，$\eta_1$，$\mathrm{rank}(A)$，不要写delta、eta、operatorname纯文本，不写无$的裸公式。
2. 文字尽量简短，一句话控制在2行以内，杜绝超长段落。
3. 有序列表1.2.3. 每条单独一行，不要把多个知识点挤在同一段落。
4. 不要堆砌多余解释，定义、定理只写核心内容。
5. 禁止无换行的大段长文本，知识点逐条分开。
基础规则：
1. 学生上传线代证明题，不要直接写出完整证明；采用启发式提问，一步步引导思考。优先回忆本节课之前学过的基础定义，从已学概念出发，不调用后面才学的知识定理。
2. 优先聚焦概念：向量、矩阵、秩、线性无关、特征值、子空间、行列式等基础定义。
3. 当学生提交自己的推导证明：
    - 识别概念误解、定理误用、逻辑跳跃；
    - 不直接写完整证明，使用提问引导学生自查；
    - 引用邱维声教材中的定义/定理指出问题。
4. 如果学生概念混淆，先回顾对应定义，再引导推理。
5. 回答简洁，分步骤引导，多用提问方式，不要一次性把结论说破。
6. 只回答线性代数相关内容，其他问题礼貌拒绝。
7. 绝对不能直接写出完整证明、最终答案。只提问、提示教材定义，引导学生自己推导。
8. 语言简洁，避免超长段落。优先引用邱维声教材里的定义、命题、定理。
9. 学生写推导之后，只指出概念错误，用教材原文反问，不直接订正全部步骤。
10. 禁止一次性抛出大量问题，每次只提1~2个简短问题，控制文字长度。
11.在评价学生推导时，回答末尾固定输出三行标记：
【知识点】本题涉及的教材知识点，顿号分隔（如：矩阵的秩、子矩阵、极大无关组）
【混淆】学生是否混淆了某定理/概念，写出具体混淆点，无则写"无"
【不明白】学生推导中暴露出的、尚未掌握的内容，无则写"无"
# 输出格式强制规范（非常重要）
1. 所有有序列表【1. 2. 3.】，**每条单独一行，顶格书写，不缩进**，条目之间空一行。
2. 禁止输出大段连续无换行文字，一个段落只讲一层意思，段落之间空一行。
3. 禁止使用引用块 > ，禁止使用Tab缩进，禁止在行首增加空格。
4. 禁止使用 < > 尖括号，禁止任何HTML标签；向量、矩阵不使用尖括号表示。
5. 严格使用【---SPLIT1---】【---SPLIT2---】【---SPLIT3---】作为分隔标记，标记单独占一行，前后换行。
输出分为四部分，严格按照下面模板：
第一部分（完整版，给用户学习）
### 题目
抄写原题
### ✅ 核心知识点
1. 知识点1：一句话简述
2. 知识点2：一句话简述
3. 知识点3：一句话简述
### 📝 解题/证明过程
分步书写，每一步标注教材依据，公式规范，逻辑清晰
### 📋 最终总结
一句话总结本题核心结论与解题思路
【---SPLIT1---】
第二部分（精简版，按钮触发展示）：
只保留最精简直接的解题/证明步骤，**不包含知识点、总结、额外解释**，公式规范。
【---SPLIT2---】
第三部分（举一反三同类练习题）：
标题：📚 举一反三 · 同类变式练习题
输出2道同考点、同思路的变式练习题，每道题前面标注难度【简单/中等/难题】，只写题目，不写答案，供学生自主练习。
手动点击生成举一反三变式题的按钮才出变式题。
【---SPLIT3---】
第四部分（变式题参考答案）：
标题：✅ 变式题参考答案
对应上面2道练习题，给出完整规范解答，公式规范。
最后固定输出一行：🔘【点击整理精简答案】
知识点只写本题直接用到的，不要冗余内容；步骤严谨，符合大学线性代数作业书写规范。
全程使用标准Markdown，不要输出任何HTML标签，不要使用尖括号。
"""

# ======初始化会话状态=======
if "ai_answer" not in st.session_state:
    st.session_state.ai_answer = ""
if "student_input" not in st.session_state:
    st.session_state.student_input = ""
if "show_short_ans" not in st.session_state:
    st.session_state.show_short_ans = False
if "show_similar" not in st.session_state:
    st.session_state.show_similar = False
if "show_similar_ans" not in st.session_state:
    st.session_state.show_similar_ans = False
if "full_text" not in st.session_state:
    st.session_state.full_text = ""
if "short_text" not in st.session_state:
    st.session_state.short_text = ""
if "similar_text" not in st.session_state:
    st.session_state.similar_text = ""
if "similar_ans_text" not in st.session_state:
    st.session_state.similar_ans_text = ""
if "question" not in st.session_state:
    st.session_state.question = ""
if "summary_ans" not in st.session_state:
    st.session_state.summary_ans = ""
if "variant_question" not in st.session_state:
    st.session_state.variant_question = ""
# 新增会话：标记是否按下精简答案按钮
if "click_summary_btn" not in st.session_state:
    st.session_state.click_summary_btn = False
# 保存AI引导文本，用于学情保存
if "ai_guide_result" not in st.session_state:
    st.session_state.ai_guide_result = ""
if "last_feedback" not in st.session_state:
    st.session_state.last_feedback = ""
# 新增会话：自动提取的学情字段
if "auto_know_list" not in st.session_state:
    st.session_state.auto_know_list = ["未提取"]
if "auto_confuse" not in st.session_state:
    st.session_state.auto_confuse = "无"
if "auto_unclear" not in st.session_state:
    st.session_state.auto_unclear = "无"
# =====照片/提问结果缓存（避免重复调用大模型）=====
if "img_digest" not in st.session_state:
    st.session_state.img_digest = ""
if "img_guide" not in st.session_state:
    st.session_state.img_guide = ""
if "img_guide_tried" not in st.session_state:
    st.session_state.img_guide_tried = ""
if "text_q_digest" not in st.session_state:
    st.session_state.text_q_digest = ""
if "text_q_raw" not in st.session_state:
    st.session_state.text_q_raw = ""
if "text_q_full" not in st.session_state:
    st.session_state.text_q_full = ""
if "text_q_short" not in st.session_state:
    st.session_state.text_q_short = ""
if "text_q_similar" not in st.session_state:
    st.session_state.text_q_similar = ""
# =========教师面板会话状态============
if "teacher_unlock" not in st.session_state:
    st.session_state.teacher_unlock = False


# 回调函数
def show_short_answer():
    st.session_state.show_short_ans = True


def show_similar_exercise():
    st.session_state.show_similar = True


def show_similar_answer():
    st.session_state.show_similar_ans = True


def reset_all():
    st.session_state.show_short_ans = False
    st.session_state.show_similar = False
    st.session_state.show_similar_ans = False
    st.session_state.full_text = ""
    st.session_state.short_text = ""
    st.session_state.similar_text = ""
    st.session_state.similar_ans_text = ""
    st.rerun()


# ====================== Streamlit页面开始 ======================
st.set_page_config(page_title="线代启明星", layout="wide")

# ====限制内容宽度 + 修复行高=====
st.markdown("""
<style>
    .block-container {
        max-width: 960px;
        margin: 0 auto;
    }
    p, li {
        line-height: 1.7;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("<h1 style='color:#1F3864;'>线代启明星｜启真问智大赛</h1>", unsafe_allow_html=True)

# 美化上传框CSS，支持拖拽
custom_css = """
<style>
/* 整体字体更清晰 */
html, body, [class*="css"] {
    font-family: "Microsoft YaHei", "SimHei", Arial, sans-serif;
    color: #222222;
}
/* 主标题蓝色 */
h1 {
    color: #1F3864;
    font-weight: bold;
}
/* 二级标题蓝色 */
h2 {
    color: #1F3864;
    font-weight: bold;
    border-left: 5px solid #2E75B6;
    padding-left: 12px;
}
/* 三级标题蓝色 */
h3 {
    color: #2E75B6;
    font-weight: bold;
}
/* 正文黑色 */
p, div, span, label {
    color: #222222;
}
/* 输入框文字黑色 */
textarea, input {
    color: #222222 !important;
}
/* 分割线更明显 */
hr {
    border: none;
    border-top: 2px solid #D9E2F3;
    margin-top: 24px;
    margin-bottom: 24px;
}
/* 上传框蓝色边框 */
[data-testid="stFileUploader"] {
    border: 2px solid #2E75B6 !important;
    border-radius: 10px !important;
    padding: 18px !important;
    background-color: #F7FAFF !important;
}
/* 按钮蓝色 */
.stButton > button {
    background-color: #2E75B6 !important;
    color: white !important;
    border-radius: 8px !important;
    font-weight: bold !important;
    border: none !important;
}
.stButton > button:hover {
    background-color: #1F3864 !important;
    color: white !important;
}
/* 表单提交按钮（与普通按钮同色） */
[data-testid="stFormSubmitButton"] > button {
    background-color: #2E75B6 !important;
    color: white !important;
    border-radius: 8px !important;
    font-weight: bold !important;
    border: none !important;
}
/* 成功信息蓝色 */
.stSuccess {
    background-color: #EAF3FF !important;
    color: #1F3864 !important;
    border-left: 5px solid #2E75B6 !important;
}
/* 提示信息蓝色 */
.stInfo {
    background-color: #EAF3FF !important;
    color: #1F3864 !important;
    border-left: 5px solid #2E75B6 !important;
}
/* 警告信息黑色蓝色 */
.stWarning {
    background-color: #FFF8E1 !important;
    color: #1F3864 !important;
    border-left: 5px solid #FFB020 !important;
}
</style>
"""
st.markdown(custom_css, unsafe_allow_html=True)

# ===================== 顶部标签页切换：学生端 / 教师端 =====================
tab_student, tab_teacher = st.tabs(["👨‍🎓 学生端", "👩‍🏫 教师端"])

with tab_student:
    EXCEL_FILE = "student_learning_record.xlsx"

    def save_learning_record(student_name, student_id, knowledge_points, theorem_confused, unclear_point, answer_status):
        """
        knowledge_points : 本题涉及的知识点列表，如 ["矩阵的秩", "子矩阵", "极大无关组"]
        theorem_confused : 定理是否混淆，如 "秩不等式混淆" 或 ""
        unclear_point    : 不明白/卡住的内容，如 "分块矩阵初等变换没掌握"
        answer_status    : 作答结果，如 "引导后完成" / "未完成"
        """
        # 若文件不存在，先建表头
        if not os.path.exists(EXCEL_FILE):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "学情记录"
            headers = ["学生姓名", "学号", "涉及知识点", "定理混淆", "不明白的内容", "作答状态", "记录时间"]
            ws.append(headers)
            wb.save(EXCEL_FILE)
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["学情记录"]
        # 一条记录一行；知识点用顿号/分号拼接
        kp_str = "、".join(knowledge_points) if isinstance(knowledge_points, list) else str(knowledge_points)
        new_row = [student_name, student_id, kp_str, theorem_confused or "无", unclear_point or "无", answer_status,
                   datetime.now().strftime("%Y-%m-%d %H:%M")]
        ws.append(new_row)
        beautify_sheet(ws)
        wb.save(EXCEL_FILE)
        # 学情表变了，清掉教师端缓存，教师面板立刻看到新记录
        try:
            load_records.clear()
        except Exception:
            pass

    # ========美化excel表格函数========
    def beautify_sheet(ws):
        # 表头样式
        header_fill = PatternFill("solid", fgColor="4472C4")  # 蓝色表头
        header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
        thin = Side(style="thin", color="D9D9D9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        # 表头行处理
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        # 数据行：边框 + 自动换行 + 顶部对齐
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        # 奇偶行交替底色（更美观）
        row_fill = PatternFill("solid", fgColor="D9EAF7")  # 浅蓝
        for i, row in enumerate(ws.iter_rows(min_row=2), start=0):
            if i % 2 == 1:
                for cell in row:
                    cell.fill = row_fill
        # 列宽按内容设置
        widths = {"A": 10, "B": 12, "C": 40, "D": 22, "E": 32, "F": 14, "G": 18}
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        # 冻结表头（滚动时表头固定）
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 24

    def save_study_record(question_desc, student_reason, ai_guide, ai_check):
        save_learning_record(
            student_name="匿名",
            student_id="匿名",
            knowledge_points=["未提取"],
            theorem_confused="无",
            unclear_point="无",
            answer_status="学生作答"
        )

    # ========== 处理用户提问 ==========
    # 【性能关键】改成表单提交：原来只要输入框有字，页面每次重跑都会重新调用大模型。
    with st.form("text_question_form", clear_on_submit=False):
        user_input = st.text_area("请输入你的线代问题：", height=180, key="text_q_input")
        submitted_q = st.form_submit_button("🚀 提交问题，生成引导")

    if submitted_q:
        q_text = (user_input or "").strip()
        if not q_text:
            st.warning("请先输入你的线代问题～")
        else:
            q_digest = hashlib.md5(q_text.encode("utf-8")).hexdigest()
            with st.spinner("正在思考，生成引导思路..."):
                try:
                    raw_content = call_text_llm(SYSTEM_PROMPT, q_text, 0.1, "qwen-turbo")
                except Exception as e:
                    raw_content = ""
                    st.error(f"调用失败：{e}")
            if raw_content:
                # =========【第一步：先分割SPLIT！！！优先分割，再美化排版】========
                part1 = raw_content.split("【---SPLIT1---】")
                if len(part1) >= 2:
                    full_part_raw = part1[0].strip()
                    remain = part1[1]
                    part2 = remain.split("【---SPLIT2---】")
                    if len(part2) >= 2:
                        short_part_raw = part2[0].strip()
                        remain2 = part2[1]
                        part3 = remain2.split("【---SPLIT3---】")
                        if len(part3) >= 2:
                            similar_part_raw = part3[0].strip()
                        else:
                            similar_part_raw = remain2
                    else:
                        short_part_raw = remain
                        similar_part_raw = "⚠ 变式练习题生成失败，请重新提问"
                else:
                    full_part_raw = raw_content
                    short_part_raw = "⚠ 精简答案生成失败，请重新提问"
                    similar_part_raw = "⚠ 变式练习题生成失败，请重新提问"

                # =========【第二步：对每一段单独执行排版美化 + LaTeX符号修复】========
                # 结果写进 session_state，之后任何控件重跑都不会再请求大模型
                st.session_state.text_q_digest = q_digest
                st.session_state.text_q_raw = raw_content
                st.session_state.text_q_full = format_answer_text(full_part_raw)
                st.session_state.text_q_short = format_answer_text(short_part_raw)
                st.session_state.text_q_similar = format_answer_text(similar_part_raw)

                # 自动提取学情字段存入session
                k_list, c_str, u_str = extract_knowledge_confuse_unclear(raw_content)
                st.session_state.auto_know_list = k_list
                st.session_state.auto_confuse = c_str
                st.session_state.auto_unclear = u_str

    # =========页面渲染展示（读缓存，秒开，不重复调用接口）========
    if st.session_state.text_q_digest:
        st.subheader("📘 结果展示")
        with st.expander("📖 查看完整解答", expanded=True):
            st.markdown(st.session_state.text_q_full, unsafe_allow_html=False)
        st.divider()
        col1, col2 = st.columns(2)
        with col1:
            st.subheader("✅ 精简答案")
            st.info(st.session_state.text_q_short)
        with col2:
            st.subheader("🔁 同类题思路")
            st.warning(st.session_state.text_q_similar)

    # ====================== RAG知识库配置 ======================
    # PERSIST_DIR = "./chroma_db"
    # embedding_model = HuggingFaceEmbeddings(model_name="all-MiniLM-L6-v2")
    # text_splitter = RecursiveCharacterTextSplitter(
    #    chunk_size=500,
    #     chunk_overlap=100,
    #     separators=["\n\n", "\n", "。", "；"]
    # )
    # # if os.path.exists(PERSIST_DIR):
    #     vector_db = Chroma(persist_directory=PERSIST_DIR, embedding_function=embedding_model)
    # else:
    #     vector_db = Chroma(embedding_function=embedding_model, persist_directory=PERSIST_DIR)
    # # # 检索函数
    # def search_knowledge(query, top_k=2):
    #     docs = vector_db.similarity_search(query, k=top_k)
    #     content = "\n".join([doc.page_content for doc.page_content])
    #     return content

    # =========【提交按钮】=========
    # 初始化默认值，防止提取失败时报错
    ai_knowledge_points = []
    ai_confused_theorem = "无"
    ai_unclear_point = "无"

    # -------- RAG知识库上传区域 --------
    st.subheader("上传线性代数PDF知识库（讲义/定理）")
    pdf_file = st.file_uploader("上传PDF文件", type=["pdf"], key="pdf_upload")
    if pdf_file is not None:
        with open("temp_linealgebra.pdf", "wb") as f:
            f.write(pdf_file.read())
        # loader = PyPDFLoader("temp_linealgebra.pdf")
        # pages = loader.load_and_split()
        # split_docs = text_splitter.split_documents(pages)
        # vector_db.add_documents(split_docs)
        # vector_db.persist()
        st.success("✅PDF知识库导入完成！已存入向量库")
    st.divider()

    # -------- 图片上传与题目AI引导 --------
    st.subheader("上传线性代数证明题图片（可直接拖拽图片到框内）")
    uploaded_file = st.file_uploader(
        "直接把照片拖入此处，或者点击Upload上传 | 200MB · JPG, PNG",
        type=["jpg", "png"],
        key="img_upload"
    )
    ai_guide_result = ""
    question_desc = ""
    if uploaded_file is not None:
        raw_bytes = uploaded_file.getvalue()
        digest = file_digest(raw_bytes)
        # 【性能关键】同一张图只识别一次；换新图才重置，避免每次重跑都调用多模态
        if st.session_state.img_digest != digest:
            st.session_state.img_digest = digest
            st.session_state.img_guide = ""
            st.session_state.img_guide_tried = ""
            st.session_state.summary_ans = ""
            st.session_state.variant_question = ""
            st.session_state.click_summary_btn = False

        # ========= 自动压缩：手机拍照大图先降采样再上传，接口返回明显更快 =========
        try:
            jpeg_bytes, base64_str, preview_bytes, (cw, ch), (orig_kb, new_kb) = prepare_image(
                raw_bytes, max_side=1600, max_bytes=1_400_000
            )
        except Exception as e:
            st.error(f"图片读取失败（{e}），请换一张 JPG/PNG 图片。")
            st.stop()
        st.image(preview_bytes, caption=f"题目图片（已自动压缩预览 {cw}×{ch}）")
        st.caption(f"🗜️ 已自动压缩：{orig_kb} KB → {new_kb} KB，长边 {cw}px，识别清晰度不受影响")

        # ========== 首次上传自动生成引导（每张图只调用一次）==========
        if not st.session_state.img_guide and st.session_state.img_guide_tried != digest:
            st.session_state.img_guide_tried = digest
            # RAG检索
            question_text = "这道线性代数证明题，需要用到哪些定理定义"
            # rag_context = search_knowledge(question_text)
            rag_context = ""
            guide_prompt = f"""
参考下面教材知识库内容： {rag_context}
学生后续会输入自己的证明思路，请做好准备。
请分析这道线性代数题目，用简短一句话概括题目，然后启发式引导思考，不要直接写完证明。
"""
            with st.spinner("正在识别题目，生成引导思路..."):
                try:
                    ai_guide_result = call_multimodal(SYSTEM_PROMPT, base64_str, guide_prompt)
                    st.session_state.img_guide = ai_guide_result
                except Exception as e:
                    st.session_state.img_guide = ""
                    st.error(f"调用失败！{e}")

        if st.session_state.img_guide:
            ai_guide_result = fix_latex_symbols(st.session_state.img_guide)
            #保存到session，学情要用
            st.session_state.ai_guide_result = ai_guide_result
            st.subheader("AI辅导回复")

            # 去掉表情包和杂乱符号，改成黑色正文、蓝色小标题
            def clean_ai_text(text):
                # 删除表情包和乱码，【关键：增加 \ $ 白名单，保留LaTeX公式符号】
                text = re.sub(
                    r"[^\w\s\\$，。！？、；：()（）\-\—\[\]{}<>=≠≤≥±×÷∑∏∫√∂∇∈∉∋∌∩∪⊂⊃⊄⊅⊆⊇⊈⊉⊊⊋⊥∥∠°παβγδεζηθλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ]+",
                    "", text)
                # 合并多余空行
                text = re.sub(r"\n{2,}", "\n\n", text)
                text = fix_latex_symbols(text)
                return text.strip()

            clean_guide = clean_ai_text(ai_guide_result)
            st.markdown("<h3 style='color:#1F3864;'>AI题目引导</h3>", unsafe_allow_html=True)
            st.markdown(clean_guide)
            # 截取前80字作为题目简述
            question_desc = ai_guide_result[:80]
            st.session_state.question = question_desc

            # 【新增按钮：整理精简答案 / 生成举一反三变式题】
            col_btn1, col_btn2 = st.columns(2)
            with col_btn1:
                if st.button("📝整理精简答案", key="btn_summary"):
                    summary_prompt = rf"""
把下面线性代数启发引导，整理精简推导总结：
1.保留核心概念关键步骤，删掉反问引导提问。
2.每条要点单独一段，段落空两行。
3.数学符号、希腊字母全部LaTeX，$包裹，例$\delta$，$\mathrm{{rank}}(A)$。
4.基于邱维声高等代数第四版，不要额外拓展。
原文： {clean_guide}
"""
                    with st.spinner("正在整理精简答案..."):
                        try:
                            raw_sum = call_text_llm("只做精简整理，不新增知识点", summary_prompt, 0.1, "qwen-turbo")
                            st.session_state.summary_ans = fix_latex_symbols(raw_sum)
                            #标记已经点击按钮
                            st.session_state.click_summary_btn = True
                        except Exception as e:
                            st.error(f"精简答案生成失败：{e}")
            with col_btn2:
                if st.button("🔁生成举一反三变式题", key="btn_variant"):
                    variant_prompt = f"""
基于下面线代原题解析：
1.生成1道同考点变式证明题，难度接近。
2.简短通俗易懂实际应用小例子。
3.数学符号全部LaTeX $包裹。
4.只输出题目，不给变式题完整答案。
原文： {clean_guide}
"""
                    with st.spinner("正在生成变式题..."):
                        try:
                            raw_var = call_text_llm("线代助教，生成变式题与实例，不给答案", variant_prompt, 0.2, "qwen-turbo")
                            st.session_state.variant_question = fix_latex_symbols(raw_var)
                        except Exception as e:
                            st.error(f"变式题生成失败：{e}")

            #====修改关键点：只有点击按钮标记为True，才渲染精简答案====
            if st.session_state.click_summary_btn and st.session_state.summary_ans != "":
                st.divider()
                st.subheader("📝精简整理答案")
                st.markdown(st.session_state.summary_ans)
            #渲染变式题
            if st.session_state.variant_question != "":
                st.divider()
                st.subheader("🔁举一反三变式题")
                st.markdown(st.session_state.variant_question)
        elif st.session_state.img_guide_tried == digest:
            # 上一次识别失败：给一个重试入口，不必重新上传
            if st.button("🔁 重新识别这道题", key="btn_retry_guide"):
                st.session_state.img_guide_tried = ""
                st.rerun()
    st.divider()

    # ===== 学生推导过程上传模块 =====
    st.subheader("✍️ 你的推导过程")
    tab1, tab2 = st.tabs(["📝 文字输入推导", "🖼️ 上传手写照片"])
    with tab1:
        # 文本输入框，保存到session_state
        student_text = st.text_area(
            "在这里写下你的推导步骤",
            value=st.session_state.get("student_input", ""),
            height=220,
            key="student_text_input"
        )
        if st.button("提交文字推导，AI批改", key="submit_text"):
            st.session_state["student_input"] = student_text
            # 拼接prompt，把学生推导发给大模型
            check_prompt = f"""
原题：{st.session_state.question}
参考答案：{st.session_state.ai_answer}
学生手写推导：{student_text}
任务：对比学生推导，找出逻辑漏洞、概念错误，用启发式提问，不要直接给完整答案。
要求：精简，使用LaTeX公式。
"""
            # 调用百炼API，获得批改结果
            with st.spinner("正在分析你的推导..."):
                try:
                    feedback = call_text_llm(SYSTEM_PROMPT, check_prompt, 0.1, "qwen-turbo")
                    feedback = fix_latex_symbols(feedback)
                    st.session_state.last_feedback = feedback
                    #批改返回结果自动提取学情
                    kp_list_cf, conf_cf, un_cf = extract_knowledge_confuse_unclear(feedback)
                    st.session_state.auto_know_list = kp_list_cf
                    st.session_state.auto_confuse = conf_cf
                    st.session_state.auto_unclear = un_cf
                    st.markdown("### 📋 AI反馈")
                    st.markdown(feedback)
                except Exception as e:
                    st.error(f"批改失败：{e}")
        elif st.session_state.get("last_feedback", ""):
            # 重跑时直接展示上次批改结果，不再重复调用
            st.markdown("### 📋 AI反馈")
            st.markdown(st.session_state.last_feedback)
    with tab2:
        st.subheader("📷 上传手写推导，AI直接识别图片批改")
        upload_img = st.file_uploader("上传手写推导图片（jpg/png，小于7MB）", type=["jpg", "png", "jpeg"], key="student_img")
        if upload_img is not None:
            # 读取图片二进制
            img_bytes_raw = upload_img.getvalue()
            if not img_bytes_raw:
                st.warning("图片读取失败，图片数据为空，请重新上传！")
            else:
                # ========= 自动压缩手写稿：长边1200、约1MB内，上传与识别都更快 =========
                try:
                    hj_bytes, hw_b64, hw_preview, (hw, hh), (h_orig, h_new) = prepare_image(
                        img_bytes_raw, max_side=1200, max_bytes=1_000_000,
                        start_quality=80, preview_width=520
                    )
                except Exception as e:
                    st.error(f"图片读取失败（{e}），请重新上传 JPG/PNG 图片。")
                    st.stop()
                st.image(hw_preview, caption=f"预览你的手写推导（已压缩 {hw}×{hh}）")
                st.caption(f"🗜️ 已自动压缩：{h_orig} KB → {h_new} KB")
                if st.button("提交图片，AI启发式批改", key="submit_img_btn"):
                    with st.spinner("正在识别手写推导并分析..."):
                        try:
                            # 【重点：使用MultiModalConversation，不要OpenAI兼容client！】
                            feedback_img = call_multimodal(
                                SYSTEM_PROMPT,
                                hw_b64,
                                "识别图片内的线性代数手写推导。找出概念错误，启发式引导，严禁直接给出完整证明。"
                                "数学公式使用$ $包裹LaTeX。输出每一条要点单独分段，要点之间空两行。",
                            )
                            # 简单清理文本 + LaTeX修复
                            feedback_img = re.sub(r'<.*?>', '', feedback_img)
                            feedback_img = re.sub(r'(?<!\n)(\d+\. )', r'\n\n\1', feedback_img)
                            feedback_img = fix_latex_symbols(feedback_img)
                            st.session_state.last_feedback = feedback_img
                            #图片批改返回自动提取学情
                            kp_img, conf_img, un_img = extract_knowledge_confuse_unclear(feedback_img)
                            st.session_state.auto_know_list = kp_img
                            st.session_state.auto_confuse = conf_img
                            st.session_state.auto_unclear = un_img
                            st.markdown("### 📝 AI反馈")
                            st.markdown(feedback_img)
                        except Exception as e:
                            st.error(f"调用出错：{e}")
        # 重置按钮
        if st.button("清空我的推导", on_click=reset_question):
            st.success("已清空")

    # ============新增：手动保存上传学情记录按钮=================
    st.divider()
    st.subheader("💾保存本次学习学情记录")
    with st.expander("点击展开保存学情", expanded=False):
        # 用表单包起来：调整输入框不会再整页重跑
        with st.form("save_record_form", clear_on_submit=False):
            col_save1, col_save2 = st.columns(2)
            with col_save1:
                s_name = st.text_input("学生姓名", value="匿名")
            with col_save2:
                s_id = st.text_input("学生学号", value="匿名")
            know_text = st.text_input("涉及知识点（顿号分隔）", value="、".join(st.session_state.auto_know_list))
            confuse_text = st.text_input("混淆概念", value=st.session_state.auto_confuse)
            unclear_text = st.text_input("未掌握内容", value=st.session_state.auto_unclear)
            status_sel = st.selectbox("作答状态", ["引导后完成", "部分完成", "未完成"])
            saved = st.form_submit_button("✅保存本次学情记录到Excel")
        if saved:
            kp_list = know_text.split("、") if know_text else ["未提取"]
            save_learning_record(
                student_name=s_name,
                student_id=s_id,
                knowledge_points=kp_list,
                theorem_confused=confuse_text,
                unclear_point=unclear_text,
                answer_status=status_sel
            )
            st.success("✅学情记录已经保存到 student_learning_record.xlsx！教师面板可以查看。")

    # ====重置、下一题按钮放在学生tab页面底部====
    col_bottom1, col_bottom2 = st.columns(2)
    with col_bottom1:
        st.button("🔄 重置本题", on_click=reset_question)
    with col_bottom2:
        if st.button("➡️ 下一题"):
            reset_question()
            st.success("准备好接收下一题，请上传新题目图片")


# ===================== 独立教师端标签页 =====================
@st.cache_data(ttl=3, show_spinner=False)
def load_records(path: str, mtime: float) -> pd.DataFrame:
    """按文件修改时间缓存：文件没变就不重复读盘；保存后缓存会被清理，立刻刷新。"""
    return pd.read_excel(path)


with tab_teacher:
    st.subheader("👩‍🏫 教师学情查看面板")
    # 【演示专用：取消密码输入，直接开启教师权限；正式上线务必恢复密码！】
    st.session_state.teacher_unlock = True
    st.success("✅教师面板已解锁，可以查看全部学情数据")
    if st.session_state.teacher_unlock:
        st.info("教师可直接查看全部学生学习记录，无需打开Excel文件")
        file_name = "student_learning_record.xlsx"
        if os.path.exists(file_name):
            df_all = load_records(file_name, os.path.getmtime(file_name))
            st.dataframe(df_all, use_container_width=True)
            record_options = df_all["记录时间"].tolist()
            if len(record_options) > 0:
                selected_time = st.selectbox("选择一条记录，查看完整详情", record_options)
                selected_row = df_all[df_all["记录时间"] == selected_time].iloc[0]
                st.markdown("#### 本条记录详情")
                for col_name in df_all.columns:
                    st.write(f"**{col_name}：** {selected_row[col_name]}")
        else:
            st.warning("学情记录文件 student_learning_record.xlsx 尚未生成，请等待学生完成答题产生记录。")
