#!/usr/bin/env python3
"""律嗒 · 律师 AI 发前本地脱敏与无损还原工具 v2.0（纯 Python 标准库，零外部依赖，零联网）。

支持格式：.docx（保留原文档格式、表格、页眉页脚、批注与样式）/ .txt / .md

用法：
  脱敏：python3 desensitize.py redact --input raw.docx --output safe.docx --map secret.map.json [--names 张三,李四] [--orgs 某某有限公司]
  还原：python3 desensitize.py restore --input draft_safe.docx --map secret.map.json --output draft_final.docx
  提取：python3 desensitize.py extract --input raw.docx
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 基础 OOXML 命名空间兜底表，实际解析时还会动态保留原文件中的所有前缀
BASE_NS_MAP = {
    "w": W_NS,
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
}
for _prefix, _uri in BASE_NS_MAP.items():
    ET.register_namespace(_prefix, _uri)

REGEX_RULES: list[tuple[str, re.Pattern[str]]] = [
    ("身份证号", re.compile(r"(?<![0-9A-Za-z])[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?![0-9A-Za-z])")),
    ("信用代码", re.compile(r"(?<![0-9A-Za-z])[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}(?![0-9A-Za-z])")),
    ("银行账号", re.compile(r"(?<!\d)(?:\d{16,19}|\d{4}(?: \d{4}){3}(?: \d{1,4})?)(?!\d)")),
    ("联系电话", re.compile(r"(?<!\d)(?:1[3-9]\d{9}|0\d{2,3}[-－]\d{7,8})(?!\d)")),
    ("电子邮箱", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")),
    ("案号", re.compile(r"[（(]\d{4}[）)][京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼][0-9A-Za-z\u4e00-\u9fa5]{1,12}\d+号")),
]

ORG_PATTERN = re.compile(
    r"[\u4e00-\u9fa5A-Za-z0-9·]{2,26}"
    r"(?:有限责任公司|股份有限公司|集团有限公司|有限公司|律师事务所|会计师事务所|普通合伙企业|有限合伙企业|合伙企业|分公司)"
)

ORG_LEAD_PREFIX_RE = re.compile(
    r"^(?:(?:与|及|由|向|对|给)?(?:原告|被告|第三人|申请人|被申请人|上诉人|被上诉人|"
    r"甲方|乙方|丙方|丁方|委托人|受托人|出卖人|买受人|发包人|承包人|出租人|承租人|"
    r"借款人|贷款人|出借人|担保人|保证人|收款方|付款方|签署方|相对方)|与|向|由|及|对)+"
)

GENERIC_ORG_WORDS = {
    "有限责任公司",
    "股份有限公司",
    "集团有限公司",
    "有限公司",
    "律师事务所",
    "会计师事务所",
    "普通合伙企业",
    "有限合伙企业",
    "合伙企业",
    "分公司",
    "一人有限责任公司",
    "国有独资有限责任公司",
    "国有独资公司",
    "外商投资股份有限公司",
    "外商投资有限责任公司",
    "中外合资有限公司",
    "上述有限公司",
    "该有限公司",
    "本有限公司",
    "目标有限公司",
    "标的有限公司",
    "关联有限公司",
    "控股有限公司",
    "参股有限公司",
    "母有限公司",
    "子有限公司",
    "系有限责任公司",
    "成立有限责任公司",
    "设立有限责任公司",
}

LABELED_NAME_RE = re.compile(
    r"(?:法定代表人|实际控制人|授权代表|委托诉讼代理人|委托代理人|诉讼代理人|联系人|经办人|签字人|项目负责人)"
    r"[（(][^）)\n]{1,12}[）)]?[：:]\s*([\u4e00-\u9fa5]{2,4})(?=$|[\s，,、；;。（(）)\n])"
)

NON_NAME_STOPWORDS = {
    "无", "略", "待定", "待填", "不详", "暂无", "本人", "个人", "公司", "单位", "见附件",
    "详见", "先生", "女士", "律师", "自然人", "法人", "企业", "双方", "各方", "其他",
    "以下", "同上", "未约定", "未填写", "执行董事", "董事长", "总经理", "负责人",
}

RESIDUAL_TITLE_RE = re.compile(
    r"(?:[王李张刘陈杨黄赵周吴徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦傅方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤]总|"
    r"[王李张刘陈杨黄赵周吴徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦傅方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤]{1}(?:先生|女士|律师|法官|经理))"
)

HIGH_SENSITIVITY_RE = re.compile(r"国家秘密|绝密|机密|核心技术秘密|未成年人|刑事侦查|不公开审理")

CHUNK_BREAK_TAGS = {
    f"{{{W_NS}}}br",
    f"{{{W_NS}}}cr",
    f"{{{W_NS}}}tab",
    f"{{{W_NS}}}drawing",
    f"{{{W_NS}}}pict",
    f"{{{W_NS}}}object",
    f"{{{W_NS}}}sym",
    f"{{{W_NS}}}del",
    f"{{{W_NS}}}footnoteReference",
    f"{{{W_NS}}}endnoteReference",
    f"{{{W_NS}}}commentReference",
}


class RedactionContext:
    """保持全文（含正文、表格、页眉页脚、批注）脱敏编号全局一致。"""

    def __init__(
        self,
        custom_names: Iterable[str],
        custom_orgs: Iterable[str],
        custom_addrs: Iterable[str] = (),
        custom_amounts: Iterable[str] = (),
        auto_orgs: bool = True,
        auto_labeled_names: bool = True,
    ) -> None:
        self.custom_orgs = sorted({x.strip() for x in custom_orgs if x.strip()}, key=len, reverse=True)
        self.custom_names = sorted({x.strip() for x in custom_names if x.strip()}, key=len, reverse=True)
        self.custom_addrs = sorted({x.strip() for x in custom_addrs if x.strip()}, key=len, reverse=True)
        self.custom_amounts = sorted({x.strip() for x in custom_amounts if x.strip()}, key=len, reverse=True)
        self.auto_orgs = auto_orgs
        self.auto_labeled_names = auto_labeled_names
        self.value_to_tag: dict[str, str] = {}
        self.counts: dict[str, int] = {}

    def get_tag(self, category: str, raw: str) -> str:
        if raw in self.value_to_tag:
            return self.value_to_tag[raw]
        self.counts[category] = self.counts.get(category, 0) + 1
        tag = f"[{category}-{self.counts[category]:02d}]"
        self.value_to_tag[raw] = tag
        return tag

    def tag_to_value(self) -> dict[str, str]:
        return {tag: raw for raw, tag in self.value_to_tag.items()}

    def find_spans(self, text: str) -> list[tuple[int, int, str]]:
        """在原始文本上一次性收集所有不重叠替换区间（杜绝已替换标签被二次误伤）。"""
        if not text:
            return []

        candidates: list[tuple[int, int, int, str, str]] = []
        # priority 越小优先级越高：显式机构(0) > 显式人名(1) > 显式地址(2) > 显式金额(3) > 自动机构(4) > 标签人名(5) > 正则(6)
        for literal in self.custom_orgs:
            for m in re.finditer(re.escape(literal), text):
                candidates.append((0, -(m.end() - m.start()), m.start(), "主体机构", m.group(0)))

        for literal in self.custom_names:
            for m in re.finditer(re.escape(literal), text):
                candidates.append((1, -(m.end() - m.start()), m.start(), "自然人", m.group(0)))

        for literal in self.custom_addrs:
            for m in re.finditer(re.escape(literal), text):
                candidates.append((2, -(m.end() - m.start()), m.start(), "地址", m.group(0)))

        for literal in self.custom_amounts:
            for m in re.finditer(re.escape(literal), text):
                candidates.append((3, -(m.end() - m.start()), m.start(), "核心金额", m.group(0)))

        if self.auto_orgs:
            for m in ORG_PATTERN.finditer(text):
                raw = m.group(0)
                start = m.start()
                stripped = ORG_LEAD_PREFIX_RE.sub("", raw)
                if not stripped:
                    continue
                shift = len(raw) - len(stripped)
                if stripped in GENERIC_ORG_WORDS:
                    continue
                prefix_part = re.sub(
                    r"(?:有限责任公司|股份有限公司|集团有限公司|有限公司|律师事务所|会计师事务所|普通合伙企业|有限合伙企业|合伙企业|分公司)$",
                    "",
                    stripped,
                )
                if len(prefix_part) < 2:
                    continue
                candidates.append((4, -len(stripped), start + shift, "主体机构", stripped))

        if self.auto_labeled_names:
            for m in LABELED_NAME_RE.finditer(text):
                name = m.group(1).strip()
                if name and name not in NON_NAME_STOPWORDS:
                    candidates.append((5, -len(name), m.start(1), "自然人", name))

        for category, pattern in REGEX_RULES:
            for m in pattern.finditer(text):
                candidates.append((6, -(m.end() - m.start()), m.start(), category, m.group(0)))

        # 按优先级与长度挑选不重叠区间
        candidates.sort(key=lambda item: (item[0], item[1], item[2]))
        occupied: list[tuple[int, int]] = []
        chosen: list[tuple[int, int, str, str]] = []
        for _prio, _neg_len, start, cat, raw in candidates:
            end = start + len(raw)
            if any(not (end <= o_start or start >= o_end) for o_start, o_end in occupied):
                continue
            occupied.append((start, end))
            chosen.append((start, end, cat, raw))

        # 按文档阅读顺序从左到右分配编号，再返回有序区间供从右向左替换
        chosen.sort(key=lambda item: item[0])
        return [(start, end, self.get_tag(cat, raw)) for start, end, cat, raw in chosen]


def apply_spans_to_text(text: str, spans: list[tuple[int, int, str]]) -> str:
    if not spans:
        return text
    parts: list[str] = []
    cursor = 0
    for start, end, repl in spans:
        parts.append(text[cursor:start])
        parts.append(repl)
        cursor = end
    parts.append(text[cursor:])
    return "".join(parts)


def redact_text(
    text: str,
    custom_names: list[str],
    custom_orgs: list[str],
    custom_addrs: list[str] | None = None,
    custom_amounts: list[str] | None = None,
    auto_orgs: bool = True,
    auto_labeled_names: bool = True,
) -> tuple[str, dict[str, str], dict[str, int]]:
    ctx = RedactionContext(
        custom_names=custom_names,
        custom_orgs=custom_orgs,
        custom_addrs=custom_addrs or (),
        custom_amounts=custom_amounts or (),
        auto_orgs=auto_orgs,
        auto_labeled_names=auto_labeled_names,
    )
    spans = ctx.find_spans(text)
    return apply_spans_to_text(text, spans), ctx.tag_to_value(), ctx.counts


def find_restore_spans(text: str, tag_to_value: dict[str, str]) -> list[tuple[int, int, str]]:
    if not text or not tag_to_value:
        return []
    ordered_tags = sorted(tag_to_value.keys(), key=len, reverse=True)
    pattern = re.compile("|".join(re.escape(k) for k in ordered_tags))
    return [(m.start(), m.end(), tag_to_value[m.group(0)]) for m in pattern.finditer(text)]


def restore_text(text: str, tag_to_value: dict[str, str]) -> tuple[str, int]:
    spans = find_restore_spans(text, tag_to_value)
    return apply_spans_to_text(text, spans), len(spans)


def _register_xml_namespaces(xml_bytes: bytes) -> None:
    """保留源 XML 中的全部命名空间前缀，确保 mc:Ignorable 与 Word/WPS 兼容性。"""
    try:
        for _event, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
            if prefix and uri:
                ET.register_namespace(prefix, uri)
    except ET.ParseError:
        pass


def _collect_paragraph_chunks(p_elem: ET.Element, target_text_tag: str) -> list[list[ET.Element]]:
    """收集段落内连续文本节点分片（不跨嵌套段落、不跨换行/制表/修订删除边界）。"""
    chunks: list[list[ET.Element]] = []
    current: list[ET.Element] = []

    def flush() -> None:
        nonlocal current
        if current:
            chunks.append(current)
            current = []

    def walk(node: ET.Element, is_root: bool = False) -> None:
        if not is_root and node.tag == f"{{{W_NS}}}p":
            flush()
            return
        if not is_root and node.tag in CHUNK_BREAK_TAGS:
            flush()
            return
        if node.tag == target_text_tag:
            current.append(node)
            return
        for child in node:
            walk(child, is_root=False)

    walk(p_elem, is_root=True)
    flush()
    return chunks


def _apply_spans_to_t_chunk(t_nodes: list[ET.Element], spans: list[tuple[int, int, str]]) -> int:
    """在保留原有 <w:rPr> 样式的前提下，对跨 run 文本切片执行精准替换。"""
    if not t_nodes or not spans:
        return 0

    segments: list[tuple[int, int, ET.Element]] = []
    pos = 0
    for node in t_nodes:
        val = node.text or ""
        end = pos + len(val)
        segments.append((pos, end, node))
        pos = end

    # 从右向左替换，确保左侧尚未处理的偏移量完全不变
    for start, end, repl in reversed(spans):
        first_idx = None
        last_idx = None
        for idx, (s_start, s_end, _node) in enumerate(segments):
            if s_end > start and s_start < end:
                if first_idx is None:
                    first_idx = idx
                last_idx = idx
        if first_idx is None or last_idx is None:
            continue

        f_start, _f_end, f_node = segments[first_idx]
        f_text = f_node.text or ""
        prefix = f_text[: start - f_start]

        l_start, _l_end, l_node = segments[last_idx]
        l_text = l_node.text or ""
        suffix = l_text[end - l_start :]

        if first_idx == last_idx:
            f_node.text = prefix + repl + suffix
        else:
            f_node.text = prefix + repl
            for mid_idx in range(first_idx + 1, last_idx):
                segments[mid_idx][2].text = ""
            l_node.text = suffix

    for node in t_nodes:
        txt = node.text or ""
        if txt and (txt[0].isspace() or txt[-1].isspace()):
            node.set(XML_SPACE, "preserve")
    return len(spans)


def _docx_target_xml_names(namelist: list[str]) -> list[str]:
    targets: list[str] = []
    for name in namelist:
        if name == "word/document.xml":
            targets.append(name)
        elif re.fullmatch(r"word/(?:header|footer)\d+\.xml", name):
            targets.append(name)
        elif name in {"word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"}:
            targets.append(name)
    return targets


def _extract_docx_plain_text(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

    def para_text(p_elem: ET.Element) -> str:
        parts: list[str] = []
        for node in p_elem.iter():
            if node.tag == f"{{{W_NS}}}t" and node.text:
                parts.append(node.text)
            elif node.tag == f"{{{W_NS}}}tab":
                parts.append("\t")
            elif node.tag in (f"{{{W_NS}}}br", f"{{{W_NS}}}cr"):
                parts.append("\n")
        return "".join(parts)

    body = root.find(f"{{{W_NS}}}body")
    if body is None:
        return ""
    lines: list[str] = []
    for child in body:
        if child.tag == f"{{{W_NS}}}p":
            txt = para_text(child).strip()
            if txt:
                lines.append(txt)
        elif child.tag == f"{{{W_NS}}}tbl":
            for tr in child.findall(f"{{{W_NS}}}tr"):
                cells = []
                for tc in tr.findall(f"{{{W_NS}}}tc"):
                    c_lines = [para_text(p).strip() for p in tc.findall(f"{{{W_NS}}}p")]
                    cells.append(" / ".join(x for x in c_lines if x))
                row_txt = " | ".join(cells).strip(" |")
                if row_txt:
                    lines.append(row_txt)
    return "\n".join(lines)


def _analyze_residual_risks(text: str, has_revisions: bool = False, has_comments: bool = False) -> list[str]:
    warnings: list[str] = []
    if has_revisions:
        warnings.append("原 .docx 包含修订留痕（w:ins/w:del），建议脱敏后在 Word 中检查是否残留历史修订作者信息。")
    if has_comments:
        warnings.append("原 .docx 包含批注（comments.xml），虽已同步脱敏文本，仍建议检查批注作者姓名属性。")
    if HIGH_SENSITIVITY_RE.search(text):
        warnings.append("高敏预警：文本中出现「国家秘密/绝密/机密/商业秘密/未成年人/刑事侦查/不公开审理」等字样，请确认是否禁止上传公网 AI。")
    title_hits = sorted(set(RESIDUAL_TITLE_RE.findall(text)))
    if title_hits:
        warnings.append(f"疑似称谓反推风险：检测到未替换称谓（示例数量 {len(title_hits)} 处，如「{title_hits[0]}」），若可通过上下文定位当事人，建议加入 --names 脱敏。")
    return warnings


def process_docx_redact(in_path: Path, out_path: Path, ctx: RedactionContext) -> tuple[dict[str, int], list[str], str]:
    with zipfile.ZipFile(in_path, "r") as zin:
        namelist = zin.namelist()
        all_files = {name: zin.read(name) for name in namelist}

    has_comments = "word/comments.xml" in all_files
    has_revisions = False
    text_samples: list[str] = []

    for xml_name in _docx_target_xml_names(namelist):
        raw_bytes = all_files[xml_name]
        _register_xml_namespaces(raw_bytes)
        root = ET.fromstring(raw_bytes)
        if root.find(f".//{{{W_NS}}}ins") is not None or root.find(f".//{{{W_NS}}}del") is not None:
            has_revisions = True

        # 先处理正常文本节点 <w:t>
        for p_elem in root.iter(f"{{{W_NS}}}p"):
            for chunk in _collect_paragraph_chunks(p_elem, f"{{{W_NS}}}t"):
                joined = "".join(n.text or "" for n in chunk)
                spans = ctx.find_spans(joined)
                _apply_spans_to_t_chunk(chunk, spans)
                text_samples.append(apply_spans_to_text(joined, spans))

        # 再处理修订删除文本节点 <w:delText>（防止隐藏删除内容泄露隐私）
        for del_elem in root.iter(f"{{{W_NS}}}del"):
            del_nodes = [n for n in del_elem.iter(f"{{{W_NS}}}delText")]
            if del_nodes:
                joined = "".join(n.text or "" for n in del_nodes)
                spans = ctx.find_spans(joined)
                _apply_spans_to_t_chunk(del_nodes, spans)

        # 脱敏修订/批注作者属性（w:author / w:initials）
        author_attr = f"{{{W_NS}}}author"
        initials_attr = f"{{{W_NS}}}initials"
        for elem in root.iter():
            author_val = elem.attrib.get(author_attr)
            if author_val and not author_val.startswith("["):
                elem.attrib[author_attr] = ctx.get_tag("自然人", author_val)
            if initials_attr in elem.attrib:
                elem.attrib[initials_attr] = "RD"

        all_files[xml_name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    # 脱敏文档属性元数据（docProps/core.xml 中的创建者/最后修改者）
    if "docProps/core.xml" in all_files:
        raw_core = all_files["docProps/core.xml"]
        _register_xml_namespaces(raw_core)
        core_root = ET.fromstring(raw_core)
        for tag_suffix in ("creator", "lastModifiedBy"):
            for node in core_root.iter():
                if node.tag.endswith(f"}}{tag_suffix}") or node.tag == tag_suffix:
                    if node.text and node.text.strip():
                        node.text = ctx.get_tag("自然人", node.text.strip())
        all_files["docProps/core.xml"] = ET.tostring(core_root, encoding="utf-8", xml_declaration=True)

    if out_path.suffix.lower() == ".docx":
        out_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in all_files.items():
                zout.writestr(name, data)
    else:
        # 输出为纯文本时，写入脱敏后的临时 docx 再提取段落结构，保持阅读顺序
        out_path.parent.mkdir(parents=True, exist_ok=True)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zmem:
            for name, data in all_files.items():
                zmem.writestr(name, data)
        buf.seek(0)
        with zipfile.ZipFile(buf, "r") as zrd:
            root = ET.fromstring(zrd.read("word/document.xml"))
            body = root.find(f"{{{W_NS}}}body")
            lines = []
            if body is not None:
                for child in body:
                    if child.tag == f"{{{W_NS}}}p":
                        t = "".join(n.text or "" for n in child.iter(f"{{{W_NS}}}t")).strip()
                        if t:
                            lines.append(t)
                    elif child.tag == f"{{{W_NS}}}tbl":
                        for tr in child.findall(f"{{{W_NS}}}tr"):
                            cells = []
                            for tc in tr.findall(f"{{{W_NS}}}tc"):
                                ps = ["".join(n.text or "" for n in p.iter(f"{{{W_NS}}}t")).strip() for p in tc.findall(f"{{{W_NS}}}p")]
                                cells.append(" / ".join(x for x in ps if x))
                            rt = " | ".join(cells).strip(" |")
                            if rt:
                                lines.append(rt)
            out_path.write_text("\n".join(lines), encoding="utf-8")

    joined_after = "\n".join(text_samples)
    warnings = _analyze_residual_risks(joined_after, has_revisions=has_revisions, has_comments=has_comments)
    return ctx.counts, warnings, joined_after


def process_docx_restore(in_path: Path, out_path: Path, tag_to_value: dict[str, str]) -> int:
    with zipfile.ZipFile(in_path, "r") as zin:
        namelist = zin.namelist()
        all_files = {name: zin.read(name) for name in namelist}

    restored_hits = 0
    for xml_name in _docx_target_xml_names(namelist):
        raw_bytes = all_files[xml_name]
        _register_xml_namespaces(raw_bytes)
        root = ET.fromstring(raw_bytes)

        for p_elem in root.iter(f"{{{W_NS}}}p"):
            for chunk in _collect_paragraph_chunks(p_elem, f"{{{W_NS}}}t"):
                joined = "".join(n.text or "" for n in chunk)
                spans = find_restore_spans(joined, tag_to_value)
                restored_hits += _apply_spans_to_t_chunk(chunk, spans)

        for del_elem in root.iter(f"{{{W_NS}}}del"):
            del_nodes = [n for n in del_elem.iter(f"{{{W_NS}}}delText")]
            if del_nodes:
                joined = "".join(n.text or "" for n in del_nodes)
                spans = find_restore_spans(joined, tag_to_value)
                restored_hits += _apply_spans_to_t_chunk(del_nodes, spans)

        author_attr = f"{{{W_NS}}}author"
        for elem in root.iter():
            author_val = elem.attrib.get(author_attr)
            if author_val and author_val in tag_to_value:
                elem.attrib[author_attr] = tag_to_value[author_val]
                restored_hits += 1

        all_files[xml_name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    if "docProps/core.xml" in all_files:
        raw_core = all_files["docProps/core.xml"]
        _register_xml_namespaces(raw_core)
        core_root = ET.fromstring(raw_core)
        for tag_suffix in ("creator", "lastModifiedBy"):
            for node in core_root.iter():
                if (node.tag.endswith(f"}}{tag_suffix}") or node.tag == tag_suffix) and node.text:
                    txt = node.text.strip()
                    if txt in tag_to_value:
                        node.text = tag_to_value[txt]
                        restored_hits += 1
        all_files["docProps/core.xml"] = ET.tostring(core_root, encoding="utf-8", xml_declaration=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in all_files.items():
            zout.writestr(name, data)
    return restored_hits


def main() -> int:
    parser = argparse.ArgumentParser(description="律嗒本地法律文本与 .docx 合同脱敏及无损还原工具 v2.0")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_red = sub.add_parser("redact", help="执行本地脱敏（支持 .docx / .txt / .md）")
    p_red.add_argument("--input", required=True, help="原始文件路径（.docx / .txt / .md）")
    p_red.add_argument("--output", required=True, help="脱敏后输出文件路径（.docx / .txt / .md）")
    p_red.add_argument("--map", required=True, help="本地可逆映射表 JSON 路径（切勿上传公网）")
    p_red.add_argument("--names", default="", help="逗号分隔的自然人姓名列表（可选）")
    p_red.add_argument("--orgs", default="", help="逗号分隔的公司/机构名称列表（可选）")
    p_red.add_argument("--addrs", default="", help="逗号分隔的详细地址/项目代号列表（可选）")
    p_red.add_argument("--amounts", default="", help="需隐藏的涉密金额列表（支持分号/竖线/逗号分隔，自动保留千分位逗号如 500,000.00 元）")
    p_red.add_argument("--no-auto-orgs", action="store_true", help="关闭自动公司名称识别")
    p_red.add_argument("--no-auto-labeled-names", action="store_true", help="关闭固定标签后人名自动识别")

    p_res = sub.add_parser("restore", help="根据本地映射表无损还原占位符（支持 .docx / .txt / .md）")
    p_res.add_argument("--input", required=True, help="AI 生成的含占位符文书路径（.docx / .txt / .md）")
    p_res.add_argument("--map", required=True, help="本地映射表 JSON 路径")
    p_res.add_argument("--output", required=True, help="还原后的最终文书路径")

    p_ext = sub.add_parser("extract", help="只读提取 .docx 或文本文件纯文本内容")
    p_ext.add_argument("--input", required=True, help="文件路径（.docx / .txt / .md）")

    args = parser.parse_args()

    if args.cmd == "extract":
        in_path = Path(args.input).expanduser().resolve()
        if not in_path.is_file():
            print(f"[ERROR] 文件不存在: {in_path}", file=sys.stderr)
            return 1
        if in_path.suffix.lower() == ".docx":
            print(_extract_docx_plain_text(in_path))
        else:
            print(in_path.read_text(encoding="utf-8"))
        return 0

    if args.cmd == "redact":
        in_path = Path(args.input).expanduser().resolve()
        if not in_path.is_file():
            print(f"[ERROR] 文件不存在: {in_path}", file=sys.stderr)
            return 1

        out_path = Path(args.output).expanduser().resolve()
        map_path = Path(args.map).expanduser().resolve()

        names = [x.strip() for x in re.split(r"[,，;；|]+", args.names) if x.strip()]
        orgs = [x.strip() for x in re.split(r"[,，;；|]+", args.orgs) if x.strip()]
        addrs = [x.strip() for x in re.split(r"[,，;；|]+", args.addrs) if x.strip()]
        # 金额切分保护千分位逗号（如 500,000.00 元 / 1,234,567元 不会被截断）
        amounts = [
            x.strip()
            for x in re.split(r"[;；|\n，]+|(?<!\d),|,(?!\d{3}(?:[^\d]|$))", args.amounts)
            if x.strip()
        ]

        ctx = RedactionContext(
            custom_names=names,
            custom_orgs=orgs,
            custom_addrs=addrs,
            custom_amounts=amounts,
            auto_orgs=not args.no_auto_orgs,
            auto_labeled_names=not args.no_auto_labeled_names,
        )

        if in_path.suffix.lower() == ".docx":
            counts, warnings, _ = process_docx_redact(in_path, out_path, ctx)
            mapping = ctx.tag_to_value()
        else:
            raw_text = in_path.read_text(encoding="utf-8")
            spans = ctx.find_spans(raw_text)
            safe_text = apply_spans_to_text(raw_text, spans)
            mapping = ctx.tag_to_value()
            counts = ctx.counts
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(safe_text, encoding="utf-8")
            warnings = _analyze_residual_risks(safe_text)

        map_path.parent.mkdir(parents=True, exist_ok=True)
        map_path.write_text(json.dumps(mapping, ensure_ascii=False, indent=2), encoding="utf-8")

        print(json.dumps({
            "status": "ok",
            "mode": "docx" if in_path.suffix.lower() == ".docx" else "text",
            "output": str(out_path),
            "map_file": str(map_path),
            "redacted_counts": counts,
            "total_items": sum(counts.values()),
            "warnings": warnings,
        }, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "restore":
        in_path = Path(args.input).expanduser().resolve()
        map_path = Path(args.map).expanduser().resolve()
        if not in_path.is_file() or not map_path.is_file():
            print("[ERROR] 输入文件或映射表文件不存在", file=sys.stderr)
            return 1

        raw_map = json.loads(map_path.read_text(encoding="utf-8"))
        mapping: dict[str, str] = raw_map["mapping"] if isinstance(raw_map, dict) and "mapping" in raw_map else raw_map
        out_path = Path(args.output).expanduser().resolve()

        if in_path.suffix.lower() == ".docx":
            if out_path.suffix.lower() != ".docx":
                safe_text = _extract_docx_plain_text(in_path)
                restored, count = restore_text(safe_text, mapping)
                out_path.parent.mkdir(parents=True, exist_ok=True)
                out_path.write_text(restored, encoding="utf-8")
            else:
                count = process_docx_restore(in_path, out_path, mapping)
        else:
            safe_text = in_path.read_text(encoding="utf-8")
            restored, count = restore_text(safe_text, mapping)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(restored, encoding="utf-8")

        print(json.dumps({
            "status": "ok",
            "mode": "docx" if in_path.suffix.lower() == ".docx" else "text",
            "output": str(out_path),
            "restored_occurrences": count,
        }, ensure_ascii=False, indent=2))
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
