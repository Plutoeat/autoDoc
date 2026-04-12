"""Paper template plugin."""
from autodoc.plugins.base import TemplatePlugin


class PaperTemplatePlugin(TemplatePlugin):
    @property
    def name(self) -> str:
        return "论文"

    @property
    def description(self) -> str:
        return "学术论文模板"

    def default_config_yaml(self) -> str:
        return '''
version: "1.0"
document:
  type: "paper"
  page:
    size: "A4"
    orientation: "portrait"
    margins:
      top: 5.5
      bottom: 2.5
      left: 2.5
      right: 4.0
      header_distance: 4.5
      footer_distance: 1.8
  styles:
    - name: "摘要"
      method: "add"
      base_style: "Heading 1"
      font:
        cn: "黑体"
        size: "三号"
      paragraph:
        alignment: "居中"
        space_after: 11
        line_spacing_rule: "1.5 倍行距"
    - name: "论文标题 1"
      method: "add"
      base_style: "Heading 1"
      font:
        cn: "黑体"
        size: "三号"
      paragraph:
        alignment: "左对齐"
        space_after: 11
        line_spacing_rule: "1.5 倍行距"
    - name: "论文标题 2"
      method: "add"
      base_style: "Heading 2"
      font:
        cn: "黑体"
        size: "四号"
      paragraph:
        alignment: "左对齐"
        space_after: 11
        line_spacing_rule: "1.5 倍行距"
    - name: "论文标题 3"
      method: "add"
      base_style: "Heading 3"
      font:
        cn: "黑体"
        size: "小四"
      paragraph:
        alignment: "左对齐"
        space_after: 11
        line_spacing_rule: "1.5 倍行距"
    - name: "Normal"
      method: "modify"
      font:
        cn: "宋体"
        en: "Times New Roman"
        size: "小四"
      paragraph:
        alignment: "左对齐"
        first_line_indent: "2chars"
        line_spacing_rule: "固定值"
        line_spacing: 20
    - name: "关键词"
      method: "add"
      base_style: "Normal"
      font:
        cn: "黑体"
        size: "小四"
      paragraph:
        alignment: "两端对齐"
    - name: "图表公式"
      method: "add"
      base_style: "Normal"
      font:
        cn: "宋体"
        en: "Times New Roman"
        size: "五号"
      paragraph:
        alignment: "居中"
  content:
    - type: "heading"
      text: "摘    要"
      level: 1
      style: "摘要"
    - type: "paragraph"
      text: "请在此输入你的正文"
      style: "Normal"
    - type: "paragraph"
      text: "关键词：关键词1；关键词2；关键词3"
      style: "关键词"
    - type: "section"
      break_type: "odd_page"
    - type: "heading"
      text: "Abstract"
      level: 1
      style: "摘要"
    - type: "paragraph"
      text: "Please enter your text here"
      style: "Normal"
    - type: "paragraph"
      text: "Key Words: keyword1; keyword2; keyword3"
      style: "关键词"
    - type: "section"
      break_type: "odd_page"
    - type: "toc_insert"
    - type: "section"
      break_type: "odd_page"
    - type: "heading"
      text: "绪    论"
      level: 1
      style: "摘要"
    - type: "paragraph"
      text: "请在此输入你的绪论"
      style: "Normal"
    - type: "section"
      break_type: "odd_page"
    - type: "heading"
      text: "1 请在此输入你的一级标题"
      level: 1
      style: "论文标题 1"
    - type: "heading"
      text: "1.1 请在此输入你的二级标题"
      level: 2
      style: "论文标题 2"
    - type: "heading"
      text: "1.1.1 请在此输入你的三级标题"
      level: 3
      style: "论文标题 3"
    - type: "paragraph"
      text: "请在此输入你的论文正文"
      style: "Normal"
'''
