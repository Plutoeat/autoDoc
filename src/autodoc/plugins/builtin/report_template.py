"""Report template plugin."""
from autodoc.plugins.base import TemplatePlugin


class ReportTemplatePlugin(TemplatePlugin):
    @property
    def name(self) -> str:
        return "报告"

    @property
    def description(self) -> str:
        return "通用报告模板"

    def default_config_yaml(self) -> str:
        return '''
version: "1.0"
document:
  type: "report"
  page:
    size: "A4"
    orientation: "portrait"
    margins:
      top: 2.54
      bottom: 2.54
      left: 3.18
      right: 3.18
      header_distance: 1.5
      footer_distance: 1.75
  styles:
    - name: "报告标题"
      method: "add"
      base_style: "Heading 1"
      font:
        cn: "黑体"
        size: "二号"
      paragraph:
        alignment: "居中"
        space_before: 12
        space_after: 12
        line_spacing_rule: "1.5 倍行距"
    - name: "报告一级标题"
      method: "add"
      base_style: "Heading 1"
      font:
        cn: "黑体"
        size: "三号"
      paragraph:
        alignment: "左对齐"
        space_before: 6
        space_after: 6
        line_spacing_rule: "1.5 倍行距"
    - name: "报告二级标题"
      method: "add"
      base_style: "Heading 2"
      font:
        cn: "黑体"
        size: "四号"
      paragraph:
        alignment: "左对齐"
        space_before: 6
        space_after: 6
        line_spacing_rule: "1.5 倍行距"
    - name: "Normal"
      method: "modify"
      font:
        cn: "宋体"
        en: "Times New Roman"
        size: "小四"
      paragraph:
        alignment: "两端对齐"
        first_line_indent: "2chars"
        line_spacing_rule: "1.5 倍行距"
  content:
    - type: "heading"
      text: "报告标题"
      level: 1
      style: "报告标题"
    - type: "heading"
      text: "一、概述"
      level: 1
      style: "报告一级标题"
    - type: "paragraph"
      text: "请在此输入概述内容"
      style: "Normal"
    - type: "heading"
      text: "二、主要内容"
      level: 1
      style: "报告一级标题"
    - type: "heading"
      text: "2.1 子章节"
      level: 2
      style: "报告二级标题"
    - type: "paragraph"
      text: "请在此输入正文内容"
      style: "Normal"
    - type: "heading"
      text: "三、总结"
      level: 1
      style: "报告一级标题"
    - type: "paragraph"
      text: "请在此输入总结内容"
      style: "Normal"
'''
