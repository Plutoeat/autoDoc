"""Ruby text (phonetic guide / 拼音) XML builder."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_ruby(base_text: str, ruby_text: str,
               ruby_size_half_points: int = 12,
               ruby_align: str = "center",
               base_size_half_points: int = 24) -> etree._Element:
    """Build a ruby element for phonetic annotation.

    <w:ruby>
      <w:rubyPr>
        <w:rubyAlign w:val="center"/>
        <w:hps w:val="12"/>        (ruby text size in half-points)
        <w:hpsRaise w:val="22"/>   (raise amount)
        <w:hpsBaseText w:val="24"/> (base text size in half-points)
        <w:lid w:val="zh-CN"/>
      </w:rubyPr>
      <w:rt><w:r><w:rPr><w:sz w:val="12"/></w:rPr><w:t>pinyin</w:t></w:r></w:rt>
      <w:rubyBase><w:r><w:t>汉字</w:t></w:r></w:rubyBase>
    </w:ruby>
    """
    ruby = make_element('w:ruby')

    # Ruby properties
    rpr = sub_element(ruby, 'w:rubyPr')
    sub_element(rpr, 'w:rubyAlign', {qn('w:val'): ruby_align})
    sub_element(rpr, 'w:hps', {qn('w:val'): str(ruby_size_half_points)})
    sub_element(rpr, 'w:hpsRaise', {qn('w:val'): str(ruby_size_half_points + 2)})
    sub_element(rpr, 'w:hpsBaseText', {qn('w:val'): str(base_size_half_points)})
    sub_element(rpr, 'w:lid', {qn('w:val'): 'zh-CN'})

    # Ruby text (annotation)
    rt = sub_element(ruby, 'w:rt')
    rt_r = sub_element(rt, 'w:r')
    rt_rpr = sub_element(rt_r, 'w:rPr')
    sub_element(rt_rpr, 'w:sz', {qn('w:val'): str(ruby_size_half_points)})
    sub_element(rt_r, 'w:t', text=ruby_text)

    # Ruby base text
    rb = sub_element(ruby, 'w:rubyBase')
    rb_r = sub_element(rb, 'w:r')
    sub_element(rb_r, 'w:t', text=base_text)

    return ruby
