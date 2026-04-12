<?xml version="1.0" encoding="UTF-8"?>
<!--
  MML2OMML.xsl - MathML to Office Math Markup Language (OMML) converter

  This is a placeholder. For full formula support, replace this file with
  the official Microsoft MML2OMML.xsl stylesheet.

  To obtain it:
  - Windows: Copy from C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL
  - macOS: Copy from /Applications/Microsoft Word.app/Contents/Resources/MML2OMML.XSL
  - Or download from Microsoft's documentation

  Without this file, formulas will render as text placeholders.
-->
<xsl:stylesheet version="1.0"
  xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
  xmlns:mml="http://www.w3.org/1998/Math/MathML">

  <xsl:output method="xml" encoding="UTF-8"/>

  <!-- Default: pass through as OMML oMath -->
  <xsl:template match="/">
    <m:oMath>
      <xsl:apply-templates/>
    </m:oMath>
  </xsl:template>

  <!-- MathML mi (identifier) → OMML r -->
  <xsl:template match="mml:mi">
    <m:r>
      <m:rPr><m:sty m:val="i"/></m:rPr>
      <m:t><xsl:value-of select="."/></m:t>
    </m:r>
  </xsl:template>

  <!-- MathML mn (number) → OMML r -->
  <xsl:template match="mml:mn">
    <m:r>
      <m:t><xsl:value-of select="."/></m:t>
    </m:r>
  </xsl:template>

  <!-- MathML mo (operator) → OMML r -->
  <xsl:template match="mml:mo">
    <m:r>
      <m:t><xsl:value-of select="."/></m:t>
    </m:r>
  </xsl:template>

  <!-- MathML msup (superscript) → OMML sSup -->
  <xsl:template match="mml:msup">
    <m:sSup>
      <m:e><xsl:apply-templates select="*[1]"/></m:e>
      <m:sup><xsl:apply-templates select="*[2]"/></m:sup>
    </m:sSup>
  </xsl:template>

  <!-- MathML msub (subscript) → OMML sSub -->
  <xsl:template match="mml:msub">
    <m:sSub>
      <m:e><xsl:apply-templates select="*[1]"/></m:e>
      <m:sub><xsl:apply-templates select="*[2]"/></m:sub>
    </m:sSub>
  </xsl:template>

  <!-- MathML mfrac → OMML f -->
  <xsl:template match="mml:mfrac">
    <m:f>
      <m:num><xsl:apply-templates select="*[1]"/></m:num>
      <m:den><xsl:apply-templates select="*[2]"/></m:den>
    </m:f>
  </xsl:template>

  <!-- MathML msqrt → OMML rad -->
  <xsl:template match="mml:msqrt">
    <m:rad>
      <m:radPr><m:degHide m:val="1"/></m:radPr>
      <m:deg/>
      <m:e><xsl:apply-templates/></m:e>
    </m:rad>
  </xsl:template>

  <!-- MathML mrow → pass through children -->
  <xsl:template match="mml:mrow">
    <xsl:apply-templates/>
  </xsl:template>

  <!-- MathML math root → pass through -->
  <xsl:template match="mml:math">
    <xsl:apply-templates/>
  </xsl:template>

  <!-- Default text nodes -->
  <xsl:template match="text()">
    <xsl:if test="normalize-space(.)">
      <m:r><m:t><xsl:value-of select="normalize-space(.)"/></m:t></m:r>
    </xsl:if>
  </xsl:template>

</xsl:stylesheet>
