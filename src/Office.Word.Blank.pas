{ The parts of a new Word document. From blank.ts of packages/docx-engine.

  studio/golden/word-units.mts of arti-office writes this unit. Do not edit it. }
unit Office.Word.Blank;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

{ A document with one empty paragraph on A4, and the styles and lists that Word has }
function BlankWord(NowUtc: TDateTime): TBytes;
{ One part of it. Empty when there is no such part. }
function BlankPart(const Name: string): string;

implementation

uses
  Office.ZipArchive;

const
  Names: array[0..9] of string = (
    '[Content_Types].xml',
    '_rels/.rels',
    'word/_rels/document.xml.rels',
    'word/styles.xml',
    'word/numbering.xml',
    'word/settings.xml',
    'word/theme/theme1.xml',
    'docProps/core.xml',
    'docProps/app.xml',
    'word/document.xml');
  Texts: array[0..9] of string = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<Types xmlns="http://' +
    'schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" Con' +
    'tentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extens' +
    'ion="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" Con' +
    'tentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.ma' +
    'in+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlf' +
    'ormats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/number' +
    'ing.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml' +
    '.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vn' +
    'd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="' +
    '/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.t' +
    'heme+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.open' +
    'xmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" Cont' +
    'entType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></T' +
    'ypes>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<Relationships xmlns=' +
    '"http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId' +
    '1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeD' +
    'ocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.op' +
    'enxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docPro' +
    'ps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/office' +
    'Document/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relati' +
    'onships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<Relationships xmlns=' +
    '"http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId' +
    '1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"' +
    ' Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.or' +
    'g/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship' +
    ' Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships' +
    '/settings" Target="settings.xml"/><Relationship Id="rId4" Type="http://schemas.openx' +
    'mlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></' +
    'Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<w:styles xmlns:w="ht' +
    'tp://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDef' +
    'ault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Malgun Gothic" w:hAnsi="Calibri"' +
    '/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>' +
    '<w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:' +
    'docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:v' +
    'al="Normal"/><w:qFormat/></w:style><w:style w:type="table" w:default="1" w:styleId="' +
    'TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
    '<w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w' +
    '="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><' +
    'w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style><w:style w:type="' +
    'paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"' +
    '/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><' +
    'w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b' +
    '/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style><w:style w:type="paragraph' +
    '" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next' +
    ' w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing' +
    ' w:before="240" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w' +
    ':val="28"/><w:szCs w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:style' +
    'Id="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="N' +
    'ormal"/><w:uiPriority w:val="9"/><w:semiHidden/><w:unhideWhenUsed/><w:qFormat/><w:pP' +
    'r><w:keepNext/><w:spacing w:before="160" w:after="120"/><w:outlineLvl w:val="2"/></w' +
    ':pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style><w:style w' +
    ':type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="' +
    'Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:semiHidden/><w:unhideWh' +
    'enUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="120"/><w:' +
    'outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w' +
    ':rPr></w:style><w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="headi' +
    'ng 5"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><' +
    'w:semiHidden/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before' +
    '="160" w:after="120"/><w:outlineLvl w:val="4"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"' +
    '/><w:szCs w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Headi' +
    'ng6"><w:name w:val="heading 6"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><' +
    'w:uiPriority w:val="9"/><w:semiHidden/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keep' +
    'Next/><w:spacing w:before="160" w:after="120"/><w:outlineLvl w:val="5"/></w:pPr><w:r' +
    'Pr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style><w:style w:type="pa' +
    'ragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/><w:uiPriority w:val="1"/>' +
    '<w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></' +
    'w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:base' +
    'dOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w' +
    ':pPr><w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/><' +
    '/w:pPr><w:rPr><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs ' +
    'w:val="56"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:na' +
    'me w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriorit' +
    'y w:val="11"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr><w:color w' +
    ':val="595959" w:themeColor="text1" w:themeTint="A6"/><w:spacing w:val="15"/><w:sz w:' +
    'val="28"/><w:szCs w:val="28"/></w:rPr></w:style><w:style w:type="character" w:styleI' +
    'd="SubtleEmphasis"><w:name w:val="Subtle Emphasis"/><w:uiPriority w:val="19"/><w:qFo' +
    'rmat/><w:rPr><w:i/><w:iCs/><w:color w:val="404040" w:themeColor="text1" w:themeTint=' +
    '"BF"/></w:rPr></w:style><w:style w:type="character" w:styleId="Emphasis"><w:name w:v' +
    'al="Emphasis"/><w:uiPriority w:val="20"/><w:qFormat/><w:rPr><w:i/><w:iCs/></w:rPr></' +
    'w:style><w:style w:type="character" w:styleId="IntenseEmphasis"><w:name w:val="Inten' +
    'se Emphasis"/><w:uiPriority w:val="21"/><w:qFormat/><w:rPr><w:i/><w:iCs/><w:color w:' +
    'val="2F5496" w:themeColor="accent1" w:themeShade="BF"/></w:rPr></w:style><w:style w:' +
    'type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:uiPriority w:val="22"' +
    '/><w:qFormat/><w:rPr><w:b/><w:bCs/></w:rPr></w:style><w:style w:type="paragraph" w:s' +
    'tyleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Norm' +
    'al"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="200" w:after=' +
    '"480"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040" w:' +
    'themeColor="text1" w:themeTint="BF"/></w:rPr></w:style><w:style w:type="paragraph" w' +
    ':styleId="IntenseQuote"><w:name w:val="Intense Quote"/><w:basedOn w:val="Normal"/><w' +
    ':next w:val="Normal"/><w:uiPriority w:val="30"/><w:qFormat/><w:pPr><w:pBdr><w:top w:' +
    'val="single" w:sz="4" w:space="10" w:color="2F5496" w:themeColor="accent1" w:themeSh' +
    'ade="BF"/><w:bottom w:val="single" w:sz="4" w:space="10" w:color="2F5496" w:themeCol' +
    'or="accent1" w:themeShade="BF"/></w:pBdr><w:spacing w:before="360" w:after="440"/><w' +
    ':ind w:left="864" w:right="864"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:iCs/>' +
    '<w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/></w:rPr></w:style>' +
    '<w:style w:type="character" w:styleId="SubtleReference"><w:name w:val="Subtle Refere' +
    'nce"/><w:uiPriority w:val="31"/><w:qFormat/><w:rPr><w:smallCaps/><w:color w:val="5A5' +
    'A5A" w:themeColor="text1" w:themeTint="A5"/></w:rPr></w:style><w:style w:type="chara' +
    'cter" w:styleId="IntenseReference"><w:name w:val="Intense Reference"/><w:uiPriority ' +
    'w:val="32"/><w:qFormat/><w:rPr><w:b/><w:bCs/><w:smallCaps/><w:color w:val="2F5496" w' +
    ':themeColor="accent1" w:themeShade="BF"/><w:spacing w:val="5"/></w:rPr></w:style><w:' +
    'style w:type="character" w:styleId="BookTitle"><w:name w:val="Book Title"/><w:uiPrio' +
    'rity w:val="33"/><w:qFormat/><w:rPr><w:b/><w:bCs/><w:i/><w:iCs/><w:spacing w:val="5"' +
    '/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:' +
    'val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qForma' +
    't/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style><w:style w:ty' +
    'pe="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:va' +
    'l="0563C1"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="paragraph" w:sty' +
    'leId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"' +
    '/><w:pPr><w:spacing w:after="100"/></w:pPr></w:style><w:style w:type="paragraph" w:s' +
    'tyleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Norma' +
    'l"/><w:pPr><w:spacing w:after="100"/><w:ind w:left="220"/></w:pPr></w:style><w:style' +
    ' w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/><w:basedOn w:val="Normal' +
    '"/><w:next w:val="Normal"/><w:pPr><w:spacing w:after="100"/><w:ind w:left="440"/></w' +
    ':pPr></w:style><w:style w:type="paragraph" w:styleId="TOC4"><w:name w:val="toc 4"/><' +
    'w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:spacing w:after="100"/><' +
    'w:ind w:left="660"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="TOC5"><' +
    'w:name w:val="toc 5"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:s' +
    'pacing w:after="100"/><w:ind w:left="880"/></w:pPr></w:style><w:style w:type="paragr' +
    'aph" w:styleId="TOC6"><w:name w:val="toc 6"/><w:basedOn w:val="Normal"/><w:next w:va' +
    'l="Normal"/><w:pPr><w:spacing w:after="100"/><w:ind w:left="1100"/></w:pPr></w:style' +
    '><w:style w:type="paragraph" w:styleId="TOC7"><w:name w:val="toc 7"/><w:basedOn w:va' +
    'l="Normal"/><w:next w:val="Normal"/><w:pPr><w:spacing w:after="100"/><w:ind w:left="' +
    '1320"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="TOC8"><w:name w:val=' +
    '"toc 8"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:spacing w:afte' +
    'r="100"/><w:ind w:left="1540"/></w:pPr></w:style><w:style w:type="paragraph" w:style' +
    'Id="TOC9"><w:name w:val="toc 9"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>' +
    '<w:pPr><w:spacing w:after="100"/><w:ind w:left="1760"/></w:pPr></w:style></w:styles>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<w:numbering xmlns:w=' +
    '"http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abst' +
    'ractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvl' +
    'Text w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="' +
    '360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/><' +
    '/w:rPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lv' +
    'lText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging' +
    '="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/' +
    '></w:rPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:' +
    'lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2160" w:hangi' +
    'ng="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default' +
    '"/></w:rPr></w:lvl><w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="bullet"/><' +
    'w:lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2880" w:han' +
    'ging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="defau' +
    'lt"/></w:rPr></w:lvl><w:lvl w:ilvl="4"><w:start w:val="1"/><w:numFmt w:val="bullet"/' +
    '><w:lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="3600" w:h' +
    'anging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="def' +
    'ault"/></w:rPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:i' +
    'lvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lv' +
    'lJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl><w:lvl' +
    ' w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/><' +
    'w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl><' +
    'w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3' +
    '."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr></w:' +
    'lvl><w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:va' +
    'l="%4."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2880" w:hanging="360"/></w:pPr' +
    '></w:lvl><w:lvl w:ilvl="4"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText' +
    ' w:val="%5."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="3600" w:hanging="360"/></' +
    'w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num' +
    '><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<w:settings xmlns:w="' +
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:va' +
    'l="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas' +
    '.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<a:theme xmlns:a="http:/' +
    '/schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:c' +
    'lrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><' +
    'a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="0E2841' +
    '"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2><a:accent1><a:srgbClr val="156082' +
    '"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2><a:accent3><a:srgbClr' +
    ' val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4><a:accent' +
    '5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accen' +
    't6><a:hlink><a:srgbClr val="467886"/></a:hlink><a:folHlink><a:srgbClr val="96607D"/>' +
    '</a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typefac' +
    'e="Aptos Display"/><a:ea typeface="Malgun Gothic"/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="Malgun Gothic"/><a:cs typefa' +
    'ce=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:so' +
    'lidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr' +
    '"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleL' +
    'st><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill' +
    '></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnSt' +
    'yleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle' +
    '><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effe' +
    'ctStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a' +
    ':solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="ph' +
    'Clr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<cp:coreProperties xmlns' +
    ':cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:' +
    'dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmln' +
    's:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchem' +
    'a-instance"><dcterms:created xsi:type="dcterms:W3CDTF">2000-01-01T00:00:00Z</dcterms' +
    ':created><dcterms:modified xsi:type="dcterms:W3CDTF">2000-01-01T00:00:00Z</dcterms:m' +
    'odified><cp:revision>0</cp:revision></cp:coreProperties>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<Properties xmlns="http:' +
    '//schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http' +
    '://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Template>Normal.d' +
    'otm</Template></Properties>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10'<w:document xmlns:w="' +
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schema' +
    's.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.ope' +
    'nxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxm' +
    'lformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawi' +
    'ngml/2006/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/ma' +
    'th"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w' +
    ':right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="' +
    '0"/></w:sectPr></w:body></w:document>');

function BlankWord(NowUtc: TDateTime): TBytes;
var
  Entries: array[0..High(Names)] of TNamedBytes;
  I: Integer;
begin
  for I := 0 to High(Names) do
    Entries[I] := NamedBytes(Names[I], StringReplace(Texts[I], '2000-01-01T00:00:00Z',
      FormatDateTime('yyyy"-"mm"-"dd"T"hh":"nn":"ss"Z"', NowUtc), [rfReplaceAll]));
  Result := BuildZip(Entries, NowUtc);
end;

function BlankPart(const Name: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Names) do
    if Names[I] = Name then
      Result := Texts[I];
end;

end.
