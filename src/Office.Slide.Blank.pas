{ The empty presentation that new files begin with. From blank.ts of packages/pptx-engine. Here the
  master says that its background is white, as Keynote shows a slide in black without it. }
unit Office.Slide.Blank;

{$mode objfpc}{$H+}

interface

uses
  SysUtils;

{ One empty slide, 16:9 }
function BlankSlides(NowUtc: TDateTime): TBytes;

implementation

uses
  Office.ZipArchive;

const
  Names: array[0..10] of string = (
    '[Content_Types].xml',
    '_rels/.rels',
    'ppt/presentation.xml',
    'ppt/_rels/presentation.xml.rels',
    'ppt/slides/slide1.xml',
    'ppt/slides/_rels/slide1.xml.rels',
    'ppt/slideLayouts/slideLayout1.xml',
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    'ppt/slideMasters/slideMaster1.xml',
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    'ppt/theme/theme1.xml');
  Texts: array[0..10] of string = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default E' +
    'xtension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"' +
    '/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/pre' +
    'sentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentation' +
    'ml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" Con' +
    'tentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml' +
    '"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vn' +
    'd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/' +
    'ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.pres' +
    'entationml.slide+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="applica' +
    'tion/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><R' +
    'elationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/rela' +
    'tionships/officeDocument" Target="ppt/presentation.xml"/></Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:' +
    'r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http:' +
    '//schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterI' +
    'd id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="' +
    'rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9' +
    '144000"/></p:presentation>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><R' +
    'elationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/rela' +
    'tionships/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2"' +
    ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Targ' +
    'et="slides/slide1.xml"/></Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http:/' +
    '/schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas' +
    '.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr ' +
    'id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" ' +
    'y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></' +
    'p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><R' +
    'elationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/rela' +
    'tionships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' +
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://s' +
    'chemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld name="Blank">' +
    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:' +
    'chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterCl' +
    'rMapping/></p:clrMapOvr></p:sldLayout>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><R' +
    'elationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/rela' +
    'tionships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' +
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://s' +
    'chemas.openxmlformats.org/presentationml/2006/main"><p:cSld>' +
    '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>' +
    '<p:spTree><p:nvGrpSpPr><p:' +
    'cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off ' +
    'x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:x' +
    'frm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ' +
    'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accen' +
    't5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayou' +
    'tId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:body' +
    'Style/><p:otherStyle/></p:txStyles></p:sldMaster>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><R' +
    'elationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/rela' +
    'tionships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rI' +
    'd2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" T' +
    'arget="../theme/theme1.xml"/></Relationships>',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"' +
    '><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr' +
    '="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:s' +
    'rgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srg' +
    'bClr val="C43E1C"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:acce' +
    'nt3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accen' +
    't4><a:accent5><a:srgbClr val="4472C4"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/' +
    '></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="9' +
    '54F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin t' +
    'ypeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" t' +
    'ypeface="ＭＳ ゴシック"/><a:font script="Hang" typeface="맑은 고딕"/><a:font script="H' +
    'ans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/></a:majorFont><a:mino' +
    'rFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font scrip' +
    't="Jpan" typeface="ＭＳ Ｐゴシック"/><a:font script="Hang" typeface="맑은 고딕"/><a:fo' +
    'nt script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/></a:minor' +
    'Font></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeC' +
    'lr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:' +
    'solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln' +
    ' w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700">' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFi' +
    'll><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:' +
    'effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle' +
    '><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:' +
    'solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr' +
    '"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleL' +
    'st></a:fmtScheme></a:themeElements></a:theme>');

function BlankSlides(NowUtc: TDateTime): TBytes;
var
  Entries: array[0..High(Names)] of TNamedBytes;
  I: Integer;
begin
  for I := 0 to High(Names) do
    Entries[I] := NamedBytes(Names[I], Texts[I]);
  Result := BuildZip(Entries, NowUtc);
end;

end.
