Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$pptxPath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\충청권_도심항공모빌리티_UAM_발표자료.pptx"
if (Test-Path $pptxPath) { Remove-Item $pptxPath -Force }

$tempDir = Join-Path $env:TEMP ("pptx_build_" + [Guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slides") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slides\_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slideLayouts") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slideLayouts\_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slideMasters") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\slideMasters\_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\theme") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "ppt\media") -Force | Out-Null

# Copy images into ppt\media
$imgConcept = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\chungcheong_uam_vertiport_concept.jpg"
$imgHub = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\sejong_vertiport.jpg"
$imgDaejeon = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\daejeon_vertiport.jpg"
$imgCheongju = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\cheongju_vertiport.jpg"
$imgGongju = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\gongju_vertiport.jpg"

Copy-Item $imgConcept (Join-Path $tempDir "ppt\media\image1.jpg") -Force
Copy-Item $imgHub (Join-Path $tempDir "ppt\media\image2.jpg") -Force
Copy-Item $imgDaejeon (Join-Path $tempDir "ppt\media\image3.jpg") -Force
Copy-Item $imgCheongju (Join-Path $tempDir "ppt\media\image4.jpg") -Force
Copy-Item $imgGongju (Join-Path $tempDir "ppt\media\image5.jpg") -Force

$utf8NoBom = New-Object System.Text.UTF8Encoding $false

# 1. [Content_Types].xml
$contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide5.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide6.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "[Content_Types].xml"), $contentTypes, $utf8NoBom)

# 2. _rels/.rels
$rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "_rels\.rels"), $rootRels, $utf8NoBom)

# 3. ppt/_rels/presentation.xml.rels
$presRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide4.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide5.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide6.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\_rels\presentation.xml.rels"), $presRels, $utf8NoBom)

# 4. ppt/presentation.xml
$presXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
    <p:sldId id="259" r:id="rId5"/>
    <p:sldId id="260" r:id="rId6"/>
    <p:sldId id="261" r:id="rId7"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\presentation.xml"), $presXml, $utf8NoBom)

# 5. ppt/theme/theme1.xml
$themeXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="UAM Tech Blue">
  <a:themeElements>
    <a:clrScheme name="CyberBlue">
      <a:dk1><a:srgbClr val="0B132B"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1C2541"/></a:dk2>
      <a:lt2><a:srgbClr val="F0F4F8"/></a:lt2>
      <a:accent1><a:srgbClr val="00E5FF"/></a:accent1>
      <a:accent2><a:srgbClr val="38BDF8"/></a:accent2>
      <a:accent3><a:srgbClr val="34D399"/></a:accent3>
      <a:accent4><a:srgbClr val="FBBF24"/></a:accent4>
      <a:accent5><a:srgbClr val="818CF8"/></a:accent5>
      <a:accent6><a:srgbClr val="F43F5E"/></a:accent6>
      <a:hlink><a:srgbClr val="00E5FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="38BDF8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Modern">
      <a:majorFont><a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/><a:cs typeface="맑은 고딕"/></a:majorFont>
      <a:minorFont><a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/><a:cs typeface="맑은 고딕"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\theme\theme1.xml"), $themeXml, $utf8NoBom)

# 6. slideMaster1 & slideLayout1 (valid OOXML with explicit bgPr & txStyles)
$smRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slideMasters\_rels\slideMaster1.xml.rels"), $smRels, $utf8NoBom)

$smXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="070E1B"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle>
      <a:lvl1pPr algn="l"><a:defRPr sz="3200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr>
    </p:titleStyle>
    <p:bodyStyle>
      <a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr>
    </p:bodyStyle>
    <p:otherStyle>
      <a:lvl1pPr algn="l"><a:defRPr sz="1400"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:defRPr></a:lvl1pPr>
    </p:otherStyle>
  </p:txStyles>
</p:sldMaster>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slideMasters\slideMaster1.xml"), $smXml, $utf8NoBom)

$slRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slideLayouts\_rels\slideLayout1.xml.rels"), $slRels, $utf8NoBom)

$slXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMap/></p:clrMapOvr>
</p:sldLayout>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slideLayouts\slideLayout1.xml"), $slXml, $utf8NoBom)

# Helper function for dark background in every slide (ensures consistent dark theme across viewers)
$slideBgXml = @"
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="070E1B"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
"@

# ----------------- SLIDE 1: Cover -----------------
$s1Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.jpg"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide1.xml.rels"), $s1Rels, $utf8NoBom)

$s1Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:pic>
        <p:nvPicPr><p:cNvPr id="2" name="CoverImg"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="DarkOverlay"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="1143000"/><a:ext cx="10668000" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 2000"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="050F1E"><a:alpha val="82000"/></a:srgbClr></a:solidFill>
          <a:ln w="25400"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="457200" tIns="457200" rIns="457200" bIns="457200" anchor="ctr"/>
          <a:lstStyle/>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>충청권 메가시티 초광역 교통 혁신 계획</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr>
            <a:r><a:rPr lang="ko-KR" sz="3800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>도심항공모빌리티(UAM) &amp; FSV</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r><a:rPr lang="ko-KR" sz="3200" b="1"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr><a:t>입체교통망 구축 사업계획</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="ctr"><a:spcBef><a:spcPts val="2400"/></a:spcBef></a:pPr>
            <a:r><a:rPr lang="ko-KR" sz="1600"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>대전광역시 · 세종특별자치시 · 청주시 · 공주시 도심 연결 및 세종 허브 중심 환승망</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide1.xml"), $s1Xml, $utf8NoBom)

# ----------------- SLIDE 2: Background & Vision -----------------
$s2Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide2.xml.rels"), $s2Rels, $utf8NoBom)

$s2Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Header"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="457200"/><a:ext cx="10668000" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>01. 사업 배경 및 당위성</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>충청권 30분 광역생활권 및 3D 입체모빌리티 혁신</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Card1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="1600200"/><a:ext cx="5181600" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="F87171"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2000" b="1"><a:solidFill><a:srgbClr val="F87171"/></a:solidFill></a:rPr><a:t>현행 지상 광역교통의 한계</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1400"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 출퇴근 간선도로 상습 병목 현상</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>  - 대전-세종, 세종-오송 간 주요 도로 포화 (편도 50~60분 소요)</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 기능 분담에 따른 광역 이동수요 폭증</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>  - 행정수도(세종), 과학R&amp;D(대전), 바이오(청주), 관광(공주) 교류 증가</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 탄소 배출 및 사회적 비용 증가</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>  - 내연기관 승용차 중심 교통으로 환경오염 및 물류비용 부담</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Card2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="6248400" y="1600200"/><a:ext cx="5181600" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2000" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>UAM &amp; FSV 입체 모빌리티 해법</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1400"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 3차원 공중 고속 회랑 (eVTOL)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 금강 및 갑천 수계 상공 활용, 소음/민원 최소화 &amp; 80% 시간 단축</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 세종시 중심 환승 메가허브 (Central Hub)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 4대 도시 전 방향 연결 및 통합 교통 관제(UATM) 집중화</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 완전 무인 도심 지상교통 (FSV 연계)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 버티포트 하차 즉시 자율주행 셔틀로 Door-to-Door 환승</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide2.xml"), $s2Xml, $utf8NoBom)

# ----------------- SLIDE 3: 4 Hub Vertiports & Locations -----------------
$s3Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.jpg"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide3.xml.rels"), $s3Rels, $utf8NoBom)

$s3Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Header"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="457200"/><a:ext cx="10668000" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>02. 거점 버티포트(Vertiport) 체계</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>세종 중심 메가허브 &amp; 4대 도심 전략적 입지</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:pic>
        <p:nvPicPr><p:cNvPr id="3" name="SejongHubImg"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="762000" y="1600200"/><a:ext cx="4876800" cy="4572000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom></p:spPr>
      </p:pic>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="HubList"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="5867400" y="1600200"/><a:ext cx="5562600" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>[중앙 허브] 세종 중심 메가 버티포트</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>• 정부세종청사 중앙공원 &amp; 나성동 어반아트리움 | 통합관제·환승허브</a:t></a:r></a:p>
          
          <a:p><a:pPr><a:spcBef><a:spcPts val="1100"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr><a:t>[과학·교통] 대전역 &amp; 대덕특구 버티포트</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>• 대전역 복합환승센터 옥상 | KTX, 도시철도 1·2호선, R&amp;D 연계</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1100"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>[항공·철도] 청주공항 &amp; 오송 KTX 버티포트</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>• 청주국제공항 및 KTX 오송 분기역 | 여객·항공화물 듀얼 게이트</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1100"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FBBF24"/></a:solidFill></a:rPr><a:t>[문화·생태] 공주 금강 수변 헤리티지 버티포트</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>• 신관동 금강변 복합터미널 둔치 | 백제역사지구 관광 FSV 연계</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide3.xml"), $s3Xml, $utf8NoBom)

# ----------------- SLIDE 4: eVTOL Air Corridor & Travel Time -----------------
$s4Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide4.xml.rels"), $s4Rels, $utf8NoBom)

$s4Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Header"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="457200"/><a:ext cx="10668000" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>03. 공중 회랑 및 이동시간 단축 효과</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>기존 지상 대비 80% 이상 획기적 시간 절감</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Stat1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="1676400"/><a:ext cx="2438400" cy="4419600"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="200000" tIns="300000" rIns="200000" bIns="200000" anchor="ctr"/>
          <a:lstStyle/>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>대전 ↔ 세종</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="3600" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>8분</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>지상 55분 대비</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>84% 단축</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1200"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill></a:rPr><a:t>거리: 21km</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Stat2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="3429000" y="1676400"/><a:ext cx="2438400" cy="4419600"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="200000" tIns="300000" rIns="200000" bIns="200000" anchor="ctr"/>
          <a:lstStyle/>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>세종 ↔ 청주공항</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="3600" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>10분</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>지상 50분 대비</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>80% 단축</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1200"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill></a:rPr><a:t>거리: 24km</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Stat3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="6096000" y="1676400"/><a:ext cx="2438400" cy="4419600"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="FBBF24"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="200000" tIns="300000" rIns="200000" bIns="200000" anchor="ctr"/>
          <a:lstStyle/>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>세종 ↔ 공주</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="3600" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>7분</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>지상 45분 대비</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>83% 단축</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1200"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill></a:rPr><a:t>거리: 18km</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="6" name="Stat4"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="8763000" y="1676400"/><a:ext cx="2667000" cy="4419600"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="818CF8"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="200000" tIns="300000" rIns="200000" bIns="200000" anchor="ctr"/>
          <a:lstStyle/>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>대전 ↔ 청주 (환승)</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="3600" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>22분</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>지상 80분 대비</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>72% 단축</a:t></a:r></a:p>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1200"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill></a:rPr><a:t>세종 4분 무인환승</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide4.xml"), $s4Xml, $utf8NoBom)

# ----------------- SLIDE 5: FSV Autonomous Transit Integration -----------------
$s5Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide5.xml.rels"), $s5Rels, $utf8NoBom)

$s5Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Header"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="457200"/><a:ext cx="10668000" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>04. FSV 무인 지상교통 &amp; MaaS 환승</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>버티포트와 도심 목적지를 잇는 Door-to-Door 무인 셔틀</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Step1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="1752600"/><a:ext cx="3352800" cy="4267200"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>STEP 1. 상공 이동</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>eVTOL 옥상 수직 착륙</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="800"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 버티포트 다층 FATO 패드 안전 접지</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 전용 승객 고속 수직 리프트 연계</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 배터리 자동 급속 스왑 충전 개시</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Step2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="4419600" y="1752600"/><a:ext cx="3352800" cy="4267200"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr><a:t>STEP 2. 스마트 환승</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>무인 보안 &amp; 안면인식 체크</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="800"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 워크스루(Walk-Through) 자동 보안</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 대기시간 제로(Zero-Wait) 탑승 수속</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 스마트 환승 라운지 및 콩코스 이동</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Step3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="8077200" y="1752600"/><a:ext cx="3352800" cy="4267200"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="FBBF24"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1800" b="1"><a:solidFill><a:srgbClr val="FBBF24"/></a:solidFill></a:rPr><a:t>STEP 3. 라스트마일 연계</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1600" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>FSV 무인 자율주행 팟 탑승</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="800"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 1층 전용 승하차 베이에 상시 대기</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 정부청사 각 동, 대덕특구 연구소 직통</a:t></a:r></a:p>
          <a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1300"><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></a:rPr><a:t>• 최종 목적지 정문 앞까지 Door-to-Door</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide5.xml"), $s5Xml, $utf8NoBom)

# ----------------- SLIDE 6: Roadmap & Expected Benefits -----------------
$s6Rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\_rels\slide6.xml.rels"), $s6Rels, $utf8NoBom)

$s6Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
$slideBgXml
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Header"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="457200"/><a:ext cx="10668000" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>05. 로드맵 및 기대 효과</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2800" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>충청권 미래 신산업 육성 및 글로벌 선도 모델 구축</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Roadmap"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="762000" y="1600200"/><a:ext cx="5181600" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2000" b="1"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr><a:t>단계별 추진 로드맵</a:t></a:r></a:p>
          
          <a:p><a:pPr><a:spcBef><a:spcPts val="1400"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>• 1단계 실증기 (2026 ~ 2027)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 금강·갑천 수계 공역 실증 회랑 구축 및 버티포트 착공</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="34D399"/></a:solidFill></a:rPr><a:t>• 2단계 거점 상용화 (2028 ~ 2029)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 세종 메가허브 준공, 대전-세종-오송 노선 개통 및 FSV 연계</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FBBF24"/></a:solidFill></a:rPr><a:t>• 3단계 전면 상용화 (2030 ~)</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 공주 문화관광 축 연결, 24시간 자율비행 및 충청 MaaS 완성</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>

      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Benefits"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="6248400" y="1600200"/><a:ext cx="5181600" cy="4572000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 1500"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0D1B2E"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="254000" tIns="254000" rIns="254000" bIns="254000"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ko-KR" sz="2000" b="1"><a:solidFill><a:srgbClr val="00E5FF"/></a:solidFill></a:rPr><a:t>파급 및 기대 효과</a:t></a:r></a:p>
          
          <a:p><a:pPr><a:spcBef><a:spcPts val="1400"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 초광역 15분 메가이코노미 실현</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 4대 도시 간 이동 시간 70~84% 단축으로 경제적 일체화 달성</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 생산유발 5.8조 원 &amp; 2.4만 명 고용 창출</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - UAM 기체, 배터리, 통신, 버티포트 등 첨단 미래 신산업 육성</a:t></a:r></a:p>

          <a:p><a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:rPr lang="ko-KR" sz="1500" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>• 탄소중립 및 친환경 그린 모빌리티</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="ko-KR" sz="1250"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>  - 100% 전기 동력 수직이착륙 및 무인 셔틀로 연 3.2만 톤 탄소 감축</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "ppt\slides\slide6.xml"), $s6Xml, $utf8NoBom)

# Pack everything into PPTX using forward slashes (OPC standard)
$fs = New-Object System.IO.FileStream($pptxPath, [System.IO.FileMode]::Create)
$archive = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
$files = Get-ChildItem -Path $tempDir -Recurse -File
foreach ($f in $files) {
    $relPath = $f.FullName.Substring($tempDir.Length + 1).Replace('\', '/')
    $entry = $archive.CreateEntry($relPath, [System.IO.Compression.CompressionLevel]::Optimal)
    $entryStream = $entry.Open()
    $fileBytes = [System.IO.File]::ReadAllBytes($f.FullName)
    $entryStream.Write($fileBytes, 0, $fileBytes.Length)
    $entryStream.Close()
}
$archive.Dispose()
$fs.Close()
Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "PPTX presentation rebuilt cleanly at $pptxPath"
