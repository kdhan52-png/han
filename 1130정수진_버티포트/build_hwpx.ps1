Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$hwpxPath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\충청권_도심항공모빌리티_UAM_기획서.hwpx"
if (Test-Path $hwpxPath) { Remove-Item $hwpxPath -Force }

$tempDir = Join-Path $env:TEMP ("hwpx_build_" + [Guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "META-INF") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "Contents") -Force | Out-Null

# 1. mimetype (no newline, raw ascii)
[System.IO.File]::WriteAllBytes((Join-Path $tempDir "mimetype"), [System.Text.Encoding]::ASCII.GetBytes("application/hwp+zip"))

# 2. version.xml
$versionXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hh:version xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" major="5" minor="0" micro="0" buildNumber="0" os="1" xmlVersion="1.0" application="Hancom Office"/>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "version.xml"), $versionXml, [System.Text.Encoding]::UTF8)

# 3. META-INF/manifest.xml
$manifestXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:media-type="application/hwp+zip" manifest:full-path="/"/>
  <manifest:file-entry manifest:media-type="application/xml" manifest:full-path="version.xml"/>
  <manifest:file-entry manifest:media-type="application/xml" manifest:full-path="Contents/content.hpf"/>
  <manifest:file-entry manifest:media-type="application/xml" manifest:full-path="Contents/header.xml"/>
  <manifest:file-entry manifest:media-type="application/xml" manifest:full-path="Contents/section0.xml"/>
  <manifest:file-entry manifest:media-type="application/xml" manifest:full-path="Contents/settings.xml"/>
</manifest:manifest>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "META-INF\manifest.xml"), $manifestXml, [System.Text.Encoding]::UTF8)

# 4. META-INF/container.xml
$containerXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">
  <ocf:rootfiles>
    <ocf:rootfile ocf:full-path="Contents/content.hpf" ocf:media-type="application/hwp+zip"/>
  </ocf:rootfiles>
</ocf:container>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "META-INF\container.xml"), $containerXml, [System.Text.Encoding]::UTF8)

# 5. Contents/content.hpf
$contentHpf = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<opf:package xmlns:opf="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="hwpx-doc">
  <opf:metadata>
    <opf:title>충청권 초광역 도심항공모빌리티(UAM) &amp; FSV 입체교통망 구축 사업계획서</opf:title>
    <opf:language>ko</opf:language>
  </opf:metadata>
  <opf:manifest>
    <opf:item id="header" href="header.xml" media-type="application/xml"/>
    <opf:item id="section0" href="section0.xml" media-type="application/xml"/>
    <opf:item id="settings" href="settings.xml" media-type="application/xml"/>
  </opf:manifest>
  <opf:spine>
    <opf:itemref idref="section0"/>
  </opf:spine>
</opf:package>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "Contents\content.hpf"), $contentHpf, [System.Text.Encoding]::UTF8)

# 6. Contents/settings.xml
$settingsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app">
  <ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/>
</ha:HWPApplicationSetting>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "Contents\settings.xml"), $settingsXml, [System.Text.Encoding]::UTF8)

# 7. Contents/header.xml (글꼴, 문자모양, 문단모양)
$headerXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph">
  <hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>
  <hh:fontfaces itemCnt="1">
    <hh:fontface lang="hangul" fontCnt="1">
      <hh:font id="0" face="맑은 고딕" type="ttf" isEmbedded="0"/>
    </hh:fontface>
  </hh:fontfaces>
  <hh:charProperties itemCnt="5">
    <hh:charPr id="0" height="1000" textColor="#000000" fontIdRef="0" ratio="100" spacing="0" relSz="100" offset="0" bold="0" italic="0" underlineType="none"/>
    <hh:charPr id="1" height="2000" textColor="#0B3C5D" fontIdRef="0" ratio="100" spacing="0" relSz="100" offset="0" bold="1" italic="0" underlineType="none"/>
    <hh:charPr id="2" height="1400" textColor="#1D2731" fontIdRef="0" ratio="100" spacing="0" relSz="100" offset="0" bold="1" italic="0" underlineType="none"/>
    <hh:charPr id="3" height="1100" textColor="#328CC1" fontIdRef="0" ratio="100" spacing="0" relSz="100" offset="0" bold="1" italic="0" underlineType="none"/>
    <hh:charPr id="4" height="950" textColor="#444444" fontIdRef="0" ratio="100" spacing="0" relSz="100" offset="0" bold="0" italic="0" underlineType="none"/>
  </hh:charProperties>
  <hh:paraProperties itemCnt="4">
    <hh:paraPr id="0" align="left" lineSpacing="160" lineSpacingType="percent"/>
    <hh:paraPr id="1" align="center" lineSpacing="130" lineSpacingType="percent"/>
    <hh:paraPr id="2" align="left" lineSpacing="140" lineSpacingType="percent"/>
    <hh:paraPr id="3" align="left" lineSpacing="180" lineSpacingType="percent"/>
  </hh:paraProperties>
  <hh:styles itemCnt="1">
    <hh:style id="0" type="para" name="바탕글" engName="Normal" paraPrIDRef="0" charPrIDRef="0"/>
  </hh:styles>
</hh:head>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "Contents\header.xml"), $headerXml, [System.Text.Encoding]::UTF8)

# 8. Contents/section0.xml (본문 내용)
$section0Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hp:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head">

  <!-- 문서 제목 -->
  <hp:p id="0" paraPrIDRef="1" styleIDRef="0">
    <hp:run charPrIDRef="1">
      <hp:t>충청권 초광역 도심항공모빌리티(UAM) &amp; FSV 입체교통망 구축 사업계획서</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="1" paraPrIDRef="1" styleIDRef="0">
    <hp:run charPrIDRef="4">
      <hp:t>대전광역시 · 세종특별자치시 · 청주시 · 공주시 도심 연결 및 세종 허브 중심 환승망</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="2" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>

  <!-- 1. 사업 개요 -->
  <hp:p id="10" paraPrIDRef="2" styleIDRef="0">
    <hp:run charPrIDRef="2"><hp:t>1. 사업 개요 및 배경</hp:t></hp:run>
  </hp:p>
  <hp:p id="11" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>가. 사업명: 충청권 메가시티 초광역 도심항공교통(UAM) &amp; 무인 지상교통(FSV) 입체교통망 구축 사업</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="12" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>나. 사업 목표: 행정수도 세종을 중심 허브로 대전(과학R&amp;D), 청주(국제항공·오송철도), 공주(문화관광)를 3차원 공중 회랑으로 직결하여 충청권 전역을 15~20분 단일 생활권으로 통합함.</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="13" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>다. 핵심 이동수단: 4~6인승 순수 전기 수직이착륙기(eVTOL) 및 완전 무인 도심 자율주행 셔틀(FSV - Flexible Shuttle Vehicle)의 복합 연계.</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="14" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>라. 추진 기간: 2026년 ~ 2030년 (단계별 실증 및 상용화 추진)</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="15" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>

  <!-- 2. 4대 거점 버티포트 구축 계획 -->
  <hp:p id="20" paraPrIDRef="2" styleIDRef="0">
    <hp:run charPrIDRef="2"><hp:t>2. 거점 버티포트(Vertiport) 구축 계획</hp:t></hp:run>
  </hp:p>
  <hp:p id="21" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="3"><hp:t>■ [세종 중심 메가 버티포트 허브 (Central Hub)]</hp:t></hp:run>
  </hp:p>
  <hp:p id="22" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 입지: 정부세종청사 중앙공원 &amp; 나성동 어반아트리움 상공 연계 거점</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="23" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 기능: 충청권 UAM 통합 관제센터(UATM Center), 다층 옥상 FATO 패드, 급속 충전 및 지하 FSV 환승 콩코스 구축.</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="24" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="3"><hp:t>■ [대전역 &amp; 대덕특구 버티포트 허브]</hp:t></hp:run>
  </hp:p>
  <hp:p id="25" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 입지: 대전역 서광장 복합환승센터 옥상 (보조: 대덕사이언스콤플렉스)</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="26" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 기능: 경부선 KTX/SRT, 대전 도시철도 1·2호선(트램) 즉시 연계, 대덕연구개발특구 비즈니스 및 공무 출장 직통 지원.</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="27" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="3"><hp:t>■ [청주공항 &amp; 오송 KTX 버티포트 터미널]</hp:t></hp:run>
  </hp:p>
  <hp:p id="28" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 입지: 청주국제공항 여객터미널 인근 및 KTX 오송역 복합환승축</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="29" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 기능: 국제선 입국객 세종·대전 에어택시 직결, 오송 바이오밸리 및 오창 2차전지 산단 고부가가치 긴급 화물·인력 수송.</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="30" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="3"><hp:t>■ [공주 금강 수변 헤리티지 버티포트 허브]</hp:t></hp:run>
  </hp:p>
  <hp:p id="31" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 입지: 신관동 금강변 복합터미널 및 금강 둔치 일원</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="32" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 기능: 백제역사유적(공산성, 무령왕릉)과 조화되는 친환경 목재·유리 랜드마크, 자율주행 무인 관광 FSV 셔틀 연계.</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="33" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>

  <!-- 3. eVTOL 비행 시간 및 효과 -->
  <hp:p id="40" paraPrIDRef="2" styleIDRef="0">
    <hp:run charPrIDRef="2"><hp:t>3. eVTOL 비행 회랑 및 이동시간 단축 효과</hp:t></hp:run>
  </hp:p>
  <hp:p id="41" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>① 대전 버티포트 ↔ 세종 메가허브: 비행거리 21km, 소요시간 약 8분 (기존 지상 55분 대비 84% 단축)</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="42" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>② 세종 메가허브 ↔ 청주공항·오송: 비행거리 24km, 소요시간 약 10분 (기존 지상 50분 대비 80% 단축)</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="43" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>③ 세종 메가허브 ↔ 공주 버티포트: 비행거리 18km, 소요시간 약 7분 (기존 지상 45분 대비 83% 단축)</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="44" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>④ 대전 ↔ 청주 (세종 환승 경유): 총 소요시간 약 22분 (환승 대기 4분 포함, 기존 지상 80분 대비 72% 단축)</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="45" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>

  <!-- 4. FSV 무인 지상교통 환승 -->
  <hp:p id="50" paraPrIDRef="2" styleIDRef="0">
    <hp:run charPrIDRef="2"><hp:t>4. FSV 무인 지상교통 연계 (Door-to-Door MaaS)</hp:t></hp:run>
  </hp:p>
  <hp:p id="51" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 구조: 버티포트 옥상(eVTOL 이착륙) ➔ 중간층(무인 안면인식 보안검색 및 라운지) ➔ 1층/지하(FSV 무인 셔틀 승하차 베이).</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="52" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>- 완전 자동 연계: 스마트폰 단일 예약으로 출발지 자율주행 셔틀 ➔ 버티포트 환승 ➔ 항공 이동 ➔ 목적지 자율주행 셔틀로 대기시간 없는 Seamless 환승 환경 실현.</hp:t>
    </hp:run>
  </hp:p>

  <hp:p id="53" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>

  <!-- 5. 기대 효과 -->
  <hp:p id="60" paraPrIDRef="2" styleIDRef="0">
    <hp:run charPrIDRef="2"><hp:t>5. 기대 효과</hp:t></hp:run>
  </hp:p>
  <hp:p id="61" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>가. 충청권 15분 단일 생활권 실현으로 행정수도 및 과학기술 R&amp;D 산업 시너지 극대화</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="62" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>나. 생산유발효과 5조 8천억 원 및 2만 4천 명 규모의 미래 신산업 일자리 창출</hp:t>
    </hp:run>
  </hp:p>
  <hp:p id="63" paraPrIDRef="3" styleIDRef="0">
    <hp:run charPrIDRef="0">
      <hp:t>다. 100% 전기 동력 eVTOL 및 무인 셔틀 도입으로 연간 3만 2천 톤 온실가스 감축</hp:t>
    </hp:run>
  </hp:p>

</hp:sec>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "Contents\section0.xml"), $section0Xml, [System.Text.Encoding]::UTF8)

# Create ZIP archive as .hwpx
[System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $hwpxPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "HWPX built successfully at $hwpxPath"
Test-Path $hwpxPath
