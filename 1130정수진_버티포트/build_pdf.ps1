$workDir = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트"
$htmlPath = Join-Path $workDir "_proposal_print_tmp.html"
$pdfPath = Join-Path $workDir "충청권_도심항공모빌리티_UAM_기획서.pdf"

$html = @"
<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8">
  <title>충청권 초광역 도심항공모빌리티(UAM) & FSV 입체교통망 구축 사업계획서</title>
  <style>
    @page {
      size: A4;
      margin: 16mm 15mm 18mm 15mm;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Malgun Gothic', '맑은 고딕', sans-serif;
      color: #1e293b;
      line-height: 1.65;
      font-size: 10.5pt;
      background: #fff;
    }
    .cover-page {
      page-break-after: always;
      border: 2px solid #0284c7;
      border-radius: 12px;
      padding: 28px;
      background: linear-gradient(180deg, #070e1b 0%, #0f172a 100%);
      color: #f8fafc;
      min-height: 255mm;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }
    .cover-badge {
      display: inline-block;
      background: rgba(0, 229, 255, 0.15);
      border: 1px solid #00e5ff;
      color: #00e5ff;
      font-weight: bold;
      font-size: 9.5pt;
      padding: 5px 14px;
      border-radius: 20px;
      margin-bottom: 18px;
    }
    .cover-title {
      font-size: 24pt;
      font-weight: 800;
      line-height: 1.3;
      color: #ffffff;
      margin-bottom: 12px;
    }
    .cover-sub {
      font-size: 13pt;
      color: #38bdf8;
      font-weight: 600;
      margin-bottom: 24px;
    }
    .cover-img {
      width: 100%;
      border-radius: 10px;
      border: 1px solid rgba(56, 189, 248, 0.4);
      margin: 12px 0 24px 0;
    }
    .cover-meta {
      background: rgba(255, 255, 255, 0.06);
      border-left: 4px solid #00e5ff;
      padding: 14px 18px;
      border-radius: 6px;
      font-size: 10pt;
      color: #cbd5e1;
    }
    .cover-meta p { margin-bottom: 5px; }
    .cover-footer {
      text-align: right;
      font-size: 9.5pt;
      color: #94a3b8;
      border-top: 1px solid rgba(255,255,255,0.15);
      padding-top: 12px;
    }
    h2 {
      font-size: 13.5pt;
      color: #0b3c5d;
      border-left: 5px solid #0284c7;
      padding-left: 10px;
      margin: 14px 0 8px 0;
      page-break-after: avoid;
    }
    h3 {
      font-size: 11pt;
      color: #0369a1;
      margin: 10px 0 5px 0;
      page-break-after: avoid;
    }
    p { margin-bottom: 6px; }
    ul { margin: 4px 0 10px 20px; }
    li { margin-bottom: 3px; }
    .summary-box {
      background: #f0f9ff;
      border: 1px solid #bae6fd;
      border-radius: 8px;
      padding: 12px 16px;
      margin: 8px 0 12px 0;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      margin: 8px 0 12px 0;
      font-size: 9pt;
      page-break-inside: avoid;
    }
    th {
      background: #0b3c5d;
      color: #ffffff;
      padding: 7px 9px;
      text-align: left;
      font-weight: bold;
      white-space: nowrap;
    }
    td {
      border: 1px solid #cbd5e1;
      padding: 6px 9px;
      vertical-align: top;
    }
    tr:nth-child(even) td { background: #f8fafc; }
    .hub-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 14px;
      margin-top: 12px;
    }
    .hub-card {
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      overflow: hidden;
      background: #fff;
      page-break-inside: avoid;
    }
    .hub-card img {
      width: 100%;
      height: 135px;
      object-fit: cover;
      display: block;
    }
    .hub-card-body {
      padding: 10px 12px;
    }
    .hub-card-title {
      font-weight: bold;
      font-size: 10.5pt;
      color: #0b3c5d;
      margin-bottom: 4px;
    }
    .hub-card-desc {
      font-size: 9pt;
      color: #475569;
    }
    .page-break { page-break-before: always; }
    .flow-row {
      display: flex;
      gap: 10px;
      margin: 12px 0;
      page-break-inside: avoid;
    }
    .flow-step {
      flex: 1;
      background: #f8fafc;
      border: 1px solid #94a3b8;
      border-top: 4px solid #0284c7;
      border-radius: 6px;
      padding: 10px 12px;
    }
    .flow-step strong { color: #0369a1; display: block; margin-bottom: 4px; font-size: 10pt; }
    .flow-step span { font-size: 9pt; color: #334155; }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 12px;
      margin: 12px 0;
      page-break-inside: avoid;
    }
    .kpi-box {
      background: #0f172a;
      color: #fff;
      border-radius: 8px;
      padding: 14px;
      text-align: center;
    }
    .kpi-val { font-size: 16pt; font-weight: 800; color: #00e5ff; margin: 4px 0; }
    .kpi-lbl { font-size: 9pt; color: #cbd5e1; }
  </style>
</head>
<body>

  <!-- COVER PAGE -->
  <div class="cover-page">
    <div>
      <span class="cover-badge">충청권 메가시티 초광역 교통 혁신 프로젝트</span>
      <div class="cover-title">충청권 초광역 도심항공모빌리티(UAM) &amp; FSV 입체교통망 구축 사업계획서</div>
      <div class="cover-sub">대전광역시 · 세종특별자치시 · 청주시 · 공주시 거점 버티포트 및 세종 허브 중심 환승망</div>
      <img class="cover-img" src="file:///$($workDir.Replace('\','/'))/chungcheong_uam_vertiport_concept.jpg" alt="충청권 UAM 전체 조감도">
      <div class="cover-meta">
        <p><strong>• 사업 목표:</strong> 충청권 4대 핵심 도시를 3차원 공중 회랑으로 직결하여 15~20분 메가이코노미 생활권 구현</p>
        <p><strong>• 공간 구조:</strong> 세종 중심 메가허브(Central Hub) ↔ 대전(과학R&amp;D) · 청주(항공·철도) · 공주(문화·생태)</p>
        <p><strong>• 모빌리티:</strong> 순수 전기 수직이착륙기(eVTOL) + 완전 무인 도심 자율주행 셔틀(FSV) 연계</p>
        <p><strong>• 추진 일정:</strong> 2026년 ~ 2030년 (1단계 실증 ➔ 2단계 거점 상용화 ➔ 3단계 전면 상용화)</p>
      </div>
    </div>
    <div class="cover-footer">
      작성일: 2026년 11월 30일 | 충청권 메가시티 UAM·FSV 통합모빌리티 기획안
    </div>
  </div>

  <!-- PAGE 2: BACKGROUND & HUBS -->
  <h2>1. 추진 배경 및 필요성</h2>
  <div class="summary-box">
    <strong>핵심 요약 (Executive Summary):</strong> 대전·세종·청주·공주 4대 도시는 행정·연구·산업·문화 기능을 분담하고 있으나, 지상 간선도로의 상습 정체로 통합 시너지가 저하되고 있습니다. 금강 및 갑천 수계 상공을 활용한 <strong>eVTOL 공중 회랑</strong>과 <strong>FSV 무인 지상교통</strong>의 결합으로 이동 시간을 최대 84% 단축합니다.
  </div>
  <ul>
    <li><strong>지상 광역교통 한계 극복:</strong> 국도 1호선, 대전-세종 연결로 등 출퇴근 편도 50~60분 소요 구간을 10분 이내로 단축</li>
    <li><strong>K-UAM 국가 로드맵 선도:</strong> 수도권 집중을 완화하고 국가균형발전을 견인하는 국내 최초 광역 연계형 UAM 실증·상용화 모델</li>
    <li><strong>수계 공역 활용 안전성:</strong> 금강·갑천 하천 상공을 주 비행 회랑으로 설정하여 도심 소음 민원 및 안전 리스크 최소화</li>
  </ul>

  <h2>2. 4대 도심 거점 버티포트(Vertiport) 구축 계획</h2>
  <p>행정수도 세종을 중심 메가허브(Central Hub)로 두고, 각 도시의 KTX·공항·연구단지·관광 거점에 맞춤형 버티포트 터미널을 설치합니다.</p>

  <div class="hub-grid">
    <div class="hub-card">
      <img src="file:///$($workDir.Replace('\','/'))/sejong_vertiport.jpg" alt="세종 메가허브">
      <div class="hub-card-body">
        <div class="hub-card-title">🔵 세종 중심 메가 버티포트 허브 (Central Hub)</div>
        <div class="hub-card-desc"><strong>입지:</strong> 정부세종청사 중앙공원 &amp; 나성동 어반아트리움<br><strong>역할:</strong> 충청권 UAM 통합관제(UATM), 다층 옥상 FATO 4면+, 정부청사·국회세종의사당 무인 FSV 직결 환승</div>
      </div>
    </div>
    <div class="hub-card">
      <img src="file:///$($workDir.Replace('\','/'))/daejeon_vertiport.jpg" alt="대전 버티포트">
      <div class="hub-card-body">
        <div class="hub-card-title">🚆 대전역 &amp; 대덕특구 버티포트 허브</div>
        <div class="hub-card-desc"><strong>입지:</strong> 대전역 복합환승센터 옥상 (보조: 대덕 DCC)<br><strong>역할:</strong> KTX/SRT, 도시철도 1·2호선 트램 즉시 연계, 대덕연구개발특구 비즈니스·공무 수요 직통 처리</div>
      </div>
    </div>
    <div class="hub-card">
      <img src="file:///$($workDir.Replace('\','/'))/cheongju_vertiport.jpg" alt="청주 버티포트">
      <div class="hub-card-body">
        <div class="hub-card-title">✈️ 청주공항 &amp; 오송 KTX 버티포트 터미널</div>
        <div class="hub-card-desc"><strong>입지:</strong> 청주국제공항 여객터미널 &amp; KTX 오송역 축<br><strong>역할:</strong> 국제선 여객 에어택시 직결, 오송 바이오밸리·오창 2차전지 산단 긴급 화물·인력 수송</div>
      </div>
    </div>
    <div class="hub-card">
      <img src="file:///$($workDir.Replace('\','/'))/gongju_vertiport.jpg" alt="공주 버티포트">
      <div class="hub-card-body">
        <div class="hub-card-title">🏛️ 공주 금강 수변 헤리티지 버티포트 허브</div>
        <div class="hub-card-desc"><strong>입지:</strong> 신관동 금강변 복합터미널 및 금강 둔치<br><strong>역할:</strong> 백제역사유적(공산성·무령왕릉) 친환경 랜드마크, 착륙 즉시 자율주행 무인 관광 FSV 셔틀 투어 연계</div>
      </div>
    </div>
  </div>

  <!-- PAGE 3: CORRIDOR, FSV, ROADMAP -->
  <div class="page-break"></div>

  <h2>3. eVTOL 공중 회랑 및 이동시간 단축 효과</h2>
  <table>
    <thead>
      <tr>
        <th>운항 노선 (허브 ⇄ 거점)</th>
        <th>비행 거리</th>
        <th>기존 지상교통 (승용차/BRT)</th>
        <th>eVTOL 운항 시간</th>
        <th>시간 단축률</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td><strong>대전 버티포트 ↔ 세종 메가허브</strong></td>
        <td>약 21 km</td>
        <td>50 ~ 60분</td>
        <td><strong>약 8분</strong></td>
        <td><strong>84% 단축</strong></td>
      </tr>
      <tr>
        <td><strong>세종 메가허브 ↔ 청주공항·오송</strong></td>
        <td>약 24 km</td>
        <td>45 ~ 55분</td>
        <td><strong>약 10분</strong></td>
        <td><strong>80% 단축</strong></td>
      </tr>
      <tr>
        <td><strong>세종 메가허브 ↔ 공주 버티포트</strong></td>
        <td>약 18 km</td>
        <td>40 ~ 50분</td>
        <td><strong>약 7분</strong></td>
        <td><strong>83% 단축</strong></td>
      </tr>
      <tr>
        <td><strong>대전 ↔ 청주 (세종 허브 환승 경유)</strong></td>
        <td>약 45 km</td>
        <td>70 ~ 80분</td>
        <td><strong>약 22분</strong> (환승 4분 포함)</td>
        <td><strong>72% 단축</strong></td>
      </tr>
    </tbody>
  </table>

  <h2>4. FSV(무인 지상교통) 입체 연계 (Door-to-Door MaaS)</h2>
  <div class="flow-row">
    <div class="flow-step">
      <strong>STEP 1. 옥상 이착륙장 (FATO)</strong>
      <span>eVTOL 수직 착륙 및 자동 배터리 급속 충전 개시. 전용 고속 리프트로 하층 이동</span>
    </div>
    <div class="flow-step">
      <strong>STEP 2. 중간층 스마트 콩코스</strong>
      <span>안면인식 워크스루 보안검색 및 통합 MaaS 자동 체크아웃 (환승 대기시간 최소화)</span>
    </div>
    <div class="flow-step">
      <strong>STEP 3. 지상/지하 FSV 셔틀</strong>
      <span>상시 대기 중인 6~10인승 무인 자율주행 팟 탑승 후 연구소·청사 정문 앞 직통 도착</span>
    </div>
  </div>

  <h2>5. 단계별 추진 로드맵 (2026 ~ 2030)</h2>
  <table>
    <thead>
      <tr>
        <th style="width: 22%;">추진 단계</th>
        <th style="width: 18%;">기간</th>
        <th>핵심 추진 과제</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td><strong>1단계: 실증 및 인프라</strong></td>
        <td>2026 ~ 2027</td>
        <td>금강·갑천 수계 공역 실증 회랑 설정, 세종-대전 테스트베드 안전 비행, 거점 버티포트 설계·착공</td>
      </tr>
      <tr>
        <td><strong>2단계: 거점 상용화</strong></td>
        <td>2028 ~ 2029</td>
        <td>세종 메가허브 준공, 대전-세종 및 세종-오송 비즈니스·공무 노선 개통, FSV 무인 셔틀 시범 연계</td>
      </tr>
      <tr>
        <td><strong>3단계: 전면 상용화</strong></td>
        <td>2030 ~</td>
        <td>공주 문화관광 축 완전 개통, 24시간 자율비행 및 충청권 전역 Door-to-Door MaaS 전면 상용화</td>
      </tr>
    </tbody>
  </table>

  <h2>6. 기대 효과</h2>
  <div class="kpi-grid">
    <div class="kpi-box">
      <div class="kpi-lbl">충청권 광역 통합 생활권</div>
      <div class="kpi-val">15~20분대</div>
      <div class="kpi-lbl">행정·과학·산업·관광 1일권 실현</div>
    </div>
    <div class="kpi-box">
      <div class="kpi-lbl">지역 경제 파급효과</div>
      <div class="kpi-val">5조 8천억 원</div>
      <div class="kpi-lbl">생산유발 및 2.4만 명 고용 창출</div>
    </div>
    <div class="kpi-box">
      <div class="kpi-lbl">친환경 탄소중립 달성</div>
      <div class="kpi-val">연 3.2만 톤</div>
      <div class="kpi-lbl">100% 전동 모빌리티 온실가스 감축</div>
    </div>
  </div>

</body>
</html>
"@

[System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding $false))

$edgePath = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path $edgePath)) {
    $edgePath = "C:\Program Files\Google\Chrome\Application\chrome.exe"
}

$profileDir = Join-Path $env:TEMP ("edge_pdf_" + [Guid]::NewGuid().ToString())
$uri = "file:///" + $htmlPath.Replace('\', '/')
$proc = Start-Process -FilePath $edgePath -ArgumentList "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer", "--user-data-dir=`"$profileDir`"", "--print-to-pdf=`"$pdfPath`"", "`"$uri`"" -Wait -PassThru

Remove-Item $htmlPath -Force -ErrorAction SilentlyContinue
Remove-Item $profileDir -Recurse -Force -ErrorAction SilentlyContinue

if (Test-Path $pdfPath) {
    Get-Item $pdfPath | Select-Object Name, Length, LastWriteTime
} else {
    Write-Error "PDF creation failed! ExitCode: $($proc.ExitCode)"
}
