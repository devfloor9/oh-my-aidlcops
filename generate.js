// STC 2026 Recap — PPTX generator (v2: detailed edition)
const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3" x 7.5"
pres.author = "WWSO GTM Container Team";
pres.title = "STC 2026 Recap — Detailed";

// Palette — Midnight Executive
const NAVY = "1E2761";
const NAVY_DARK = "141a44";
const ICE = "CADCFC";
const WHITE = "FFFFFF";
const CORAL = "F96167";
const GRAY = "64748B";
const DARK = "1E293B";
const SOFT = "F5F7FB";
const TEAL = "0B7A75";

const FONT_H = "Calibri";
const FONT_B = "Calibri";

const W = 13.333;
const H = 7.5;

// --- helpers ---
function addHeader(slide, part, title) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: W, h: 0.5, fill: { color: NAVY }, line: { color: NAVY }
  });
  slide.addText(part, {
    x: 0.5, y: 0.07, w: 8, h: 0.36,
    fontFace: FONT_H, fontSize: 10, color: ICE, bold: true, margin: 0, charSpacing: 3
  });
  slide.addText("STC 2026 Recap", {
    x: W - 3.5, y: 0.07, w: 3, h: 0.36,
    fontFace: FONT_H, fontSize: 9, color: ICE, align: "right", margin: 0
  });
  slide.addText(title, {
    x: 0.5, y: 0.65, w: W - 1, h: 0.6,
    fontFace: FONT_H, fontSize: 24, color: NAVY, bold: true, margin: 0
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.3, w: 0.35, h: 0.07, fill: { color: CORAL }, line: { color: CORAL }
  });
}

function addFooter(slide, pageNum, total) {
  slide.addShape(pres.shapes.LINE, {
    x: 0.5, y: H - 0.42, w: W - 1, h: 0, line: { color: ICE, width: 1 }
  });
  slide.addText("WWSO GTM Container | STC 2026 Recap", {
    x: 0.5, y: H - 0.35, w: 6, h: 0.25,
    fontFace: FONT_B, fontSize: 8, color: GRAY, margin: 0
  });
  slide.addText(`${pageNum} / ${total}`, {
    x: W - 1.5, y: H - 0.35, w: 1, h: 0.25,
    fontFace: FONT_B, fontSize: 8, color: GRAY, align: "right", margin: 0
  });
}

function bullets(items, size = 13) {
  return items.map((t, i) => ({
    text: t,
    options: { bullet: { code: "25A0" }, breakLine: i < items.length - 1, paraSpaceAfter: 4 }
  }));
}

function titleSlide(title, subtitle, meta) {
  const slide = pres.addSlide();
  slide.background = { color: NAVY };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: H, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.8, y: 2.2, w: 1.2, h: 0.1, fill: { color: ICE }, line: { color: ICE } });

  slide.addText("STC 2026", {
    x: 0.8, y: 1.3, w: 10, h: 0.6,
    fontFace: FONT_H, fontSize: 18, color: ICE, bold: true, charSpacing: 8, margin: 0
  });
  slide.addText(title, {
    x: 0.8, y: 2.5, w: 12, h: 1.8,
    fontFace: FONT_H, fontSize: 48, color: WHITE, bold: true, margin: 0
  });
  slide.addText(subtitle, {
    x: 0.8, y: 4.5, w: 12, h: 0.8,
    fontFace: FONT_B, fontSize: 18, color: ICE, margin: 0
  });
  if (meta) {
    slide.addText(meta, {
      x: 0.8, y: H - 1.2, w: 10, h: 0.4,
      fontFace: FONT_B, fontSize: 12, color: ICE, margin: 0
    });
  }
  return slide;
}

function sectionDivider(num, part, tagline) {
  const slide = pres.addSlide();
  slide.background = { color: NAVY_DARK };
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 4.5, h: H, fill: { color: NAVY }, line: { color: NAVY }
  });
  slide.addText(`PART ${num}`, {
    x: 0.8, y: 2.0, w: 4, h: 0.5,
    fontFace: FONT_H, fontSize: 16, color: CORAL, bold: true, charSpacing: 8, margin: 0
  });
  slide.addText(part, {
    x: 0.8, y: 2.6, w: 4, h: 1.8,
    fontFace: FONT_H, fontSize: 38, color: WHITE, bold: true, margin: 0
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 4.5, w: 0.6, h: 0.08, fill: { color: CORAL }, line: { color: CORAL }
  });
  slide.addText(tagline, {
    x: 5.2, y: 2.8, w: 7.5, h: 3.0,
    fontFace: FONT_B, fontSize: 20, color: ICE, margin: 0, italic: true
  });
  return slide;
}

// Main content layout: left = bullet body, right = stats/architecture card
function detailSlide(part, title, leftItems, right, pageNum, total, notes) {
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, part, title);

  // Left column bullets
  slide.addText(bullets(leftItems), {
    x: 0.55, y: 1.6, w: 8.0, h: H - 2.1,
    fontFace: FONT_B, fontSize: 13, color: DARK, valign: "top",
    paraSpaceAfter: 6, margin: 0
  });

  if (right) {
    // Right callout card
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 8.75, y: 1.6, w: 4.1, h: H - 2.15,
      fill: { color: SOFT }, line: { color: ICE, width: 1 }
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 8.75, y: 1.6, w: 0.1, h: H - 2.15, fill: { color: CORAL }, line: { color: CORAL }
    });
    let y = 1.75;
    // Stats block
    if (right.stats && right.stats.length > 0) {
      slide.addText("KEY NUMBERS", {
        x: 8.95, y, w: 3.8, h: 0.3, fontFace: FONT_H, fontSize: 9, color: CORAL, bold: true, charSpacing: 3, margin: 0
      });
      y += 0.3;
      right.stats.forEach(s => {
        slide.addText(s.n, {
          x: 8.95, y, w: 3.8, h: 0.45, fontFace: FONT_H, fontSize: 22, color: NAVY, bold: true, margin: 0
        });
        y += 0.42;
        slide.addText(s.l, {
          x: 8.95, y, w: 3.8, h: 0.3, fontFace: FONT_B, fontSize: 10, color: DARK, margin: 0
        });
        y += 0.35;
      });
      y += 0.1;
    }
    // Use cases / arch
    if (right.useCases) {
      slide.addText("USE CASES / CUSTOMERS", {
        x: 8.95, y, w: 3.8, h: 0.3, fontFace: FONT_H, fontSize: 9, color: CORAL, bold: true, charSpacing: 3, margin: 0
      });
      y += 0.3;
      slide.addText(bullets(right.useCases), {
        x: 8.95, y, w: 3.8, h: 1.5, fontFace: FONT_B, fontSize: 10, color: DARK, valign: "top", paraSpaceAfter: 3, margin: 0
      });
    }
  }

  if (notes) slide.addNotes(notes);
  addFooter(slide, pageNum, total);
  return slide;
}

const TOTAL = 49;

// =====================================================
// Slide 1: Title
// =====================================================
titleSlide(
  "TFC 방향성과 WWSO GTM Container 팀",
  "글로벌 컨텐츠·이니셔티브로의 연결, 그리고 Call for Contributors",
  "WWSO GTM Container Team · 2026 · 17개 세션 요약"
);

// =====================================================
// Slide 2: Scope
// =====================================================
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "OPENING · 02", "이 세션의 범위");

  const cards = [
    { t: "① AWS 서비스 로드맵", d: "Nitro · Spot · EKS · ECS · Lambda · S3 · Transform — 구체 수치·아키텍처·로드맵 포함", c: CORAL },
    { t: "② TFC 운영 모델 변화", d: "Specialist Super Agent · Playbook 자산화 · SA 역할 재정의 · Cross-TFC 협업", c: NAVY },
    { t: "③ 우리 팀의 기여·모집", d: "WWSO GTM Container 팀 4대 이니셔티브와 Call for Contributors", c: TEAL }
  ];
  cards.forEach((c, i) => {
    const y = 1.8 + i * 1.4;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w: 0.15, h: 1.15, fill: { color: c.c }, line: { color: c.c } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.75, y, w: W - 1.3, h: 1.15, fill: { color: SOFT }, line: { color: ICE, width: 1 } });
    slide.addText(c.t, { x: 1.0, y: y + 0.1, w: 11, h: 0.5, fontFace: FONT_H, fontSize: 18, color: NAVY, bold: true, margin: 0 });
    slide.addText(c.d, { x: 1.0, y: y + 0.55, w: 11, h: 0.55, fontFace: FONT_B, fontSize: 13, color: DARK, margin: 0 });
  });

  slide.addText("참가 세션 17개 · Keynote 2 / Core 3 / Containers 8 / Serverless 4 · 참석 약 1,000명 · TFC 238명 · 43 communities", {
    x: 0.6, y: 6.2, w: 12, h: 0.4, fontFace: FONT_B, fontSize: 11, color: GRAY, italic: true, margin: 0
  });
  addFooter(slide, 2, TOTAL);
}

// =====================================================
// Part 1 — Keynote
// =====================================================
sectionDivider("01", "Keynote — TFC의 변혁", "Specialist Super Agent · Playbook 5섹션 · L1/L2→자동, L3/L4→전문가");

// Slide 4: Super Agent Architecture
detailSlide(
  "PART 01 · KEYNOTE",
  "Specialist Super Agent — 어떻게 구성되었나",
  [
    "3단계 파이프라인: (1) 대화형 Probing Questions로 컨텍스트 수집 → (2) Knowledge Vault + Playbook 참조 → (3) 자동 SpecConnect 에스컬레이션",
    "Knowledge Vault = TFC가 큐레이션한 Endorsed Content 저장소 (RAG Knowledge Base 역할)",
    "Siemens 솔루션 스택 참고: Bedrock Agents(오케스트레이션 + 서브에이전트) + Bedrock Knowledge Bases + Explainability 레이어 + prompt engineering",
    "Playbook = 5섹션 마크다운 (Trigger / Deep-dive / Data Points / References / Escalation) — 에이전트가 따라갈 \"계약\"",
    "Endorsed Content에 \"buff\" 부여 — 일반 모델 응답보다 우선 반영되는 랭킹 메커니즘",
    "L1/L2 → Super Agent 자동 처리, L3/L4만 인간 전문가로 라우팅"
  ],
  {
    stats: [
      { n: "6–8일 → 수 분", l: "에스컬레이션 리드타임 단축" },
      { n: "~1,000명", l: "STC 2026 참석 (3일)" },
      { n: "238 / 43", l: "TFC 멤버 / 커뮤니티 수" }
    ],
    useCases: [
      "Matt 데모: 50+ 테넌트 멀티테넌트 EKS 금융 서비스 고객 구성 자동화",
      "Containers TFC 반복 Slack 질문 스케일링",
      "SpecRec 자동 생성 (언어·미팅 방식·타임라인 포함)"
    ]
  },
  4, TOTAL,
  "발표 노트: Specialist Super Agent는 단일 LLM이 아니라 Bedrock Agents 기반 오케스트레이터입니다. 내부적으로 RAG + Agent framework이 결합된 구조로, Knowledge Vault(벡터 저장소에 Endorsed Content 인덱싱) + Playbook(마크다운 기반 실행 가이드)를 함께 참조합니다. 기존 전문가 연결 6~8일이 수 분 내로 단축된 것은 사전 리서치가 자동화되었기 때문입니다. Endorsed Content는 일반 검색 결과 대비 우선권(buff)을 받아 정확도가 높아집니다. Playbook의 5섹션 포맷은 Trigger(언제 호출), Deep-dive(분석 스텝), Data Points(수집 지표), References(참조 자산), Escalation(인간 개입 기준)입니다. Siemens Teamcenter 사례(Bedrock Agents + KB + Explainability)를 표준 레퍼런스 아키텍처로 봐도 됩니다. Outos Labs Agentic Workflow(신약 개발, 논문·arXiv·데이터 연동)는 서브에이전트 체인의 다른 사례입니다."
);

// Slide 5: Playbook format visual
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 01 · KEYNOTE", "Playbook — Agentic 지식의 표준 포맷");

  const sections = [
    { t: "Trigger", d: "언제 이 Playbook이\n호출되어야 하는가\n(유스케이스 조건)" },
    { t: "Deep-dive", d: "전문가가 수행하는\n분석 스텝의 구조화" },
    { t: "Data Points", d: "수집해야 할\n지표·로그·설정값" },
    { t: "References", d: "참조 자산 — docs,\nworkshops, code repos" },
    { t: "Escalation", d: "인간 개입 임계 기준\n(복잡도/리스크 레벨)" }
  ];
  sections.forEach((s, i) => {
    const x = 0.55 + i * 2.54;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.7, w: 2.38, h: 3.7, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.7, w: 2.38, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(`0${i + 1}`, { x, y: 1.9, w: 2.38, h: 0.8, fontFace: FONT_H, fontSize: 32, color: ICE, bold: true, align: "center", margin: 0 });
    slide.addText(s.t, { x, y: 2.75, w: 2.38, h: 0.5, fontFace: FONT_H, fontSize: 17, color: NAVY, bold: true, align: "center", margin: 0 });
    slide.addText(s.d, { x: x + 0.15, y: 3.35, w: 2.08, h: 1.8, fontFace: FONT_B, fontSize: 11, color: DARK, align: "center", margin: 0 });
  });

  slide.addText("\"에이전트 오케스트레이션 계약(Contract)\" — 단순 FAQ가 아닌, Agent가 실행할 수 있는 실행 가능 문서", {
    x: 0.6, y: 5.7, w: W - 1.2, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, italic: true, align: "center", margin: 0
  });
  slide.addText("Siemens 교훈: 실패 원인은 데이터가 아니라 문서 간 누락된 링크(메타데이터) — Playbook이 이 링크를 제공", {
    x: 0.6, y: 6.15, w: W - 1.2, h: 0.4, fontFace: FONT_B, fontSize: 12, color: GRAY, align: "center", margin: 0
  });
  slide.addText("Siemens 정량 성과: PLM 마이그레이션 평가 7주 → 수 일, 50~60% 효율 개선", {
    x: 0.6, y: 6.5, w: W - 1.2, h: 0.4, fontFace: FONT_B, fontSize: 11, color: TEAL, bold: true, align: "center", margin: 0
  });

  slide.addNotes("Playbook은 마크다운 기반 5섹션 구조로 작성됩니다. 이는 RAG 문서가 아니라 \"에이전트가 실행할 수 있는 계약\"으로 설계됩니다. Siemens Teamcenter PLM 마이그레이션 평가는 수동 7주→자동 수 일로 단축, 50~60% 효율 개선이 측정되었습니다. 실패 원인 분석에서 가장 중요한 교훈은 \"데이터는 많지만 링크가 없다\"였고, Playbook의 References 섹션이 정확히 그 누락된 링크를 채우는 역할을 합니다. Deterministic vs Non-deterministic 구분도 중요 — diff 비교 같은 결정적 작업엔 AI를 쓰지 말 것.");
  addFooter(slide, 5, TOTAL);
}

// Slide 6: Special Edition — SA 역할 재정의
detailSlide(
  "PART 01 · KEYNOTE",
  "Special Edition — SA 역할의 재정의 (Shaun Nandi VP)",
  [
    "\"AI는 더 이상 전문 영역이 아니다\" — 2000년대 인터넷처럼 모든 SA의 기본 소양",
    "Agent 배포 풀스택 스킬맵: Python + Strands SDK(+ LangGraph/LangChain/CrewAI) + AgentCore + Containers/ECR + Security/Networking + Observability + ML evaluations",
    "내부 툴 체인: Quiro · Quick · Vidia · Air Traffic Control · Specialist Super Agent",
    "CDE(Customer Development Engineer) 파일럿 — 비프로덕션 환경에서 hands-on 빌드 권한 + 가드레일, 여러 국가에서 진행 중",
    "TFC 전환: 정적 커뮤니티 → Mission-based Learning(just-in-time 동적 커리큘럼)",
    "Area vs Worldwide 스페셜리스트 2분류 유지, 200개 AWS 서비스 중 core 70개에 집중 지침",
    "AIML TFC ↔ Containers TFC blending — \"GPU on Kubernetes\"는 양쪽 영역"
  ],
  {
    stats: [
      { n: "품질 > 양", l: "SpecRec 평가 기준" },
      { n: "N개국 파일럿", l: "CDE 프로그램" },
      { n: "CSM 확대 검토", l: "CDE 인증 대상 확장" }
    ],
    useCases: [
      "Nova Forge · 강화학습 등 first-of-kind 이노베이션",
      "EBC 고객 미팅 중 즉석 프로토타입 생성",
      "AIML × Containers 크로스 도메인 협업"
    ]
  },
  6, TOTAL,
  "Shaun Nandi는 Dow Jones/News Corp CIO 시절 75% 클라우드 전환을 주도한 신임 VP입니다. 핵심 메시지는 SA 역할이 Hands-on Builder + Agentic Steering + CDE로 재편된다는 것. Mission-based Learning은 \"이 고객 미팅에서 지금 필요한 스킬\"을 TFC가 실시간 제공하는 모델입니다. Legal과 협업해 비프로덕션 가드레일을 정립 중입니다. Legend 명칭은 변경 예정."
);

// =====================================================
// Part 2 — Core
// =====================================================
sectionDivider("02", "Core — EC2 Networking / Spot / Field", "Nitro V6 → V7(1.6T) → V8(전체 VPC 오프로드) · Spot ML 예측 · 콘텐츠가 이벤트를 대체");

// Slide 8: COR12 Nitro Architecture + Roadmap
detailSlide(
  "PART 02 · CORE · COR12",
  "Nitro 네트워킹 — 구체적으로 뭐가 좋아지나",
  [
    "Nitro 구조: DPU(SmartNIC)에 네트워킹·스토리지·보안 오프로드 + 호스트에 thin hypervisor (Annapurna 설계 — Nitro + Tranium + Graviton 패밀리)",
    "내부 상태 머신: 5-tuple 해시 → TX/RX 큐 할당 → Ring → Flow Cache(fast path) + Slow Path",
    "ENA Express = SRD(Scalable Reliable Datagram) + multi-pathing + 내장 congestion control — 2022년 출시 시 25 Gbps",
    "세대 계보: V1 (C4, 2013) → V6 (8세대 인스턴스, 현재) → V7 (연말, R200/VR200, 1.6T bandwidth + dual SoC) → V8 (VPC 경로 전체 오프로드)",
    "V7 개선 초점: 네트워킹 bandwidth 1.6T · AIO 구성 추가 · CMR 워크로드 지원",
    "V6 테스트 사례 — M8i large: 360~380 바이트 소패킷에서 10 Gbps 도달, uncontended ElastiCache 워크로드에서 99% 성능 개선 측정"
  ],
  {
    stats: [
      { n: "5 / 10 Gbps", l: "single flow 외부 / CPG TCP 한도" },
      { n: "25 Gbps", l: "ENA Express single flow" },
      { n: "~972K pps", l: "C7i large 128B 소패킷 (Burst 12.5G / Baseline 0.78G)" },
      { n: "5일 → 350초", l: "V6 TCP idle timeout 단축" }
    ],
    useCases: [
      "Palo Alto Firewall, Cisco 라우터, SBC (~200바이트 voice)",
      "GRE/IPsec VPN 터널 (whale flow, 3-tuple)",
      "VXLAN/Geneve/MPLS over UDP (엔트로피 확보)",
      "ElastiCache 고성능 워크로드"
    ]
  },
  8, TOTAL,
  "Nitro V6의 구체 개선: (1) Contract state flush 주기 5일→5분으로 단축 → 연결 테이블 포화 완화. (2) TCP idle timeout 5일→350초 — 좀비 연결 정리. (3) 소패킷(360~380B)에서 10Gbps 라인레이트 도달 — V3(C5 large)에서는 훨씬 큰 패킷 필요했던 것과 대비. V7은 연말 R200/VR200 플랫폼에 탑재, 1.6T bandwidth + dual SoC 구조. V8은 VPC 전체 경로(IGW, NACL, SG, Endpoint Mapping Service, NOVIS 캡슐화)를 하드웨어로 끌어올리는 것이 목표."
);

// Slide 9: COR12 Pitfalls + ENA Queues
detailSlide(
  "PART 02 · CORE · COR12",
  "엔지니어가 알아야 할 함정과 튜닝 레버",
  [
    "5-tuple 해시 한계: GRE/IPsec·VXLAN(외부 IP 고정) 같은 3-tuple whale flow는 single flow 5/10 Gbps 벽 — 내부 엔트로피 확보 필요",
    "Microburst 진단: CloudWatch 평균에 안 보임 → ethtool 메트릭, RX queue depth 증가, TX 측 tc/fq(token bucket) 활용",
    "실측: 10 flow × 1 Gbps = 총 9.x Gbps, MSS 900B 기준 9.5 Gbps. 1초 8 flow × 3 Gbps = 26 Gbps 버스트 유발 테스트 가능",
    "ENA 큐 구조: 기본 ENI당 8 TX/RX 큐 (확장 시 16/32), TX 512 / RX 1024 depth → Configurable ENA Queues로 증설 + core-pinning",
    "V4+ 인스턴스: DDP/IPP 하드웨어 오프로드 활용 위해 최신 ENA 드라이버 필수 (GitHub public page 제공, custom AMI 가능), V5+는 driver binding 강제",
    "Untracked connection + open security group 조합으로 firewall appliance 성능 향상"
  ],
  {
    stats: [
      { n: "8 → 32", l: "ENI당 TX/RX 큐 (확장 가능)" },
      { n: "2배", l: "Flow Balancing: 단일 플로우 성능 (로드맵)" },
      { n: "1 NAU", l: "/28 이상 서브넷 = /16과 동일 비용" }
    ],
    useCases: [
      "단일 ENI에 core-pinning으로 per-vCPU pps 극대화",
      "Microburst 감지/완화 설계 (RXQ depth + ENA Express)",
      "C8INE (로드맵): 네트워킹 appliance용 pps/Gbps per vCPU 최적화"
    ]
  },
  9, TOTAL,
  "함정 요약: (1) 평균 지표(CloudWatch)로는 microburst 안 보임. (2) 3-tuple 워크로드는 single flow 한계에 걸림. (3) 최신 드라이버 없으면 V4+의 DDP/IPP 하드웨어 오프로드 못 씀. 로드맵 Flow Balancing은 ingress/egress 독립 해싱으로 whale flow collision을 방지 — 단일 플로우 성능 2배. Traffic Mirroring은 인스턴스 네이티브가 아닌 네트워킹 서비스로 방향 전환. 메트릭 확장 예정: split queue adverse-dropped, fair share 가시성."
);

// Slide 10: COR14 Spot Architecture
detailSlide(
  "PART 02 · CORE · COR14",
  "Spot — 용량 위기의 시대 (아키텍처 & 예측 모델)",
  [
    "Spot 시스템 구조: Capacity Predictions + Customer Requests(orchestrator 경유) → Allocation Decision → Instance Launch",
    "Capacity Pool = instance type × AZ 조합",
    "예측 모델 전환: 6~7년 사용한 reflection(과거 최저 capacity를 미래에 투영) → ML 예측 (지난 4~5개월 개발, 정확도 측정·튜닝)",
    "Allocation 결정 요소: Price + Priority + Diversification 균형 — Price-Capacity-Optimized 권장, Lowest-Price 비권장",
    "가시성: Capacity Manager(rearview) · Spot Placement Score(1~10, region/AZ)",
    "Nitro pool balancing: 소형 수요 과다 시 large pool 일부 chop-up",
    "Top 250 고객이 Spot 사용량의 80% 차지 — 소수 고객 행동 변화가 큰 영향"
  ],
  {
    stats: [
      { n: "2분", l: "Spot 반환 통지" },
      { n: "<5%", l: "US-East-1 인터럽션율 (Sao Paulo/Mexico는 급등)" },
      { n: "최소 3~5", l: "instance types / pools 권장" }
    ],
    useCases: [
      "Carpenter on Kubernetes — Spot→OD 자동 fallback",
      "Nubank (최대 Spot 고객) · Stripe · Epic · CommerceIQ",
      "Morgan Stanley: 11월 장애 후 대량 OD → 야간 미사용 → Interruptible ODCR 전환"
    ]
  },
  10, TOTAL,
  "ML 예측이 기존 reflection 방식보다 우월한 이유: 과거 최저점 투영은 보수적이어서 over-prediction 유발 — capacity가 실제로는 있는데 거절하는 경우 발생. ML은 다중 신호(수요 패턴, 가격 버킷, 시계열) 통합. Allocation에 private pricing awareness 통합 예정 — per-vCPU 계약 고객의 price bias 조정. Price bucketing(하단 1% 가격은 동일 취급)으로 Spot 자연 분산. CommerceIQ 사례: capacity-optimized의 blast radius 이슈를 분산 요청으로 해소. Carpenter RBR 통합은 Brandon 주도 대기 중. Spot Blueprint feature deprecate 검토 중 (ASG blueprint 현재 broken)."
);

// Slide 11: COR14 Flexibility + ODCR
detailSlide(
  "PART 02 · CORE · COR14",
  "Spot Flexibility Blueprint & Interruptible ODCR",
  [
    "Flexibility Blueprint 4축: multi-family × multi-arch × multi-generation + ABIS(Attribute-Based Instance Selection)",
    "Allocation strategy: Price-Capacity-Optimized 권장 — Lowest-Price는 고경쟁 풀로 몰려 인터럽션 증가",
    "Peak/Off-peak 가격 레버로 야간 이동 장려",
    "Interruptible ODCR 흐름: 미사용 OD 예약을 Spot성으로 전환 — Stripe, Epic은 수년간 활용 중",
    "SPS(Spot Placement Score) 시계열 반환(로드맵) → 시간대별 스코어 비교",
    "Account/workload 단위 time-to-interruption 분포 모니터링 추가 예정",
    "Forced diversification — launch 후 실제 분포 보고 결정하는 방식 로드맵"
  ],
  {
    stats: [
      { n: "2026 말까지", l: "\"Defense play\" — 안정화·업리프트 집중" },
      { n: "미사용 → Spot", l: "Interruptible ODCR 효과" },
      { n: "80%", l: "Top 250 고객의 Spot 사용량 비중" }
    ],
    useCases: [
      "Morgan Stanley: 야간/주말 미사용 OD → Interruptible ODCR",
      "Carpenter에 RBR 통합(대기 중, Brandon 주도)",
      "Spot Blueprint feature deprecate 검토"
    ]
  },
  11, TOTAL,
  "Defense play의 의미: 신규 기능 공격적 출시가 아닌, 기존 고객 경험 안정화와 예측 정확도 개선에 집중. RBR(Rebalance Recommendation) 과거 메시지 \"70% 확률로 10분 이상 여유\"는 현재 재검토 중. P5 외 Spot ODCR 확대도 검토. ASG blueprint 현재 broken 상태라 deprecate 검토."
);

// Slide 12: COR13 Field
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 02 · CORE · COR13", "Field & PMM 협업 — 구체 예산·ROI 수치");

  const stats = [
    { n: "$9K", l: "영상 제작 (특정 캠페인)" },
    { n: "18M", l: "누적 조회수" },
    { n: "54M+", l: "누적 impression (3배)" },
    { n: "$27.5K", l: "표준 영상 예산 ($20K 녹화 + $7.5K 프로모)" }
  ];
  stats.forEach((s, i) => {
    const x = 0.55 + i * 3.17;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.7, w: 3.0, h: 1.55, fill: { color: NAVY }, line: { color: NAVY } });
    slide.addText(s.n, { x, y: 1.8, w: 3.0, h: 0.85, fontFace: FONT_H, fontSize: 30, color: WHITE, bold: true, align: "center", margin: 0 });
    slide.addText(s.l, { x, y: 2.7, w: 3.0, h: 0.5, fontFace: FONT_B, fontSize: 11, color: ICE, align: "center", margin: 0 });
  });

  slide.addText(bullets([
    "EC2 PMM 팀은 3명 (Art Buddo Principal / Olga Graviton / Mytree x86+Mac) · Santa Clara 기반",
    "케이스 스터디 리드타임 6~12주 표준, 장기 9~12개월 — EU/Asia/Mexico 우선",
    "re:Invent 2025 컴퓨트 Lightning Talk 평균 31명 (최고 82명 quantum, 최저 9/12명) vs Data 평균 80명 → 토픽 재고",
    "Connected Communities 5월 종료 → 대체 이벤트 플랫폼 탐색 중 (Luma 후보, Splash That은 marketing org만 생성), MCP 자동화 프로토타입 검토",
    "2026 Summit: Toronto · New York · LA back-to-back, 7월 종료 목표 (뉴욕 6월 — 습도 완화)",
    "이벤트 ROI 기준: 60~100명 규모에 $20K~$30K (예산 10%)면 ROI 검토 대상"
  ]), {
    x: 0.55, y: 3.5, w: W - 1.1, h: 3.3, fontFace: FONT_B, fontSize: 12, color: DARK, valign: "top", paraSpaceAfter: 5, margin: 0
  });

  slide.addNotes("AMD/Intel 펀딩으로 non-Graviton 비디오 제작 가능 (Darko의 AMD R-series 25% 성능 개선 게임 사례, Psy의 Intel Xeon 6 Kubernetes 영상 등). Graviton은 내부 예산. Dave Brown + Lip-Bu Tan(Intel) / AMD CEO 대담 영상, Aurora 고객 영상 등도 포함. AMD 대형 캠페인은 2024 말~2025 초 경쟁사 캠페인 대응으로 하반기 런칭 예정. Prague 오픈소스 이벤트 Linux 팀 후원 진행. Art에게 Slack DM으로 요청 접수하면 파이프라인 진입 가능.");
  addFooter(slide, 12, TOTAL);
}

// =====================================================
// Part 3 — Containers
// =====================================================
sectionDivider("03", "Containers — 8개 세션", "Security / AI Isolation / GenAI Inference / SaaS / Scale / Routing / S3 Files / Modernization");

// Slide 14: CON20 Secure-by-Default
detailSlide(
  "PART 03 · CONTAINERS · CON20",
  "Secure-by-Default — AWS Security AGI 2026 Pilot",
  [
    "AWS Security AGI 2026 Pilot 4대 이니셔티브: (1) Security attach(SHIP 프로그램) (2) Partner co-build (3) Perception gap (4) Secure-by-Design/Default",
    "Secure-by-default 3개 타겟 카테고리: Containers(EKS/ECS), Storage, Compute(EC2)",
    "Fargate 기본 보안(no SSH · no privileged · read-only FS)을 EKS/ECS로 확산",
    "Declarative policies로 조직 단위 강제 — 예: \"암호화되지 않은 리소스 배포 금지\"",
    "S3 기본 암호화 전환 선례 — 고객 영향 거의 없음, 신규 리소스에만 적용 방식 차용",
    "기존 워크로드 미변경, Organization level opt-out 제공 예정",
    "JP Morgan CISO 공개서한 · Salesforce PFR 분석 기조와 일치"
  ],
  {
    stats: [
      { n: "$18.6B", l: "5년간 보안 관련 매출 기회 (PFR 분석)" },
      { n: "21% / 23%", l: "보안 신뢰도 AWS vs Microsoft (2025)" },
      { n: "8~10주", l: "엔터프라이즈 보안 평가 (최대 6개월, Disney 연 1,000+ 벤더)" },
      { n: "40~60%", l: "Citgo Initiative: 평가 기간 단축 목표" }
    ],
    useCases: [
      "Capital One · Disney · Robinhood (평가 지연 해소)",
      "Tyler Technologies: \"SCP/Pod Identity/IAM 너무 복잡\"",
      "Red Hat ROSA: immutable root FS + non-priv 기본으로 \"더 안전\" 인식"
    ]
  },
  14, TOTAL,
  "Secrets 관리 논쟁 포인트: Secrets Manager CSI driver(env/volume 노출)보다 SDK 호출이 내부 가이던스상 더 안전. PSA(Pod Security Admission)로 privileged mode 경고/감사, Admin Network Policy로 default-deny. Capital One은 Guard Duty 불필요(Wiz 자체 사용) → opt-out 필요. EKS 프라이빗 엔드포인트 라우팅(AWS 내부 경유) 신규 옵션 검토 중."
);

// Slide 15: CON13 MicroVM
detailSlide(
  "PART 03 · CONTAINERS · CON13",
  "CON13 — AI Agent MicroVM 샌드박스",
  [
    "스택: Bare-metal EC2 (M5 metal) → EKS → Kata Containers (CRI) → Cloud Hypervisor MicroVM → OpenCode Operator (서드파티 오픈소스)",
    "KVM (커널 하이퍼바이저) + VMM (Cloud Hypervisor/QEMU/Firecracker) 분리 구조",
    "Cloud Hypervisor 선택: 메모리 핫플러그, 파일시스템, 네트워킹 등 Firecracker 대비 풍부 — 일반 VM에 가까운 에뮬레이션",
    "Chromium headless 사이드카를 MicroVM 내부에 주입 → 에이전트 브라우저 접근",
    "LLM 연결: Kimi K2 (P6), Nvidia Nemotron (200B 미만, G6E), Bedrock",
    "RuntimeClass = kata-clh 지정 → Karpenter로 M5 metal 프로비전 → OpenCode Controller가 MicroVM+Chromium+에이전트 자동 구성",
    "UX: Telegram 음성 지시 → Bob 에이전트가 MicroVM 내부에서 코딩/브라우징/파일 다운로드 (Whisper CPU 전사)"
  ],
  {
    stats: [
      { n: "> $1000/월", l: "M5 metal 기준 (Magnini 대비 저렴)" },
      { n: "200B 미만", l: "Nemotron G6E 적재 한도" },
      { n: "CVE 1건 = 탈출", l: "일반 컨테이너 격리 한계" }
    ],
    useCases: [
      "Crypto.com — 전 고객에 에이전트 제공 (멀티테넌트)",
      "중국 대기업 — 에이전틱 코딩 SaaS (Hero-as-a-Service)",
      "Cloud Tinker (동남아 SI) — 샌드박스 플랫폼 엔지니어링",
      "DevOps Agent for EKS (차주 TFC all-hands 발표 예정)"
    ]
  },
  15, TOTAL,
  "왜 컨테이너 격리로 부족한가: namespace/cgroup만으로는 커널 공유 — CVE 1건이면 호스트 탈출 가능. MicroVM은 별도 게스트 커널로 공격 표면 축소. Kata Containers가 CRI 레이어에 들어가 기존 K8s 경험 유지. EC2 Gen8 Intel Nested Virtualization으로 metal 불필요하나 Karpenter 패치 대기 중. 서비스 팀에 Cloud Hypervisor용 공식 base AMI 요청 상태."
);

// Slide 16: CON14 Architecture
detailSlide(
  "PART 03 · CONTAINERS · CON14",
  "CON14 — 분산 GenAI 추론 (아키텍처)",
  [
    "5가지 핵심 고려사항: 모델 선정, 컴퓨트 옵션, 메모리 요구사항, 배포/오케스트레이션, 인프라 구성",
    "병렬화 3종: Tensor Parallelism(단일 노드) · Pipeline Parallelism(다중 노드) · Expert Parallelism(MoE/DeepSeek v3)",
    "Disaggregated Serving: Prefill/Decode 분리, KV Cache를 InfiniBand 또는 EFA로 전송 (NIXL)",
    "프레임워크: vLLM (가장 성숙) · LLM-D (vLLM 위 오케스트레이터, 6일 전 CNCF incubating, 분산 KV cache + 스마트 라우팅)",
    "DRA (Dynamic Resource Allocation): UltraServer(9~18 EC2 결합, 최대 72 GPU)의 compute domain 인지 스케줄링. NVLink + EFA 자동 구성",
    "모델 로딩 파이프라인: S5CMD + S3 → NVMe 스테이징 → SOCI lazy load"
  ],
  {
    stats: [
      { n: "~160GB", l: "70B 모델(FP16) 메모리 (weight 150 + KV 10~15% + overhead)" },
      { n: "72 GPU", l: "UltraServer 최대 (Blackwell)" },
      { n: "30분 → 9분", l: "2TB 의료 모델 콜드 스타트 (S5CMD+S3)" },
      { n: "19ms / 5.58s", l: "Disaggregated P50 TTFT / E2E (vs 28.7ms / 9.5s)" }
    ],
    useCases: [
      "의료 기업 2TB 모델 로딩 최적화",
      "DeepSeek v3 MoE — Expert Parallelism",
      "Multi-TB 모델 — UltraServer + DRA",
      "20+ tokens/sec 고일관성 추론 (P/D 분리)"
    ]
  },
  16, TOTAL,
  "KV cache 전송이 EFA 기반인 이유: Decode 단계에서 prefill 결과(KV)를 GB/초 단위로 받아야 — 기존 TCP로는 불충분. NIXL = Nvidia Inference eXchange Library. LLM-D는 vLLM을 orchestrate하는 레이어, CNCF sandbox → incubating 전환 6일 전 발표. AWS distro manager 출시 예정. 45GB Llama 3.1(9 shards) 벤치마크에서 S5CMD+S3+NVMe 조합이 FSx/EFS 대비 압도적."
);

// Slide 17: CON14 Model Loading bar chart
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · CON14", "모델 로딩이 진짜 병목 — 스토리지 옵션 비교");

  const rows = [
    { n: "S5cmd + S3 → NVMe", v: 100, t: "최적 (9분, 2TB 의료모델)", c: CORAL },
    { n: "FSx Lustre", v: 50, t: "중간", c: NAVY },
    { n: "EFS", v: 30, t: "느림 (sequential read)", c: TEAL },
    { n: "EBS gp3", v: 20, t: "가장 느림", c: GRAY }
  ];
  rows.forEach((r, i) => {
    const y = 1.8 + i * 0.75;
    slide.addText(r.n, { x: 0.55, y, w: 2.8, h: 0.55, fontFace: FONT_H, fontSize: 14, color: NAVY, bold: true, valign: "middle", margin: 0 });
    slide.addShape(pres.shapes.RECTANGLE, { x: 3.4, y: y + 0.1, w: 6.8 * (r.v / 100), h: 0.35, fill: { color: r.c }, line: { color: r.c } });
    slide.addText(r.t, { x: 10.3, y, w: 2.8, h: 0.55, fontFace: FONT_H, fontSize: 12, color: DARK, bold: true, valign: "middle", margin: 0 });
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 5.1, w: W - 1.1, h: 2.0, fill: { color: SOFT }, line: { color: ICE } });
  slide.addText("구체 수치 요약", { x: 0.75, y: 5.2, w: 12, h: 0.35, fontFace: FONT_H, fontSize: 13, color: CORAL, bold: true, charSpacing: 2, margin: 0 });
  slide.addText(bullets([
    "70B FP16 모델 전체 메모리: ~160GB (weight 150 + KV 10~15%)  → A100/H100 단일 부족",
    "UltraServer 최대 72 GPU (Blackwell)  · DRA로 NVLink+EFA 자동 구성",
    "Disaggregated P50 TTFT: 19ms (vs 일반 28.7ms) · E2E: 5.58s (vs 9.5s)",
    "S5CMD+S3+NVMe로 2TB 의료 모델 30분→9분 (약 3.3배 단축)"
  ]), { x: 0.75, y: 5.55, w: 12.2, h: 1.6, fontFace: FONT_B, fontSize: 11, color: DARK, valign: "top", paraSpaceAfter: 3, margin: 0 });

  slide.addNotes("벤치마크 세부: 45GB Llama 3.1(9 shards) 로딩 테스트에서 S5CMD가 병렬 다운로드로 NVMe에 직접 스테이징. FSx Lustre는 고성능이지만 운영 오버헤드, EFS는 sequential 대량 read에 약함. SOCI(Seekable OCI)로 컨테이너 이미지 lazy load도 추가 최적화.");
  addFooter(slide, 17, TOTAL);
}

// Slide 18: CON17 SaaS
detailSlide(
  "PART 03 · CONTAINERS · CON17",
  "CON17 — SaaS Tenants on EKS (KRO + ACK)",
  [
    "Helm의 한계 → KRO(Kube Resource Orchestrator) + ACK(AWS Controllers for K8s) 프로그래머블 컴포지션",
    "3계층 RGD(Resource Graph Definition): SharedPool → BasicTenant → ProTenant(Basic + dedicated pool 합성)",
    "스택: EKS (Terraform) + Karpenter NodePool (taint: mcp-servers / ai-agents) + Pod Identity + RDS PostgreSQL + pgvector",
    "애플리케이션: 프론트 채팅 UI + Orchestrator 에이전트 + 2개 MCP 서버(web search, code exec) + RAG(RDS+pgvector)",
    "External reference 패턴으로 KRO가 기존 리소스(클러스터, VPC) 참조",
    "KRO 한계: 조건부 필드 검증 부재 (tier=pro면 sharedPool 금지 같은 로직) → 현재는 validating admission webhook으로 우회",
    "Pro 티어 = 10~15 리소스(전용 RDS + 전용 MCP + 전용 node pool), Basic = 공유 MCP/RDS/NodePool + per-tenant pgvector DB"
  ],
  {
    stats: [
      { n: "3시간", l: "Kiro로 데모 구축 (KRO/ACK 무경험)" },
      { n: "~10분", l: "RDS 배포" },
      { n: "10~15", l: "Pro 티어 리소스 수" }
    ],
    useCases: [
      "ISV Agentic SaaS 멀티테넌트 (Basic/Pro 요금제)",
      "브라운필드 고객 (기존 RDS pgvector RAG 마이그레이션)",
      "SaaS Workshop (Rodrigo/Thiago/Pedro 협업)"
    ]
  },
  18, TOTAL,
  "KRO 서비스팀에 전달된 피드백: 조건부 필드 검증 추가 요청. TFC 과제: KRO 공식 문서를 LLM 크롤 가능하게 만들기(agent-crawlable) — Kiro 같은 code agent가 자동으로 RGD 생성하려면 문서 품질 필수. KRO UI → EKS console 통합 예정. Helm 스킬화(SaaS blueprint skill) 커뮤니티 프로젝트 진행 중."
);

// Slide 19: CON18 Scale
detailSlide(
  "PART 03 · CONTAINERS · CON18",
  "CON18 — EKS Networking at 100K Node Scale",
  [
    "Titan(100K 노드 EKS) 실측 최적화: VPC CNI prefix delegation 기본화, IPAMD cache 최소화(노드 레벨만), API server 의존성 제거",
    "kube-proxy: iptables legacy → nftables(2023 전환) → 향후 eBPF",
    "CoreDNS: Titan에서 30 replicas 운영 (일반 3~4) — 대규모에서 오히려 효율적",
    "컨트롤 플레인: VPC Resource Controller에 API batching 적용 (EC2 throttling 회피)",
    "로드맵 프로젝트: Project Cards(pod 네트워킹 개선) · Phoenix(managed Envoy Gateway, N-S) · Z-tunnel(Cilium/Istio Ambient 스타일 sidecar-less E-W) · VPC Lattice(multi-cluster)",
    "Multi-NIC CNI로 IO 대역폭 극대화 · DRA + EFA 플러그인 통합",
    "Anthropic: multi-VPC private 솔루션(노드 VPC와 리소스 VPC 분리, ENI 한도 회피)"
  ],
  {
    stats: [
      { n: "100K / 50K", l: "Titan 공식 / 실제 고객 최대 노드" },
      { n: "256K → 512K → 1M", l: "ENI 한도 (peering → 에스컬)" },
      { n: "1M IP", l: "10K 노드 × 10 pod/node" },
      { n: "1 NAU", l: "/28 = /16 (서브넷 작게 쪼개지 말 것)" }
    ],
    useCases: [
      "Anthropic multi-VPC 프라이빗 솔루션",
      "AI/ML 대규모 트레이닝 (Multi-NIC + EFA + DRA)",
      "IPv6-only 전환 수요 급증"
    ]
  },
  19, TOTAL,
  "30 CoreDNS replicas가 더 효율적인 이유: 대규모 클러스터에서 DNS 쿼리 병렬 처리 + 레플리카당 부담 감소. Auto Mode에서 network policy default-deny 스위치 제공. Admin Network Policy(클러스터 와이드)로 전체 적용. mTLS via Private CA 통합, Gateway API 표준화, IPv6 dual-stack 전면화(노드 IPv4 할당 제거), IPv6-only 클러스터 지원 로드맵."
);

// Slide 20: CON18 Future stack
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · CON18", "미래 네트워킹 스택 — 표준 수렴");

  const stacks = [
    { t: "North-South", d: "Phoenix\nmanaged Envoy Gateway\n(ELB team 소속)", c: CORAL },
    { t: "East-West", d: "Z-tunnel\nsidecar-less\n(Cilium/Istio Ambient 스타일)", c: NAVY },
    { t: "Multi-Cluster", d: "VPC Lattice\n크로스 클러스터 통신\n표준화", c: TEAL },
    { t: "Security", d: "Private CA mTLS\nPod-level isolation\nSG for Pods 밀도 개선", c: "6D2E46" },
    { t: "AI/ML", d: "EFA + DRA 통합\nMulti-NIC CNI\nIPv6-only dual-stack", c: "B85042" },
    { t: "Policy", d: "Gateway API 표준\n7-layer policies\nNLB integration", c: "50808E" }
  ];
  stacks.forEach((c, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.55 + col * 4.22, y = 1.75 + row * 2.5;
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.0, h: 2.2, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.0, h: 0.08, fill: { color: c.c }, line: { color: c.c } });
    slide.addText(c.t, { x: x + 0.25, y: y + 0.2, w: 3.6, h: 0.5, fontFace: FONT_H, fontSize: 18, color: NAVY, bold: true, margin: 0 });
    slide.addText(c.d, { x: x + 0.25, y: y + 0.8, w: 3.6, h: 1.3, fontFace: FONT_B, fontSize: 12, color: DARK, valign: "top", margin: 0 });
  });
  slide.addText("\"Just works\" EKS networking — Auto Mode로 자동화 수렴", {
    x: 0.55, y: 6.85, w: W - 1.1, h: 0.4, fontFace: FONT_H, fontSize: 14, color: CORAL, bold: true, italic: true, align: "center", margin: 0
  });
  slide.addNotes("Phoenix는 ELB 팀이 만드는 managed Envoy Gateway — 고객이 직접 Envoy 운영 부담 제거. Z-tunnel은 Cilium/Istio Ambient 스타일로 sidecar 없이 east-west mesh 제공 — 메모리/CPU 오버헤드 대폭 축소. 2023년 iptables legacy → nftables 전환 이후 eBPF 데이터 플레인이 다음 단계.");
  addFooter(slide, 20, TOTAL);
}

// Slide 21: EKS Auto Mode 진화 + SGPP 개선 로드맵
detailSlide(
  "PART 03 · CONTAINERS · CON18 / CON20",
  "보충: EKS Auto Mode 진화 & SGPP 개선 로드맵",
  [
    "Auto Mode 방향: \"Make it transparent\" — 네트워킹 설정을 packaged single project로 통합, 좋은 기본값 + 필요시 tweak",
    "관리형 CoreDNS로 최종 수렴 — \"eventual goal with auto was to get to managed CoreDNS\"",
    "Titan 100K 노드는 Auto Mode로 미테스트 — Auto의 노드당 CoreDNS accordion 방식은 100K에선 과도 (100,000 CoreDNS 불필요) → regular nodes로 진행",
    "SGPP 현재 한계: 특정 인스턴스 타입만 동작 · pod 총수 상한에 걸림 · ENI당 SG 부착 구조가 K8s pod packing 밀도와 불일치",
    "SGPP 개선 계획: Trunk/Branch ENI + Prefix Delegation 결합 → 동일 SG를 공유하는 다수 pod를 같은 노드에 packing 후 IP 다중 할당 — \"higher density on a single node\"",
    "Pod-level isolation breakout + Private CA 기반 mTLS + Pod Identity 통합 (애플리케이션 간 인증)",
    "CON20 관점 Auto Mode 보안 기본값: Default-deny Network Policy가 single flag로 이미 가능, Admin Network Policy(2024)로 클러스터 와이드 적용, Non-privileged 강제 SCP 검토 중"
  ],
  {
    stats: [
      { n: "Single flag", l: "Auto Mode default-deny NetworkPolicy" },
      { n: "Trunk + Prefix Del.", l: "SGPP 밀도 개선 방식" },
      { n: "Managed CoreDNS", l: "Auto Mode 최종 목표" }
    ],
    useCases: [
      "Titan 100K 노드 = Auto 미적용 (CoreDNS 과다)",
      "신규 클러스터 → Auto Mode + 기본 보안",
      "SGPP로 멀티테넌트 격리 (밀도 개선 후 일반화)"
    ]
  },
  21, TOTAL,
  "Auto Mode는 \"transparent + good defaults\" 방향 — 고객이 네트워크 구성을 직접 짜지 않도록 전체 네트워킹(VPC CNI, kube-proxy, CoreDNS, Network Policy)을 single project처럼 packaging. SGPP의 근본 문제는 \"SG가 ENI에 붙는\" EC2 프리미티브 구조가 K8s의 pod 패킹 밀도와 맞지 않는다는 점 — 이를 Trunk/Branch ENI + Prefix Delegation으로 해결 시도. Admin Network Policy(Adminnetwork policy)는 2024 발표, 클러스터 와이드(네임스페이스 경계 없음) 정책 적용. Non-privileged 강제를 SCP(Service Control Policy)로 조직 레벨 enforce하는 방안 검토 중."
);

// =====================================================
// Slide 22 (NEW): EKS 로드맵 내러티브 — Background & Why
// =====================================================
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · CON18 내러티브", "EKS 로드맵 (1/2) — 배경과 철학");

  // 2 columns: Why / What changed
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 5.4, fill: { color: SOFT }, line: { color: ICE } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("WHY — 로드맵이 이 방향으로 움직이는 이유", { x: 0.75, y: 1.85, w: 5.8, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, margin: 0 });
  slide.addText(bullets([
    "고객 피드백 공통점: \"EKS 네트워킹은 너무 복잡하다 — too many configurations\"",
    "Tyler Technologies: \"SCP / Pod Identity / IAM policy 조합이 과도\" (CON20)",
    "엔터프라이즈 보안 평가 8~10주(최대 6개월) — 기본값 변화가 adoption 레버",
    "Titan/Rainier(100K 노드) · Anthropic(multi-VPC) 같은 극단 케이스가 한계를 노출",
    "AI/ML 워크로드가 네트워킹 요구 상향 — EFA, DRA, multi-NIC, IPv6",
    "App Mesh sunset(2026.9) + Phoenix · Z-tunnel · Lattice 수렴으로 mesh 전략 정리 중",
    "Auto Mode 철학: \"좋은 기본값 + 필요 시 tweak\" — Fargate 성공 패턴 확장"
  ]), { x: 0.75, y: 2.3, w: 5.8, h: 4.7, fontFace: FONT_B, fontSize: 11, color: DARK, valign: "top", paraSpaceAfter: 4, margin: 0 });

  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 5.4, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("NARRATIVE — 3개의 수렴 축", { x: 7.05, y: 1.85, w: 5.7, h: 0.4, fontFace: FONT_H, fontSize: 15, color: WHITE, bold: true, margin: 0 });

  const arcs = [
    { t: "① 단순화 (Simplify)", d: "Auto Mode · 관리형 CoreDNS · 관리형 Envoy (Phoenix) — 고객이 직접 tune하지 않도록" },
    { t: "② 확장성 (Scale)", d: "Multi-VPC · 1M ENI · IPv6-only · CoreDNS 30 replicas · 100K 노드 검증" },
    { t: "③ 통합 (Unify)", d: "Gateway API 표준 · eBPF · mTLS(Private CA) · SG for Pods 밀도 · DRA/EFA 통합" }
  ];
  arcs.forEach((a, i) => {
    const y = 2.4 + i * 1.5;
    slide.addShape(pres.shapes.RECTANGLE, { x: 7.05, y, w: 5.7, h: 1.35, fill: { color: NAVY_DARK }, line: { color: NAVY_DARK } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 7.05, y, w: 0.08, h: 1.35, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(a.t, { x: 7.25, y: y + 0.1, w: 5.4, h: 0.4, fontFace: FONT_H, fontSize: 14, color: CORAL, bold: true, margin: 0 });
    slide.addText(a.d, { x: 7.25, y: y + 0.5, w: 5.4, h: 0.8, fontFace: FONT_B, fontSize: 11, color: ICE, margin: 0 });
  });

  slide.addNotes("발표자 Sergeant(EKS 네트워킹 Senior Manager)의 400-level 딥다이브 맥락: EKS 팀은 현재 3개 축(단순화/확장성/통합)으로 수렴 중. 핵심 철학은 \"Auto Mode + good defaults\"로 Fargate의 성공 패턴(no SSH, no priv, read-only FS가 기본) 확장. AI/ML 시대의 요구사항(대역폭, GPU topology, multi-NIC)을 DRA·EFA·IPv6-only로 흡수. App Mesh sunset은 mesh 레이어 재설계 기회 — Phoenix(managed Envoy, ELB 팀) + Z-tunnel(sidecar-less)로 수렴.");
  addFooter(slide, 22, TOTAL);
}

// =====================================================
// Slide 23 (NEW): EKS 로드맵 — Near-term / Long-term
// =====================================================
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · CON18 / CON17 / CON20", "EKS 로드맵 (2/2) — Near-term / Long-term");

  // Near-term
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 5.4, fill: { color: SOFT }, line: { color: ICE } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("NEAR-TERM (~1년)", { x: 0.75, y: 1.85, w: 5.8, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, charSpacing: 2, margin: 0 });
  slide.addText(bullets([
    "Auto Mode 진화: 네트워킹 전체를 single packaged project · 관리형 CoreDNS 수렴",
    "SGPP 밀도 개선: Trunk/Branch ENI + Prefix Delegation 결합 → higher density per node",
    "IPv6 dual-stack 전면화 → IPv6-only 클러스터 지원 (노드 IPv4 할당 제거)",
    "Multi-VPC 제품화 (Anthropic 프라이빗 솔루션 일반화 — ENI 한도 회피)",
    "Admin Network Policy(2024 발표) 확대 + default-deny single-flag",
    "Pod-level isolation breakout + Private CA 기반 mTLS + Pod Identity 통합",
    "KRO UI → EKS console 통합 (CON17) · 조건부 필드 검증 추가",
    "Secure-by-default Containers 카테고리 · Organization opt-out (CON20)"
  ]), { x: 0.75, y: 2.3, w: 5.8, h: 4.7, fontFace: FONT_B, fontSize: 10, color: DARK, valign: "top", paraSpaceAfter: 4, margin: 0 });

  // Long-term
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 5.4, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("LONG-TERM (수 년)", { x: 7.05, y: 1.85, w: 5.7, h: 0.4, fontFace: FONT_H, fontSize: 15, color: WHITE, bold: true, charSpacing: 2, margin: 0 });
  slide.addText(bullets([
    "\"Full product suite\" — EKS가 app networking + service mesh의 one-stop",
    "Gateway API 표준 수렴 · 7-layer policies · NLB integration 확대",
    "eBPF 데이터 플레인 (iptables legacy → nftables 2023 → eBPF 다음 단계)",
    "Phoenix (ELB 팀 managed Envoy Gateway, N-S) 정식 제품화",
    "Z-tunnel (Cilium/Istio Ambient 스타일 sidecar-less E-W) 통합",
    "VPC Lattice multi-cluster 표준화",
    "EFA + DRA 통합 (AI/ML 대규모 트레이닝, DRAnet)",
    "Project Cards — pod 네트워킹 개선 (SG밀도 + prefix delegation 결합 심화)",
    "EKS 프라이빗 엔드포인트 AWS 내부 경유 라우팅 (CON20)"
  ]), { x: 7.05, y: 2.3, w: 5.7, h: 4.7, fontFace: FONT_B, fontSize: 10, color: ICE, valign: "top", paraSpaceAfter: 4, margin: 0 });

  slide.addNotes("Near-term vs Long-term 분류 기준: CON18 발표자의 명시적 \"near term / long term\" 구분을 따름. Near-term은 이미 플래그/프라이빗 베타/개발 진행 중인 항목, Long-term은 아키텍처 수렴 방향. Phoenix는 ELB 팀이 내부에서 개발 중(managed Envoy Gateway) — 고객이 직접 Envoy 운영 부담을 제거. Z-tunnel은 Cilium/Istio Ambient Mesh 스타일 sidecar-less 구조로 메모리/CPU 오버헤드 축소. Project Cards는 pod 네트워킹 재설계 프로젝트명. DRAnet은 DRA + 네트워크 디바이스(EFA, multi-NIC) 통합. KRO(CON17) UI 통합은 SaaS 고객 온보딩 개선 목적.");
  addFooter(slide, 29, TOTAL);
}

// =====================================================
// Slide 24 (NEW): EKS vs Bedrock / SageMaker 포지셔닝
// =====================================================
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · 포지셔닝 분석", "EKS vs Bedrock / SageMaker — STC에서 다뤄진 범위");

  // Top notice
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: W - 1.1, h: 0.85, fill: { color: NAVY_DARK }, line: { color: NAVY_DARK } });
  slide.addText("주의: STC 2026 17개 세션에서 \"EKS vs Bedrock\", \"EKS vs SageMaker\" 같은 직접 포지셔닝 내러티브는 다뤄지지 않았음", {
    x: 0.75, y: 1.75, w: 12.3, h: 0.4, fontFace: FONT_H, fontSize: 13, color: CORAL, bold: true, margin: 0
  });
  slide.addText("SageMaker는 언급 전무 · Bedrock은 \"경쟁 대상\"이 아닌 \"보완·구성 요소\"로만 등장", {
    x: 0.75, y: 2.1, w: 12.3, h: 0.35, fontFace: FONT_B, fontSize: 11, color: ICE, margin: 0
  });

  // 3 cols: Bedrock context, EKS context, implicit positioning
  slide.addText("Bedrock이 등장한 맥락 (보완 관계)", { x: 0.55, y: 2.65, w: 12, h: 0.35, fontFace: FONT_H, fontSize: 13, color: NAVY, bold: true, margin: 0 });

  const rows = [
    { s: "Keynote", t: "Siemens", d: "Bedrock Agents + Bedrock Knowledge Bases로 Specialist Super Agent 구현 (EKS 무관)" },
    { s: "CON17", t: "SaaS Tenant 데모", d: "Tenant agent가 RAG용 Bedrock API 호출 — EKS 내 워크로드가 Bedrock을 소비" },
    { s: "CON22", t: "Zita PoC", d: "Bedrock + 5 agents, 5 calls로 YAML 생성 (Transform for Containers 활용 패턴)" },
    { s: "SVL20", t: "AgentCore / Claude Code", d: "Bedrock 기반 — Lambda/API GW를 MCP tool로 노출 (Serverless 런타임)" }
  ];
  rows.forEach((r, i) => {
    const y = 3.05 + i * 0.55;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 1.4, h: 0.45, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(r.s, { x: 0.55, y: y + 0.03, w: 1.4, h: 0.4, fontFace: FONT_H, fontSize: 12, color: WHITE, bold: true, align: "center", valign: "middle", margin: 0 });
    slide.addText(r.t, { x: 2.1, y, w: 2.6, h: 0.45, fontFace: FONT_H, fontSize: 11, color: NAVY, bold: true, valign: "middle", margin: 0 });
    slide.addText(r.d, { x: 4.8, y, w: 8.2, h: 0.45, fontFace: FONT_B, fontSize: 10, color: DARK, valign: "middle", margin: 0 });
  });

  // Implicit positioning
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 5.4, w: W - 1.1, h: 1.65, fill: { color: SOFT }, line: { color: ICE } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 5.4, w: 0.1, h: 1.65, fill: { color: TEAL }, line: { color: TEAL } });
  slide.addText("암묵적 전제로 드러난 포지셔닝", { x: 0.75, y: 5.5, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 13, color: TEAL, bold: true, margin: 0 });
  slide.addText(bullets([
    "EKS = AI 워크로드의 컨테이너 런타임 · 분산 추론 오케스트레이터 (CON14: vLLM · LLM-D · DRA · UltraServer 72 GPU)",
    "Bedrock = 관리형 모델 서비스 · Agent 프레임워크 (Agents / Knowledge Bases / AgentCore Gateway)",
    "두 서비스는 \"이것 or 저것\"이 아니라 \"이것 + 저것\" — EKS 위 에이전트가 Bedrock을 도구로 호출하거나, Bedrock Agent가 EKS 워크로드를 orchestrate",
    "SageMaker 미언급은 주목할 만함 — Containers TFC 관점에서는 EKS가 AI 훈련/추론의 primary 선택지로 자리잡는 중"
  ]), { x: 0.75, y: 5.9, w: 12.2, h: 1.1, fontFace: FONT_B, fontSize: 10, color: DARK, valign: "top", paraSpaceAfter: 3, margin: 0 });

  slide.addNotes("SageMaker 미언급의 의미 해석 (발표자 개인 관찰): (1) Containers TFC가 주관하는 세션 구성상 자연스러운 편향일 수 있음, (2) 그러나 CON14의 LLM-D/vLLM/DRA/UltraServer 딥다이브가 SageMaker HyperPod나 Training Jobs를 전혀 참조하지 않고 EKS 단독으로 설명된 점은 Containers TFC 내부 내러티브가 \"AI 워크로드 = EKS\"로 굳어지고 있음을 시사. Bedrock은 모든 세션에서 \"위에서 소비하는 모델 레이어\"로만 등장 — 경쟁 관계가 아닌 스택 상위 레이어. 이 포지셔닝을 내부적으로 논의할 때는 STC의 frame을 그대로 가져가되, 실제 고객 대화에서는 SageMaker/HyperPod 옵션도 함께 제시해야 balance 확보 가능.");
  addFooter(slide, 24, TOTAL);
}

// Slide 25: CON19 Zone-Aware Routing (기존 22에서 번호 변경)
detailSlide(
  "PART 03 · CONTAINERS · CON19",
  "CON19 — ECS Service Connect Zone-Aware Routing",
  [
    "ECS 네트워킹 3옵션 정리: Service Discovery(Cloud Map DNS, health 부재) / ELB(N-S 과도) / Service Connect(Envoy sidecar, E-W) — Service Connect가 이 gap을 메움",
    "Envoy sidecar 자동 주입 → service discovery · 자동 retry · outlier detection · 풍부한 telemetry · safe deployment",
    "Zone-Aware Routing: dynamic locality calculation(residual capacity ratio 기반), 자동 cross-AZ fallback",
    "Min cluster size = 2 × AZ수 (예: 3 AZ면 6 endpoints) 미달 시 자동 cross-AZ",
    "App Mesh 2026.9 Sunset → Service Connect 이관 공식 전략",
    "라우팅 예시: 50% local + 10%(2A, residual 2%) + 40%(2C, residual 8%) 분배",
    "관찰성: Envoy cluster.local / cluster.routing_all stats로 same-zone 트래픽 검증 (전용 메트릭 제공 예정)"
  ],
  {
    stats: [
      { n: "33% → 80%", l: "Same-AZ 트래픽 비중 상승" },
      { n: "1~2¢ / 1~2ms", l: "Cross-AZ 비용 / latency 왕복" },
      { n: "Q2 말", l: "프라이빗 베타 출시" },
      { n: "2026.9", l: "App Mesh Sunset" }
    ],
    useCases: [
      "App Mesh → Service Connect 마이그레이션",
      "고트래픽 E-W 마이크로서비스 cross-AZ 비용 절감",
      "FIPS 규제 환경 · 크로스 계정 서비스 통신"
    ]
  },
  32, TOTAL,
  "Zone-Aware Routing은 무코드 변경 — Cloud Map namespace에 zone-aware env var 활성화(기본 on)하면 자동 적용. Residual Capacity Ratio 기반 동적 가중치로 hot AZ 방지. Service Gateway(Q2): 클러스터당 1개 gateway 리소스, 최대 25 services/ALB 공유, 서브넷·SG 자동 관리 — Express Mode의 기반. FIPS(Q2, TLS 1.3 region별 구성), Dynamic Discovery(Q3, deployment ordering 제약 제거), Standalone Task(Q3), Ingress(Q4), Circuit Breaker custom threshold(올해 내). Cross-account(2025.9), Envoy access logs(2024.10)는 이미 출시."
);

// Slide 23: ECS Service Mesh 왜 필요한가 (Q&A에서 제기된 이슈)
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS · Q&A", "보충: ECS Service Mesh가 왜 필요한가");

  // Left: pain points
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 5.45, fill: { color: SOFT }, line: { color: ICE } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.65, w: 6.1, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("고객 페인 포인트 (CON19 Q&A)", { x: 0.75, y: 1.85, w: 5.8, h: 0.4, fontFace: FONT_H, fontSize: 16, color: NAVY, bold: true, margin: 0 });
  slide.addText(bullets([
    "\"EKS 대비 ECS의 service mesh 기능 부족 때문에 ECS로 마이그레이션 주저\"",
    "ELB는 east-west 트래픽에 과도 (overkill)",
    "Service Discovery (Cloud Map DNS)는 health awareness / 로드밸런싱 부재",
    "그 간극을 채우는 관리형 mesh가 Service Connect",
    "발표자는 \"오프라인 논의\"로 구체 계획 공개 회피"
  ]), { x: 0.75, y: 2.35, w: 5.8, h: 4.6, fontFace: FONT_B, fontSize: 12, color: DARK, valign: "top", paraSpaceAfter: 5, margin: 0 });

  // Right: Service Connect value
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 5.45, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.85, y: 1.65, w: 6.0, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("Service Connect가 제공하는 가치", { x: 7.05, y: 1.85, w: 5.7, h: 0.4, fontFace: FONT_H, fontSize: 16, color: WHITE, bold: true, margin: 0 });
  slide.addText(bullets([
    "Envoy sidecar 자동 주입 · 구성 단순화 (App Mesh는 별도 컨트롤 플레인 관리)",
    "Built-in service discovery · 자동 retry · outlier detection",
    "풍부한 traffic telemetry · safe deployments",
    "Zone-Aware Routing으로 cross-AZ 비용·latency 절감",
    "Service Gateway · FIPS · Dynamic Discovery · Custom Circuit Breaker 등 신규 기능의 기반 플랫폼",
    "App Mesh에는 신기능 투자 없음 — 2026.9 Sunset"
  ]), { x: 7.05, y: 2.35, w: 5.7, h: 4.6, fontFace: FONT_B, fontSize: 12, color: ICE, valign: "top", paraSpaceAfter: 5, margin: 0 });

  slide.addNotes("추가 참고: ECS GPU 지원 계획은 STC 2026 17개 세션 전체에서 명시적 언급 없음. CON14 분산 GenAI 추론은 전적으로 EKS 기반, CON19 ECS 로드맵(Service Gateway, FIPS, Dynamic Discovery, Standalone Task, Q4 Ingress, Circuit Breaker)에도 GPU 항목 없음. ECS의 GPU 수요는 EKS로 흡수하는 방향으로 보이며, 이 부분은 추후 확인 필요.");
  addFooter(slide, 29, TOTAL);
}

// Slide 24: CON21 S3 Files
detailSlide(
  "PART 03 · CONTAINERS · CON21",
  "CON21 — S3 Files 딥다이브",
  [
    "GA: 2025-11-15 (차주) · S3 버킷 앞단 네이티브 파일 시스템 · NFS v4.1+, 포트 2049",
    "내부: EFS 기술 기반 (Elastic throughput) + S3 11 9s durability 유지",
    "CSI driver = EFS CSI 재사용 (EFS utils 기반) — EKS add-on, Fargate 지원",
    "여러 파일시스템 ↔ 동일 버킷/prefix 매핑 가능, Access Point 자동 생성",
    "Lifecycle: 파일시스템 import 파일 30일 기본 만료(1일까지 단축 가능) 후 S3로만 유지",
    "Import 기본: 디렉토리 액세스 시 <1MB 파일 자동 import (128KB→1MB로 당일 변경)",
    "Read-bypass: IO size 크거나 sequential 대량 read 시 파일시스템 우회 → S3 직접 read (terabytes/s)",
    "Eventual consistency 최대 1분, 동일 prefix 여러 FS 시 read-after-write 보장, 충돌 시 .lostandfound 폴더"
  ],
  {
    stats: [
      { n: "60 GB/s · 5 GB/s", l: "Elastic throughput read / write (EFS 기준)" },
      { n: "terabytes/s", l: "S3 direct read bypass" },
      { n: "79%", l: "CNCF 2025: stateful 컨테이너 워크로드 운영 비율" },
      { n: "~3,000", l: "Storage Gateway File Gateway 고객 (대체 대상)" }
    ],
    useCases: [
      "Agentic AI 파일 액세스 (차기 공식 워크샵)",
      "M&E · genomics · AI/ML training · financial quant",
      "Storage Gateway File Gateway on EC2 대체",
      "Hybrid nodes (온프레 Direct Connect) 액세스"
    ]
  },
  27, TOTAL,
  "API: GetSynchronizationConfiguration으로 trigger 커스터마이징 — OnDirectoryRead / OnFileAccess / OnDemand, sizeLessThan(1MB 기본), expiration. 전 세계 EFS의 약 1/3이 Kubernetes 연결. 설계 포인트: 작은 파일은 file system에 캐시해 POSIX 성능, 큰 파일은 S3 직접으로 경제성 — 두 마리 토끼. EFS/FSx Lustre/Mountpoint와 공존 — 완전 POSIX는 S3 Files, HPC 훈련은 Lustre. S3 콘솔에 Launch Wizard 포함."
);

// Slide 24: CON22 Transform
detailSlide(
  "PART 03 · CONTAINERS · CON22",
  "CON22 — AWS Transform for Containers (11-15 GA)",
  [
    "현대화 2축: Framework modernization(legacy code/runtime 업그레이드) + Architecture modernization(모놀리식→마이크로서비스)",
    "Assessment framework: TCO → Discovery → Application → Network/DB → Portfolio prioritization",
    "AI 툴 스택: Kiro / Claude Code (agentic IDE) + AWS Transform(.NET / Mainframe) + Transform for Containers(신규) + ISV 파트너(Tessel, nFunction)",
    "워크플로우: GitHub/Bitbucket 연결 → multi-repo/multi-service 소스 분석 → Dockerfile 생성(best practice 내장) → ECR push(스캔) → Terraform IaC → 테스트 → prod 승인 게이트",
    "현재 IaC: Terraform만 지원 — CDK/CloudFormation은 Q2 후",
    "Zeta PoC: Bedrock + 5 agents(5 calls)로 YAML 생성",
    "한 고객: 150M LoC HVPL 커스텀 언어 → Kiro + MCP(내부 문서)로 모듈화"
  ],
  {
    stats: [
      { n: "11-15", l: "Transform for Containers GA" },
      { n: "Terraform만", l: "현재 지원 IaC (CDK/CFN: Q2 후)" },
      { n: "150M LoC", l: "단일 고객 커스텀 언어 규모" }
    ],
    useCases: [
      "VMware → AWS 마이그레이션 (Broadcom 이슈)",
      "모놀리식 .NET/Java 대규모 포트폴리오",
      "Mainframe modernization (Transform for Mainframe)",
      "커스텀 언어(HVPL ERP) → MCP + Kiro 표준화"
    ]
  },
  32, TOTAL,
  "활용 프롬프트: \"analyze application architecture\", \"assess cloud readiness\", \"generate Dockerfile\" → 의존성 매핑, 하드코딩 secret 탐지, Dockerfile 다운로드·수정·재업로드. Agent가 소스 repo에 commit 가능(IAM 권한 기반). 로드맵 Q2+: CDK/CFN, EKS cluster 자동 생성, Business context injection, blocker 자동 식별, post-deployment validation, DMS 통합 DB migration, EFS/S3 데이터 population. 장기: Server containerization(소스 없이 서버 분석→컨테이너화). Modernization Assessment Tool Advisor(Q suite agent)로 파트너 추천."
);

// Slide 26: Containers Takeaway — "기본값 레버"의 3층 의미
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 03 · CONTAINERS", "Containers 파트 Takeaway — \"기본값을 바꾸는 것이 adoption의 레버\"");

  // Top: 6 축 요약 카드 (2 rows x 3 cols, 작게)
  const items = [
    { t: "Security", d: "Fargate no-priv EKS 확산", c: CORAL },
    { t: "AI Workloads", d: "MicroVM · LLM-D · DRA", c: NAVY },
    { t: "SaaS", d: "KRO/ACK 컴포지션", c: TEAL },
    { t: "Scale", d: "Auto Mode · SGPP 밀도 · IPv6-only", c: "B85042" },
    { t: "Cost/Routing", d: "Zone-Aware 기본 ON", c: "6D2E46" },
    { t: "Modernize", d: "Transform spec-driven", c: "50808E" }
  ];
  items.forEach((c, i) => {
    const col = i % 6;
    const x = 0.55 + col * 2.12, y = 1.65;
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.0, h: 1.15, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.0, h: 0.06, fill: { color: c.c }, line: { color: c.c } });
    slide.addText(c.t, { x: x + 0.15, y: y + 0.12, w: 1.8, h: 0.4, fontFace: FONT_H, fontSize: 13, color: NAVY, bold: true, margin: 0 });
    slide.addText(c.d, { x: x + 0.15, y: y + 0.5, w: 1.8, h: 0.62, fontFace: FONT_B, fontSize: 9, color: DARK, valign: "top", margin: 0 });
  });

  // "기본값 레버" 의미 — 3층 설명
  slide.addText("왜 \"기본값 레버\"인가 — 3층 의미", {
    x: 0.55, y: 3.0, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 16, color: CORAL, bold: true, charSpacing: 2, margin: 0
  });

  const layers = [
    { n: "01", t: "보안 평가 단축", d: "엔터프라이즈 보안 평가 8~10주(최대 6개월) · Disney 연 1,000+ 벤더.\n기본값이 안전하면 고객 검증 항목 ↓ → Citgo Initiative 40~60% 단축 목표" },
    { n: "02", t: "S3 선례가 증명", d: "S3 기본 암호화 전환 후 \"고객 영향 거의 없음\".\n기본값 전환은 파괴적이지 않으면서 대규모 보안 상향이 가능함을 입증 (신규 리소스만 적용)" },
    { n: "03", t: "경쟁 구도 — ROSA vs EKS", d: "Red Hat ROSA는 immutable root FS + non-priv가 기본 → 고객 인식상 \"더 안전\".\nFargate처럼 EKS/ECS도 기본값을 바꿔야 adoption 가속 · $18.6B / 5Y 기회 회수" }
  ];
  layers.forEach((l, i) => {
    const y = 3.45 + i * 1.15;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: W - 1.1, h: 1.05, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 0.1, h: 1.05, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(l.n, { x: 0.75, y: y + 0.15, w: 0.8, h: 0.75, fontFace: FONT_H, fontSize: 28, color: NAVY, bold: true, margin: 0 });
    slide.addText(l.t, { x: 1.7, y: y + 0.15, w: 10.8, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, margin: 0 });
    slide.addText(l.d, { x: 1.7, y: y + 0.55, w: 10.8, h: 0.5, fontFace: FONT_B, fontSize: 11, color: DARK, margin: 0 });
  });

  slide.addText("Containers 8개 세션의 공통 패턴 — Fargate no-priv · CON19 Zone-Aware 기본 ON · CON21 S3 Files 자동 bypass · CON18 Auto Mode · CON17 KRO 기본 컴포지션", {
    x: 0.55, y: 6.95, w: W - 1.1, h: 0.4, fontFace: FONT_B, fontSize: 10, color: GRAY, italic: true, align: "center", margin: 0
  });
  addFooter(slide, 29, TOTAL);
}

// =====================================================
// Part 4 — Serverless
// =====================================================
sectionDivider("04", "Serverless — Durable / LMI / Agent / Messaging", "Serverless = LLM/Agent 런타임 · Strands 3M+ · LMI 최대 85% 할인");

// Slide 28: SVL13
detailSlide(
  "PART 04 · SERVERLESS · SVL13",
  "SVL13 — Lambda Durable Functions Java SDK",
  [
    "구조: DurableHandler<Input, Output> 추상 클래스 → handleRequest 구현, 내부에서 step / wait / 콜백 호출",
    "Thread-per-operation 모델: 각 step이 실제 OS 스레드 실행, Java 21+ Virtual Thread Pool 구성 가능",
    "스케줄러 스레드 + CompletableFuture 기반 동기화, 활성 스레드 deregister/re-register로 suspension 트리거",
    "Checkpoint 배칭 API 2개: checkpoint durable execution + get durable execution state (pagination 시)",
    "타입 토큰 기반 정적 타이핑 — 각 branch/step이 고유 제네릭 반환 타입 (JS/Python SDK와 차별화)",
    "Positional ID (1,2,3...) 기반 replay 매칭 — 비결정 로직은 반드시 step() 래핑 필수",
    "Omega 전략 PR: 인프라 코드 없이 code+config로 trigger 표현 → 통합 개발 경험"
  ],
  {
    stats: [
      { n: "~3,000", l: "execution당 max operations" },
      { n: "256KB 초과", l: "custom serializer로 대용량 payload" },
      { n: "2시간 대기 = $0", l: "callback 패턴 suspension 비용" }
    ],
    useCases: [
      "Order approval flow (callback으로 외부 승인 대기)",
      "Parallel fan-out (branch<User>, branch<CreditScore> allOf/anyOf)",
      "Step Functions 대체 — 동적 state machine / 256KB 초과 payload",
      "장시간 대기 워크플로 (2h 대기 중 compute cost 0)"
    ]
  },
  33, TOTAL,
  "배치 플러시 조건: item limit / size limit / configurable delay timer 중 earliest deadline. Python GIL, JS single-thread event loop는 1코어 제한 — Java는 true multi-core parallelism (OS thread or virtual thread). Thread-local, MDC logger context 활용 가능. .NET SDK POC 존재(타임라인 없음), Go/Rust 다음 우선순위 논의. 커뮤니티가 language spec 기반 SDK 자체 구축 가능(문서화됨). Feature parity는 고객 요청 기반 결정."
);

// Slide 28: SVL14 LMI
detailSlide(
  "PART 04 · SERVERLESS · SVL14",
  "SVL14 — Lambda Managed Instances 튜닝",
  [
    "5 노브: Lambda memory · per-environment concurrency · instance size(세대/칩) · CPU:Memory ratio(2:1/4:1/8:1) · total vCPU",
    "5 차원: latency · throughput · concurrency · utilization · cost",
    "멀티 컨커런트 실행 환경: 언어별 상이 — Java 멀티스레드, Python 프로세스-per-request, Node.js 이벤트 루프",
    "Min/Max execution environment로 pre-warm pool 관리",
    "CloudWatch Lambda Logs Insights 확장 — 기존 on-demand Lambda CPU 메트릭 수집",
    "권장 기준: 월 $500+ Lambda 비용 (rule of thumb)",
    "Cold start 사실상 0 (sandbox 초기화 제거) — Fargate 이전의 대안"
  ],
  {
    stats: [
      { n: "57% / 85%", l: "OD 대비 할인 / SP 적층 최대" },
      { n: "2.3x", l: "P99 latency 악화 (concurrency ↑)" },
      { n: "412 / 119", l: "concurrency 5 / 10 throughput (sc/sec)" },
      { n: "sweet spot ≈ 5", l: "per-env concurrency (CPU contention)" }
    ],
    useCases: [
      "Monte Carlo 시뮬레이션 (1M 시나리오)",
      "Renre (재보험사): 허리케인 가격산정 하루→4분→LMI",
      "$40K/월 Lambda 고객 비용 최적화",
      "기존 Lambda → Fargate 이전 중간 단계"
    ]
  },
  33, TOTAL,
  "실험: 4GB memory, concurrency 10, C6i.xlarge, 2:1 ratio → 2 vCPU. 설정 concurrency 10이었으나 CPU contention으로 실제 5만 활용 → 100% 미도달. 메모리 활용 40MB/4GB로 낭비 vs CPU 90% 스파이크. 한 고객 사례 80% 비용 절감 실현. CPU-bound 워크로드는 8:1 대신 2:1 ratio로 vCPU 확보. Power Tuning류 right-sizing 도구 미존재 → Compute Optimizer에 구축 추진 (고객 스토리 수집 중). Leandro(Power Tools 팀) 블로그 포스트 준비. Scale-to-zero non-prod 요구 증가."
);

// Slide 29: SVL20
detailSlide(
  "PART 04 · SERVERLESS · SVL20",
  "SVL20 — Serverless × AI Agent",
  [
    "Agent 3대 Primitive: reasoning model · system prompt · tools (+ 확장: memory 단기/장기)",
    "AWS Agentic Stack: AgentCore + Strands(오픈소스) + Kiro(spec-driven) + Claude Code(Bedrock BYOM)",
    "Serverless → Agent 매핑: Step Functions(오케스트레이션) / Lambda(tool execution) / EventBridge+SQS+SNS(A2A agent bus) / API Gateway(endpoint) / SAM(IaC)",
    "AgentCore Gateway: Lambda/API Gateway target을 MCP tool로 즉시 노출",
    "Kiro Powers/Skills: Strands를 skill로 설치 → 에이전트 개발·배포 파이프라인 일체화",
    "Supervisor agent 패턴: payment/orders/fulfillment 전담 sub-agent를 Step Functions로 조율",
    "EventBridge를 \"agent bus\"로 사용 (IPC 메시지 버스 유추)"
  ],
  {
    stats: [
      { n: "3M+", l: "Strands SDK 다운로드" },
      { n: "77%", l: "FSI 고객 Step Functions 사용 (agentic content gen)" },
      { n: "1,100", l: "북미 ISV 중 MCP 서버 구축 중" },
      { n: "1s / 1ms", l: "Lambda SnapStart / billing" }
    ],
    useCases: [
      "A Cloud Guru: 서버리스 → agentic 확장",
      "FSI (아일랜드): chargeback 민원 → SQS → Lambda → Bedrock agent 사기 판정",
      "Manchester Airport: EventBridge 이벤트 → agent 고객 알림",
      "PagerDuty webhook → agent 로그/Git 분석 → Teams/Slack"
    ]
  },
  33, TOTAL,
  "Gartner: 실제 코딩 27%, 나머지 73%가 유지/배포/운영. AgentCore Runtime은 Lambda 기반(15분 timeout 커스터마이즈). Kafka → Flink → LLM 이상 탐지 → SQS → Strands agent ECS 상주 consumer 패턴. AWS Transform Custom(Dan Fox 주도) — 수천 Lambda를 차세대 런타임으로 일괄 업그레이드, Serverless Land 900 패턴 대상 테스트. Kiro Powers 공식 repo는 서비스 팀 승인 필요 — TFC 권한 민주화 논의 중. Serverless Kiro Power는 AWS Marketplace 게시 완료."
);

// Slide 30: SVL23 Messaging
detailSlide(
  "PART 04 · SERVERLESS · SVL23",
  "SVL23 — Messaging 도메인 재편",
  [
    "2024-10 조직개편: Messaging (SQS/SNS/Amazon MQ/MSK) spec-rack/GTM이 Serverless PFC → Analytics PFC로 이관",
    "Amazon MQ for RabbitMQ: AMQP 1.0 추가 (기존 0.9) · Graviton · OAuth/mTLS/SSL/cert/IAM 인증",
    "SQS Fair Queues: 멀티테넌트 noisy neighbor 완화, message group ID 기반",
    "SNS FIFO: 처리량 10배 확대 (300 → 3,000 msg/s) · Dual-stack (IPv4/IPv6) · FIS 지원 · 1MB payload",
    "Spec-rack 라우팅: SQS primary → Analytics, SQS+Serverless integration → Serverless TFC",
    "TFC 불균형: Analytics 15명 vs Serverless 200명 (Asia 0, Europe 4, NAMER 7)",
    "공존 패턴: EDA workshop ↔ Streaming workshop 정렬 (Tolga, Elizabeth Davis 협업)"
  ],
  {
    stats: [
      { n: "+80%", l: "RabbitMQ Graviton: throughput/latency/bandwidth" },
      { n: "300 → 3,000", l: "SNS FIFO msg/s (10x)" },
      { n: "+24~30%", l: "RabbitMQ YoY 성장" },
      { n: "150 / 70~80", l: "SQS / Amazon MQ spec-rack 연간" }
    ],
    useCases: [
      "FSI: AMQP 1.0 기반 거래 처리",
      "멀티테넌트 SaaS — Fair Queues 공정 처리",
      "온프레 RabbitMQ 마이그레이션 (Federation/Shovel)",
      "LATAM: Analytics=MSK, EDA=SQS/SNS 분리"
    ]
  },
  33, TOTAL,
  "로드맵: 2025 하반기 RabbitMQ Private connectivity, Prometheus plugin + Grafana, Federation/Shovel private. 2025 말 RabbitMQ MQTT/STOMP/Stream queue (Kinesis/Kafka와 포지셔닝 정리). 2025 중반 SQS 100 attributes, Fair Queue backlog 기반 탐지 확장 (in-flight → 전체 backlog). 2027 SQS LIFO / Priority / Global Queues/Streams 평가. Private link SQS/SNS/EventBridge 우선순위 검토. 4/13 Analytics TFC tech lead 협업 체계 확정 회의."
);

// Slide 31: Serverless + roadmap summary
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 04 · SERVERLESS", "Serverless Takeaway & 전 도메인 로드맵 정리");

  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.6, w: W - 1.1, h: 1.0, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addText("Serverless = LLM / Agent 친화적 런타임", {
    x: 0.75, y: 1.75, w: 12, h: 0.45, fontFace: FONT_H, fontSize: 20, color: WHITE, bold: true, margin: 0
  });
  slide.addText("경제성(LMI 57~85%↓) · 내구성(Durable ~3,000 ops) · 이벤트(EDA RabbitMQ +80% / SNS 10x) — AI workload 3요소", {
    x: 0.75, y: 2.2, w: 12, h: 0.4, fontFace: FONT_B, fontSize: 12, color: ICE, margin: 0
  });

  slide.addText("전 도메인 주요 발표 · 로드맵", { x: 0.55, y: 2.8, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, margin: 0 });

  const items = [
    { t: "S3 Files GA", d: "2025-11-15 · 60GB/s read · 차기 워크샵" },
    { t: "Transform for Containers", d: "11-15 GA · Terraform / Q2+ CDK/CFN" },
    { t: "AgentCore Gateway", d: "Lambda/API GW → MCP tool 즉시 노출" },
    { t: "LLM-D", d: "CNCF incubating · AWS distro manager" },
    { t: "SQS Fair Queues", d: "in-flight → backlog 기반 공정성" },
    { t: "Nitro V7 / V8", d: "연말 R200 1.6T / VPC 전체 오프로드" },
    { t: "Interruptible ODCR", d: "미사용 OD → Spot (Stripe/Epic)" },
    { t: "ECS Zone-Aware", d: "Same-AZ 33% → 80% · Q2 말 프라이빗 베타" },
    { t: "App Mesh Sunset", d: "2026.9 · Service Connect 이관" },
    { t: "Amazon MQ RabbitMQ", d: "Graviton +80% · AMQP 1.0 · MQTT 로드맵" }
  ];
  items.forEach((it, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.55 + col * 6.3, y = 3.3 + row * 0.7;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.2, w: 0.15, h: 0.15, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(it.t, { x: x + 0.3, y, w: 2.8, h: 0.6, fontFace: FONT_H, fontSize: 12, color: NAVY, bold: true, valign: "middle", margin: 0 });
    slide.addText(it.d, { x: x + 3.1, y, w: 3.0, h: 0.6, fontFace: FONT_B, fontSize: 10, color: DARK, valign: "middle", margin: 0 });
  });
  addFooter(slide, 34, TOTAL);
}

// =====================================================
// Part 5 — Cross-cutting themes
// =====================================================
sectionDivider("05", "Cross-Cutting 테마", "AI-Native · Secure-by-Default · Platform-Default · TFC Meta");

// Slide 33: Theme 1
detailSlide(
  "PART 05 · THEME 01",
  "AI-Native가 모든 서비스 개발의 축",
  [
    "추론 워크로드 (CON14): LLM-D · DRA · NIXL · S5CMD로 2TB 모델 30분→9분",
    "에이전트 샌드박스 (CON13): Kata + Cloud Hypervisor MicroVM — 컨테이너 격리로 부족",
    "현대화 자동화 (CON22): Transform for Containers + Kiro spec-driven (150M LoC HVPL)",
    "런타임·게이트웨이 (SVL20): AgentCore Gateway · Step Functions as MCP tool · EventBridge agent bus",
    "AI가 서비스의 \"사용자\"로 등장 → 보안·격리·도구 노출 전면 재설계",
    "내부 툴 생태 (Keynote Special): Strands SDK 3M+ 다운로드 · LangGraph/CrewAI 호환"
  ],
  {
    stats: [
      { n: "3M+", l: "Strands SDK 다운로드" },
      { n: "77%", l: "FSI agentic content gen에 SFN 사용" },
      { n: "19ms P50", l: "Disaggregated TTFT (vs 28.7ms)" }
    ],
    useCases: [
      "Crypto.com · 중국 대기업 agentic coding SaaS",
      "FSI chargeback · Manchester Airport 항공 알림",
      "Siemens Teamcenter PLM 평가 7주→수 일 (50~60%↑)"
    ]
  },
  33, TOTAL
);

// Slide 34: Theme 2
detailSlide(
  "PART 05 · THEME 02",
  "Secure-by-Default & Isolation",
  [
    "컨테이너 기본값 (CON20): Fargate no-priv / read-only / network policy → EKS/ECS 확산",
    "MicroVM 격리 (CON13): namespace/cgroup만으로는 CVE 1건에 호스트 탈출 — Kata로 상향",
    "Lambda no-priv 철학 확산 · Secrets Manager SDK > CSI (내부 가이던스)",
    "Declarative policies 조직 단위 강제 · Organization opt-out 제공 예정",
    "S3 기본 암호화 전환 선례 — 고객 영향 거의 없음, 신규 리소스만 적용 패턴 차용",
    "Citgo Initiative로 평가 기간 40~60% 단축 목표"
  ],
  {
    stats: [
      { n: "$18.6B / 5Y", l: "보안 관련 매출 기회 (PFR)" },
      { n: "8~10주", l: "엔터프라이즈 평가 기간 (최대 6개월)" },
      { n: "21% vs 23%", l: "AWS vs Microsoft 보안 신뢰도 (2025)" }
    ],
    useCases: [
      "Capital One · Disney · Robinhood (평가 지연)",
      "Red Hat ROSA 참고 (immutable root FS)",
      "Tyler Technologies 가이드 복잡도 피드백"
    ]
  },
  34, TOTAL
);

// Slide 35: Theme 3
detailSlide(
  "PART 05 · THEME 03",
  "\"플랫폼 기본값으로서의 최적화\"",
  [
    "Zone-Aware Routing (CON19): 무코드 변경으로 same-AZ 33%→80% · cross-AZ 1~2¢/1~2ms 절감",
    "S3 Files 자동 bypass (CON21): <1MB 파일 FS 캐시, 대용량 terabytes/s S3 직접 read",
    "Spot ML 예측 (COR14): reflection → ML 전환, private pricing awareness 통합 예정",
    "Nitro 오프로드 (COR12): V6 contract flush 5일→5분 · V7 1.6T · V8 VPC 전체 오프로드",
    "LMI knob (SVL14): 5 튜닝 파라미터 — 자동화 도구 부재 → Compute Optimizer에 구축 추진",
    "비용 · 지연 · 유연성은 app 코드가 아니라 플랫폼 계층에서 해결"
  ],
  {
    stats: [
      { n: "33% → 80%", l: "ECS same-AZ 트래픽" },
      { n: "30min → 9min", l: "2TB 모델 로딩 (S5CMD)" },
      { n: "57~85%", l: "LMI OD 대비 할인" }
    ],
    useCases: [
      "Stripe · Epic: Interruptible ODCR 수년간",
      "Anthropic: Multi-VPC 프라이빗 솔루션",
      "Renre: 허리케인 가격산정 하루→4분"
    ]
  },
  35, TOTAL
);

// Slide 36: Theme 4 TFC meta
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 05 · THEME 04", "TFC 자체의 변화 (메타-테마)");

  const quadrants = [
    { t: "지식", d: "Playbook 자산화 — 5섹션 Contract 포맷\nKnowledge Vault + Endorsed Content buff", src: "Keynote · Siemens 7주→수 일", c: CORAL },
    { t: "역할", d: "Hands-on Builder + Agentic Steering + CDE\n200 서비스 중 core 70개 집중", src: "Special Edition · Shaun Nandi", c: NAVY },
    { t: "경계", d: "Cross-TFC 협업 — Analytics/Serverless shared resolver\nAIML ↔ Containers blending", src: "SVL23 (15 vs 200명) · CON17", c: TEAL },
    { t: "콘텐츠", d: "영상·스토리 + agent-crawlable 문서\n$9K → 18M views 사례", src: "COR13 · CON17 (KRO 크롤)", c: "6D2E46" }
  ];
  quadrants.forEach((q, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.55 + col * 6.3, y = 1.7 + row * 2.5;
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 6.1, h: 2.2, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.15, h: 2.2, fill: { color: q.c }, line: { color: q.c } });
    slide.addText(q.t, { x: x + 0.3, y: y + 0.15, w: 5.6, h: 0.55, fontFace: FONT_H, fontSize: 20, color: NAVY, bold: true, margin: 0 });
    slide.addText(q.d, { x: x + 0.3, y: y + 0.7, w: 5.6, h: 0.95, fontFace: FONT_B, fontSize: 12, color: DARK, margin: 0 });
    slide.addText(`Source — ${q.src}`, { x: x + 0.3, y: y + 1.72, w: 5.6, h: 0.4, fontFace: FONT_B, fontSize: 10, color: GRAY, italic: true, margin: 0 });
  });
  addFooter(slide, 47, TOTAL);
}

// =====================================================
// Part 6 — Our team initiatives
// =====================================================
sectionDivider("06", "WWSO GTM Container 팀 이니셔티브", "STC 방향성과의 정렬 · 글로벌 컨텐츠로의 연결");

// Slide 38: 4 initiatives summary
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 06 · OUR TEAM", "4대 이니셔티브 — 한 장 요약");

  const inits = [
    { t: "Engineering Playbook", d: "문서 → Playbook 자산화\nDocusaurus · 다국어 · 5섹션 포맷 내재화", src: "↳ Keynote · Siemens 패턴", c: CORAL },
    { t: "Agentic AI Platform on EKS", d: "MicroVM 격리 · LLM-D · KRO/ACK 멀티테넌시\nk8sagenticplatform 워크샵 APJ 확산", src: "↳ CON13 · CON14 · CON17 · CON18", c: NAVY },
    { t: "AIDLC + AgentOps", d: "spec-driven 라이프사이클 + 에이전트 관측성·평가·가드레일", src: "↳ CON22 Kiro · SVL20 AgentCore", c: TEAL },
    { t: "Global Content Contribution", d: "KubeCon Japan 부스 · aws-samples\n(GenAI Starter Kit · aidlcops Kiro/CC Skill)", src: "↳ COR13 · Special Edition · SVL20", c: "B85042" }
  ];
  inits.forEach((it, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.55 + col * 6.3, y = 1.7 + row * 2.45;
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 6.1, h: 2.15, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 6.1, h: 0.08, fill: { color: it.c }, line: { color: it.c } });
    slide.addText(`0${i + 1}`, { x: x + 0.25, y: y + 0.2, w: 0.8, h: 0.6, fontFace: FONT_H, fontSize: 26, color: it.c, bold: true, margin: 0 });
    slide.addText(it.t, { x: x + 1.05, y: y + 0.2, w: 4.9, h: 0.6, fontFace: FONT_H, fontSize: 18, color: NAVY, bold: true, margin: 0 });
    slide.addText(it.d, { x: x + 0.3, y: y + 0.85, w: 5.6, h: 0.85, fontFace: FONT_B, fontSize: 12, color: DARK, margin: 0 });
    slide.addText(it.src, { x: x + 0.3, y: y + 1.7, w: 5.6, h: 0.35, fontFace: FONT_B, fontSize: 10, color: GRAY, italic: true, margin: 0 });
  });
  addFooter(slide, 47, TOTAL);
}

// Slide 39: Engineering Playbook
detailSlide(
  "PART 06 · INITIATIVE 01",
  "Engineering Playbook — 문서에서 Playbook으로",
  [
    "위치: Documents/engineering-playbook — Docusaurus 기반 · i18n 지원",
    "STC Keynote의 5섹션 포맷(Trigger / Deep-dive / Data Points / References / Escalation) 내재화",
    "목적: 사내 노하우를 Super Agent가 참조 가능한 Endorsed Content로 승격 → \"buff\" 적용",
    "포함 컨텐츠: AWS·CNCF 리서치 문서, EKS 운영 베스트 프랙티스, AI/ML observability 가이드, EKS 기본 네임스페이스 복구 가이드",
    "Siemens 교훈 반영: \"문서 간 누락된 링크\"를 References 섹션으로 명시적 해소",
    "Bedrock Knowledge Base 인덱싱을 통해 사내 AI 지식 베이스로 동기화 가능"
  ],
  {
    stats: [
      { n: "Doc → Playbook", l: "Keynote 원칙 직접 적용" },
      { n: "5섹션 Contract", l: "Agent 실행 가능 포맷" },
      { n: "i18n", l: "다국어 동시 제공" }
    ],
    useCases: [
      "EKS 운영 이슈 Playbook (Trigger: 노드 상태 이상)",
      "AI/ML observability 가이드",
      "Kubernetes GPU 오케스트레이션 (AIML↔Containers 블렌딩)"
    ]
  },
  44, TOTAL,
  "AWS_Tech_Blog_Writer, eks-troubleshooting, eks-operation-best-practices 등 사내 repo 자산을 Docusaurus로 통합하는 방식. Endorsed Content로 TFC에 제출하면 Super Agent 답변 품질에 \"buff\" 적용. agent-crawlable 포맷으로 메타데이터/링크 구조화 — 이것이 Kiro 같은 code agent가 자동 소비할 때의 핵심."
);

// Slide 40: Agentic AI Platform + Workshop
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 06 · INITIATIVE 02", "Agentic AI Platform on EKS — 워크샵 기반 APJ 확산");

  // Workshop highlight box
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.6, w: W - 1.1, h: 1.35, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addText("워크샵: catalog.workshops.aws/k8sagenticplatform/en-US", {
    x: 0.75, y: 1.72, w: 12, h: 0.5, fontFace: FONT_H, fontSize: 19, color: WHITE, bold: true, margin: 0
  });
  slide.addText("우리 팀이 개발·배포한 공식 AWS Workshop — APJ 전역으로 확산 중 (글로벌 컨텐츠 공급)", {
    x: 0.75, y: 2.2, w: 12, h: 0.4, fontFace: FONT_B, fontSize: 13, color: ICE, margin: 0
  });
  slide.addText("MicroVM 격리 · LLM-D 분산 추론 · KRO/ACK 멀티테넌시 · EKS 네트워킹 — 4개 STC 세션 전체를 핸즈온으로", {
    x: 0.75, y: 2.55, w: 12, h: 0.35, fontFace: FONT_B, fontSize: 11, color: ICE, italic: true, margin: 0
  });

  slide.addText("STC 세션과의 직접 매핑", { x: 0.55, y: 3.15, w: 12, h: 0.35, fontFace: FONT_H, fontSize: 14, color: NAVY, bold: true, margin: 0 });

  const maps = [
    { s: "CON13", t: "AI Agent 샌드박스 → Kata + Cloud Hypervisor 모듈" },
    { s: "CON14", t: "LLM-D / vLLM / DRA → 분산 추론 모듈" },
    { s: "CON17", t: "KRO/ACK → SaaS 멀티테넌시 모듈" },
    { s: "CON18", t: "100K node 최적화 → 네트워킹 모듈" }
  ];
  maps.forEach((m, i) => {
    const y = 3.55 + i * 0.45;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: y + 0.1, w: 0.9, h: 0.3, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(m.s, { x: 0.55, y: y + 0.05, w: 0.9, h: 0.4, fontFace: FONT_H, fontSize: 12, color: WHITE, bold: true, align: "center", valign: "middle", margin: 0 });
    slide.addText(m.t, { x: 1.65, y, w: 11, h: 0.5, fontFace: FONT_B, fontSize: 13, color: DARK, valign: "middle", margin: 0 });
  });

  slide.addText("관련 repos: ai-on-eks · gen-ai-platform-on-amazon-eks · eks-genai-accelerator-from-llms-to-scalable-agent-systems · eks-gpu-operation-samples", {
    x: 0.55, y: 5.55, w: 12, h: 0.5, fontFace: FONT_B, fontSize: 11, color: GRAY, italic: true, margin: 0
  });
  slide.addText("확산 방향: APJ 전 리전 → 고객·파트너 대상 핸즈온 세션 → KubeCon/Summit 연계 데모", {
    x: 0.55, y: 6.05, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 13, color: TEAL, bold: true, margin: 0
  });

  slide.addNotes("k8sagenticplatform은 사내 첫 agentic AI workshop 중 하나로, STC에서 검증된 패턴(MicroVM, LLM-D, KRO, DRA)을 모두 핸즈온으로 제공. APJ 확산 = 한국·일본·싱가포르·인도 등에서 고객·파트너 세션에 활용. 글로벌 자산으로 승격 시 다른 리전 SA가 재사용 가능.");
  addFooter(slide, 47, TOTAL);
}

// Slide 41: AIDLC + AgentOps
detailSlide(
  "PART 06 · INITIATIVE 03",
  "AIDLC + AgentOps",
  [
    "AIDLC (AI Development Lifecycle): spec-driven 요구사항 → 설계 → 구현 → 검증",
    "AgentOps: 에이전트 관측성 · 평가 · 가드레일 운영 모델",
    "정렬: Keynote \"Playbook = Contract\" · CON22 Kiro spec-driven · SVL20 AgentCore · Special Edition agent 풀스택 스킬맵",
    "도구: Kiro Powers/Skills · Claude Code · MCP servers · Bedrock AgentCore",
    "vibe coding이 아닌 명세 기반 개발 — 대규모·반복 가능한 AI-native 공급 파이프라인",
    "관련 repos: aidlc-workflows · oh-my-aidlcops",
    "CON22 Transform for Containers와 보완: Transform이 자동 분석, AIDLC가 spec 작성·검증"
  ],
  {
    stats: [
      { n: "Spec-Driven", l: "vibe coding 대비 프로덕션 적합성" },
      { n: "27% / 73%", l: "Gartner: 실제 코딩 / 유지보수·배포·운영" },
      { n: "Kiro + MCP", l: "150M LoC HVPL 현대화 사례" }
    ],
    useCases: [
      "에이전트 배포 미션 표준 파이프라인",
      "Multi-repo 대규모 현대화 (CON22 + AIDLC)",
      "Agentic workflow QA (AgentOps 평가·가드레일)"
    ]
  },
  41, TOTAL
);

// Slide 42: Global Content Contribution
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 06 · INITIATIVE 04", "Global Content Contribution");

  slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.6, w: W - 1.1, h: 1.2, fill: { color: NAVY }, line: { color: NAVY } });
  slide.addText("KubeCon Japan 부스", { x: 0.75, y: 1.72, w: 12, h: 0.5, fontFace: FONT_H, fontSize: 20, color: WHITE, bold: true, margin: 0 });
  slide.addText("한국·일본 리전이 주도 — 글로벌 오디언스에 사내 사례·레퍼런스 공급", {
    x: 0.75, y: 2.2, w: 12, h: 0.55, fontFace: FONT_B, fontSize: 13, color: ICE, margin: 0
  });

  slide.addText("aws-samples 기여 — 두 개의 축", { x: 0.55, y: 3.0, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 15, color: NAVY, bold: true, margin: 0 });

  const repos = [
    { t: "sample-genai-on-eks-starter-kit", d: "GenAI on EKS 빠른 시작 키트\n예제 시나리오 · 컴포넌트 · CLI 메뉴\nCON14 LLM-D · CON17 KRO 연계", c: CORAL },
    { t: "aidlcops (aws-samples)", d: "Kiro · Claude Code Skill 형태 개발\nspec-driven 개발 경험 표준화\nSVL20 Kiro Powers 방향 정렬", c: TEAL }
  ];
  repos.forEach((r, i) => {
    const x = 0.55 + i * 6.3;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 3.5, w: 6.1, h: 2.7, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 3.5, w: 6.1, h: 0.08, fill: { color: r.c }, line: { color: r.c } });
    slide.addText(r.t, { x: x + 0.25, y: 3.65, w: 5.6, h: 0.5, fontFace: FONT_H, fontSize: 16, color: NAVY, bold: true, margin: 0 });
    slide.addText(r.d, { x: x + 0.25, y: 4.2, w: 5.6, h: 1.9, fontFace: FONT_B, fontSize: 12, color: DARK, margin: 0 });
  });

  slide.addText("\"콘텐츠가 이벤트를 대체한다\" — COR13 ($9K → 18M views 사례)", {
    x: 0.55, y: 6.35, w: W - 1.1, h: 0.4, fontFace: FONT_B, fontSize: 12, color: GRAY, italic: true, align: "center", margin: 0
  });
  slide.addText("글로벌 레퍼런스 축적 → adoption 최단 경로 · TFC Endorsed Content 후보", {
    x: 0.55, y: 6.7, w: W - 1.1, h: 0.4, fontFace: FONT_H, fontSize: 12, color: TEAL, bold: true, align: "center", margin: 0
  });
  addFooter(slide, 47, TOTAL);
}

// Slide 43: Call for Contributors
{
  const slide = pres.addSlide();
  slide.background = { color: NAVY };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: H, fill: { color: CORAL }, line: { color: CORAL } });

  slide.addText("CALL FOR", { x: 0.8, y: 0.7, w: 10, h: 0.5, fontFace: FONT_H, fontSize: 16, color: CORAL, bold: true, charSpacing: 8, margin: 0 });
  slide.addText("Contributors", { x: 0.8, y: 1.2, w: 12, h: 1.2, fontFace: FONT_H, fontSize: 52, color: WHITE, bold: true, margin: 0 });
  slide.addText("여러분의 도메인 지식을 글로벌 레퍼런스로 — 함께 기여할 엔지니어를 찾습니다", {
    x: 0.8, y: 2.3, w: 12, h: 0.5, fontFace: FONT_B, fontSize: 15, color: ICE, italic: true, margin: 0
  });

  const opps = [
    { t: "aidlcops Skill 개발", d: "Kiro / Claude Code Skill — 아이디어·PR 환영 (spec-driven 표준화)" },
    { t: "GenAI Starter Kit 확장", d: "sample-genai-on-eks-starter-kit 시나리오·컴포넌트 추가 (CON14/17 반영)" },
    { t: "Engineering Playbook 작성", d: "본인 도메인 1건을 5섹션 포맷으로 — TFC Endorsed Content 후보" },
    { t: "KubeCon Japan 부스 데모", d: "시연 시나리오·Q&A·스토리 콘텐츠 기여" },
    { t: "k8sagenticplatform 워크샵", d: "APJ 확산 지원 — 모듈 추가·번역·현장 운영" },
    { t: "사내 Super Agent 연동", d: "Bedrock KB에 Playbook 인덱싱 — 사내 AI 지식 베이스 구축" }
  ];
  opps.forEach((o, i) => {
    const y = 3.0 + i * 0.6;
    slide.addShape(pres.shapes.OVAL, { x: 0.9, y: y + 0.1, w: 0.3, h: 0.3, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText("✓", { x: 0.9, y: y + 0.08, w: 0.3, h: 0.33, fontFace: FONT_H, fontSize: 14, color: WHITE, bold: true, align: "center", valign: "middle", margin: 0 });
    slide.addText(o.t, { x: 1.35, y, w: 4.6, h: 0.55, fontFace: FONT_H, fontSize: 15, color: WHITE, bold: true, valign: "middle", margin: 0 });
    slide.addText(o.d, { x: 6.0, y, w: 7.0, h: 0.55, fontFace: FONT_B, fontSize: 12, color: ICE, valign: "middle", margin: 0 });
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: 0.8, y: H - 1.0, w: 0.6, h: 0.08, fill: { color: CORAL }, line: { color: CORAL } });
  slide.addText("사내 지식 → 글로벌 레퍼런스 → TFC Endorsed Content (Super Agent buff 적용)", {
    x: 0.8, y: H - 0.85, w: 12, h: 0.4, fontFace: FONT_B, fontSize: 13, color: ICE, margin: 0
  });
}

// Slide 44: Wrap-up 3 messages
{
  const slide = pres.addSlide();
  slide.background = { color: WHITE };
  addHeader(slide, "PART 07 · WRAP-UP", "3가지 메시지로 정리");

  const msgs = [
    { n: "01", t: "STC 2026의 방향", d: "AI-Native · Secure-by-Default · 플랫폼 기본값 최적화 · Playbook 자산화 (Super Agent + Endorsed Content buff)" },
    { n: "02", t: "우리 팀의 정렬", d: "Engineering Playbook · Agentic AI Platform (k8sagenticplatform 워크샵 APJ 확산) · AIDLC+AgentOps · Global Content" },
    { n: "03", t: "Call for Contributors", d: "도메인 지식을 글로벌 레퍼런스·TFC Endorsed Content로 승격시킬 동료 모집 (Skill · Workshop · Playbook · 부스)" }
  ];
  msgs.forEach((m, i) => {
    const y = 1.7 + i * 1.65;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: W - 1.1, h: 1.45, fill: { color: SOFT }, line: { color: ICE } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 0.15, h: 1.45, fill: { color: CORAL }, line: { color: CORAL } });
    slide.addText(m.n, { x: 0.85, y: y + 0.2, w: 1.2, h: 1.05, fontFace: FONT_H, fontSize: 42, color: NAVY, bold: true, margin: 0 });
    slide.addText(m.t, { x: 2.2, y: y + 0.2, w: 10, h: 0.5, fontFace: FONT_H, fontSize: 20, color: NAVY, bold: true, margin: 0 });
    slide.addText(m.d, { x: 2.2, y: y + 0.75, w: 10, h: 0.7, fontFace: FONT_B, fontSize: 13, color: DARK, margin: 0 });
  });
  addFooter(slide, 47, TOTAL);
}

// Slide 45: References + Q&A closer
{
  const slide = pres.addSlide();
  slide.background = { color: NAVY };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: H, fill: { color: CORAL }, line: { color: CORAL } });

  slide.addText("Thank You", { x: 0.8, y: 1.2, w: 12, h: 1.0, fontFace: FONT_H, fontSize: 54, color: WHITE, bold: true, margin: 0 });
  slide.addText("Q & A", { x: 0.8, y: 2.3, w: 12, h: 0.8, fontFace: FONT_H, fontSize: 34, color: CORAL, bold: true, margin: 0 });

  slide.addShape(pres.shapes.LINE, { x: 0.8, y: 3.5, w: 4, h: 0, line: { color: ICE, width: 1 } });

  slide.addText("참고 자료 · 링크", { x: 0.8, y: 3.7, w: 12, h: 0.4, fontFace: FONT_H, fontSize: 14, color: CORAL, bold: true, charSpacing: 4, margin: 0 });
  const refs = [
    "원본 세션 노트: /Users/yjeong/Documents/STC_recap/",
    "Engineering Playbook: Documents/engineering-playbook",
    "k8sagenticplatform 워크샵: catalog.workshops.aws/k8sagenticplatform/en-US",
    "aws-samples: sample-genai-on-eks-starter-kit · aidlcops",
    "관련 repos: ai-on-eks · gen-ai-platform-on-amazon-eks · eks-genai-accelerator · aidlc-workflows · oh-my-aidlcops"
  ];
  refs.forEach((r, i) => {
    slide.addText(r, { x: 0.8, y: 4.15 + i * 0.38, w: 12.2, h: 0.35, fontFace: FONT_B, fontSize: 12, color: ICE, margin: 0 });
  });

  slide.addText("보충: ECS GPU 지원 — STC 2026 17개 세션 전체에서 명시 언급 없음 (CON14 분산 추론은 EKS 기반, CON19 ECS 로드맵에도 GPU 항목 없음)", {
    x: 0.8, y: H - 1.0, w: 12, h: 0.7, fontFace: FONT_B, fontSize: 10, color: ICE, italic: true, margin: 0
  });
}

pres.writeFile({ fileName: "/Users/yjeong/Documents/STC_recap/STC2026-Recap.pptx" })
  .then(f => console.log("Written:", f));
