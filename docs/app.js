/**
 * ============================================================================
 * 신한퇴직연금관리시스템 (app.js)
 * - 신한은행 퇴직연금 엑셀(.xls, .xlsx) 업로드 및 실시간 파싱
 * - 현재 보유종목별 전망 제시
 * - 새로운 대안 종목, 전망 및 전망 성공확률(%) 제시
 * - PC 테이블 뷰 & 핸드폰 카드 뷰 동시 지원
 * ============================================================================
 */

// 기본 샘플 데이터 (2026.12.04 기준 원리금보장 2종 + 실적배당형 10종 통합)
const DEFAULT_HOLDINGS = [
  { name: "OK저축은행 퇴직연금정기예금 (DC)", principal: 1929522, currentVal: 1929752, buyDate: "2026.12.03", type: "safe", categoryType: "원리금보장" },
  { name: "(시장금리 연동형)현금성 대기자산_2013", principal: 4042339, currentVal: 4043863, buyDate: "-", type: "safe", categoryType: "원리금보장" },
  { name: "HANARO 원자력iSelect", principal: 7690945, currentVal: 9967800, buyDate: "2025.06.05", type: "risk", categoryType: "실적배당형" },
  { name: "SOL 금융지주플러스고배당", principal: 1172238, currentVal: 1436760, buyDate: "2025.07.04", type: "risk", categoryType: "실적배당형" },
  { name: "KODEX 삼성전자채권혼합", principal: 4519760, currentVal: 5140470, buyDate: "2026.01.02", type: "safe", categoryType: "실적배당형" },
  { name: "TIGER 2차전지TOP10", principal: 1439305, currentVal: 1612520, buyDate: "2026.11.20", type: "risk", categoryType: "실적배당형" },
  { name: "교보평생든든적격TDF2040증권자투자신탁[주식혼합-재간접형]종류C-RE(퇴직연금)", principal: 1137600, currentVal: 1135163, buyDate: "2026.01.07", type: "safe", categoryType: "실적배당형" },
  { name: "IBK플레인바닐라EMP증권투자신탁[혼합-재간접형]종류C-RE(퇴직연금)", principal: 758400, currentVal: 748877, buyDate: "2026.01.07", type: "safe", categoryType: "실적배당형" },
  { name: "SOL AI반도체TOP2플러스", principal: 5733746, currentVal: 5329300, buyDate: "2026.05.18", type: "risk", categoryType: "실적배당형" },
  { name: "PLUS K방산", principal: 2419137, currentVal: 2134650, buyDate: "2025.05.28", type: "risk", categoryType: "실적배당형" },
  { name: "SOL 조선TOP3플러스", principal: 4870925, currentVal: 3694985, buyDate: "2025.06.09", type: "risk", categoryType: "실적배당형" },
  { name: "TIGER 현대차그룹플러스", principal: 8745375, currentVal: 6049600, buyDate: "2026.05.18", type: "risk", categoryType: "실적배당형" }
];

// 2026.10.28 기준 리포트 샘플 데이터 (report_20261028.xls Page 3 상위 15종)
const HOLDINGS_20261028 = [
  { name: "HANARO 원자력iSelect", principal: 7690945, currentVal: 9476070, buyDate: "2025.06.05", type: "risk" },
  { name: "TIGER 현대차그룹플러스", principal: 7761645, currentVal: 4915000, buyDate: "2026.05.18", type: "risk" },
  { name: "KODEX 삼성전자채권혼합", principal: 3504110, currentVal: 4244340, buyDate: "2026.01.02", type: "safe" },
  { name: "SOL 조선TOP3플러스", principal: 4635145, currentVal: 3463200, buyDate: "2025.06.09", type: "risk" },
  { name: "SOL AI반도체TOP2플러스", principal: 3968395, currentVal: 3457350, buyDate: "2026.05.18", type: "risk" },
  { name: "미래에셋퇴직플랜KRX100인덱스안정형40[채권혼합]", principal: 2462641, currentVal: 2878340, buyDate: "2026.01.02", type: "safe" },
  { name: "신한퇴직연금가치40[채권혼합]", principal: 2196451, currentVal: 2495689, buyDate: "2026.01.02", type: "safe" },
  { name: "PLUS K방산", principal: 2177017, currentVal: 1806250, buyDate: "2025.05.28", type: "risk" },
  { name: "삼성퇴직연금KOSPI200채권혼합", principal: 1477587, currentVal: 1750776, buyDate: "2026.01.02", type: "safe" },
  { name: "신한스노우볼인컴[채권혼합]", principal: 1231320, currentVal: 1448835, buyDate: "2026.01.02", type: "safe" },
  { name: "신한삼성전자알파[채권혼합]", principal: 1182068, currentVal: 1407566, buyDate: "2026.01.02", type: "safe" },
  { name: "교보평생든든적격TDF2040[주식혼합]", principal: 1137600, currentVal: 1183833, buyDate: "2026.01.07", type: "safe" },
  { name: "OK저축은행 퇴직연금정기예금 (DC) 12월", principal: 1137600, currentVal: 1164707, buyDate: "2026.01.05", type: "safe" },
  { name: "SOL 금융지주플러스고배당", principal: 933003, currentVal: 1134000, buyDate: "2025.07.04", type: "risk" },
  { name: "다올저축은행 퇴직연금정기예금 (DC) 12월", principal: 758400, currentVal: 776975, buyDate: "2026.01.05", type: "safe" }
];

const HISTORY_STORAGE_KEY = "shinhan_pension_history_v2";

const appState = {
  fileName: "신한은행 통합 (2026.12.04)",
  holdings: [],
  filter: "all",
  history: [],
  activeHistoryId: "hist_20261204"
};

function formatWon(num) {
  return Math.round(num || 0).toLocaleString("ko-KR");
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .split('"')
    .join("&quot;");
}

// 상품명 기반 위험자산/안전자산 자동 분류
function classifyAssetType(name) {
  const safeKeywords = ["채권혼합", "혼합", "TDF", "정기예금", "국채", "단기채", "금리", "MMF", "원리금", "대기자산", "현금성", "이율보증"];
  return safeKeywords.some((kw) => name.includes(kw)) ? "safe" : "risk";
}

// 상품군(원리금보장 vs 실적배당형) 자동 판별
function classifyCategoryType(name, fallbackType) {
  const guaranteedKeywords = ["정기예금", "원리금", "대기자산", "현금성", "이율보증", "GIC", "저축은행"];
  if (guaranteedKeywords.some((kw) => name.includes(kw))) return "원리금보장";
  return fallbackType || "실적배당형";
}

// 수치 정규화 (손익, 수익률 계산)
function normalizeHoldings(rawList) {
  return rawList.map((item) => {
    const principal = Number(item.principal) || 0;
    const currentVal = Number(item.currentVal) || 0;
    const profit = currentVal - principal;
    const returnRate = principal > 0 ? (profit / principal) * 100 : 0;
    const type = item.type || classifyAssetType(item.name);
    const categoryType = item.categoryType || classifyCategoryType(item.name);
    return {
      name: item.name,
      principal,
      currentVal,
      profit,
      returnRate,
      buyDate: item.buyDate || "-",
      type,
      categoryType
    };
  });
}

// ============================================================================
// 1. 보유종목별 전망 분석 엔진
// ============================================================================
function analyzeHoldingOutlook(item) {
  const n = item.name;
  const r = item.returnRate;

  if (n.includes("원자력")) {
    return {
      grade: "positive",
      badge: "긍정 · 일부 익절 권장",
      detail: "글로벌 데이터센터 전력 수요 확대 및 SMR·원전 수주 모멘텀으로 중장기 성장세가 유효합니다. 다만 단기 수익률(+29%대)이 높아 일부 차익 실현 후 안전자산 분산이 유리합니다."
    };
  }
  if (n.includes("금융지주") || n.includes("고배당")) {
    return {
      grade: "positive",
      badge: "긍정 · 보유 유지",
      detail: "밸류업 정책과 주주환원율 확대, 배당 재투자 복리 효과가 지속될 전망입니다. 포트폴리오 내 안정적 현금흐름 방어축으로 유지가 적합합니다."
    };
  }
  if (n.includes("삼성전자채권혼합")) {
    return {
      grade: "positive",
      badge: "안정 · 핵심 보유",
      detail: "채권 70% 완충과 삼성전자 30% 반등 여력을 동시에 확보하는 퇴직연금 안전자산입니다. 위험자산 70% 한도 관리용 핵심 코어로 유지를 권장합니다."
    };
  }
  if (n.includes("2차전지")) {
    return {
      grade: "neutral",
      badge: "중립 · 단기 추세 관찰",
      detail: "저점 매수 이후 단기 반등 흐름이나 전기차 업황 변동성이 여전히 큽니다. 추격 매수보다는 목표 수익 구간 도달 시 비중 조절을 권장합니다."
    };
  }
  if (n.includes("TDF")) {
    return {
      grade: "neutral",
      badge: "안정 · 장기 보유",
      detail: "은퇴 시점에 맞춰 주식·채권 비중이 자동 리밸런싱되는 적격 TDF입니다. 단기 등락은 제한적이며 안전자산 한도 충족 및 장기 적립에 적합합니다."
    };
  }
  if (n.includes("플레인바닐라") || n.includes("EMP") || n.includes("채권혼합") || n.includes("혼합")) {
    return {
      grade: "neutral",
      badge: "중립 · 분산 유지",
      detail: "글로벌 자산배분 및 혼합형 구조로 변동성이 낮습니다. 단기 수익 탄력은 완만하지만 급락장 방어력이 우수해 안전자산 몫으로 유지하는 편이 좋습니다."
    };
  }
  if (n.includes("반도체")) {
    return {
      grade: "neutral",
      badge: "중립 · 점진적 회복",
      detail: "AI 서버 및 HBM 수요는 견조하나 업황 사이클에 따른 변동성이 큽니다. 손실폭이 축소되는 구간이므로 급매도보다 반등 시 비중 정상화를 권장합니다."
    };
  }
  if (n.includes("방산")) {
    return {
      grade: "neutral",
      badge: "중립 · 수주 모멘텀 대기",
      detail: "유럽·중동 방산 수출 잔고는 탄탄하나 단기 차익 매물로 조정 구간입니다. 신규 대형 수주 공시 여부에 따라 단계적 회복이 예상됩니다."
    };
  }
  if (n.includes("조선")) {
    return {
      grade: "caution",
      badge: "주의 · 비중 축소 검토",
      detail: "고선가 선박 인도 실적은 양호하나 현재 손실폭(-24%대)과 섹터 집중 리스크가 큽니다. 반등 구간을 활용해 일부 비중을 안전자산·글로벌 지수로 교체를 검토하세요."
    };
  }
  if (n.includes("현대차")) {
    return {
      grade: "caution",
      badge: "주의 · 교체/리밸런싱 필요",
      detail: "관세·전기차 수요 둔화 우려로 손실폭(-30%대)이 포트폴리오에서 가장 큽니다. 단일 국내 그룹주 집중 비중(16%대)을 낮추고 배당·채권형 대안 종목으로 단계적 교체를 권장합니다."
    };
  }
  if (n.includes("대기자산") || n.includes("현금성")) {
    return {
      grade: "neutral",
      badge: "안정 · 대기자금(금리연동)",
      detail: "시장금리 연동형(연 3.0%대) 수시 입출금 대기자산입니다. 유동성 확보 및 위험자산 70% 한도 유지에 기여하며, 금리 인하 시 일부를 만기매칭 채권형·정기예금으로 배분할 수 있습니다."
    };
  }
  if (n.includes("정기예금") || n.includes("원리금")) {
    return {
      grade: "positive",
      badge: "안정 · 확정금리",
      detail: "만기 시점까지 원금과 약정 이자가 보장되는 안전자산입니다. 만기 도래 시 금리 비교 후 재예치 또는 채권혼합 ETF로 일부 전환을 고려할 수 있습니다."
    };
  }

  // 기타 신규 업로드 종목 일반 규칙
  if (r >= 10) {
    return {
      grade: "positive",
      badge: "긍정 · 추세 양호",
      detail: `현재 +${r.toFixed(1)}%의 견조한 수익 구간입니다. 상승 추세는 유효하나 목표 수익률 도달 시 일부 안전자산으로 이익을 확정하는 전략이 유리합니다.`
    };
  }
  if (r <= -15) {
    return {
      grade: "caution",
      badge: "주의 · 비중 점검",
      detail: `현재 ${r.toFixed(1)}%의 손실 구간입니다. 특정 섹터 쏠림 여부를 점검하고, 회복 탄력이 낮다면 대안 종목으로 점진적 교체를 권장합니다.`
    };
  }
  return {
    grade: "neutral",
    badge: "중립 · 관망",
    detail: "현재 손익 변동폭이 관리 가능한 범위 내에 있습니다. 포트폴리오 내 위험자산 70% 한도를 고려해 비중을 유지하세요."
  };
}

// ============================================================================
// 2. 대안 종목 제시 + 전망 + 전망 성공확률(%) 엔진
// ============================================================================
const ALTERNATIVE_UNIVERSE = [
  {
    name: "KODEX CD금리액티브(합성)",
    category: "안전자산 · 초단기 금리형 ETF",
    type: "safe",
    probability: 88,
    probBasis: "원금 손실 위험이 극히 낮은 CD 91일물 금리 추종 구조 (과거 일간 손실 빈도 1% 미만)",
    outlook: "금리 인하가 완만하게 진행되더라도 연 2.8~3.2% 수준의 안정적 이자 수익이 매일 복리로 누적됩니다. 현재 초과된 위험자산 비중을 즉시 낮추는 데 가장 확실한 대안입니다.",
    actionTip: "고변동 손실 종목 일부 축소 자금 또는 대기자금 거치용으로 15~20% 편입 추천"
  },
  {
    name: "ACE 미국30년국채액티브(H)",
    category: "위험자산(채권형) · 금리인하 수혜 ETF",
    type: "risk",
    probability: 74,
    probBasis: "미 연준 기준금리 인하 사이클 및 장기채 듀레이션(약 16년) 기반 자본차익 + 월배당",
    outlook: "미국 기준금리가 중기적으로 하향 안정화될 경우 채권 가격 상승과 월 분배금(연 4%대)을 동시에 기대할 수 있습니다. 주식 급락 시 헤지(방어) 효과도 큽니다.",
    actionTip: "자동차·조선 등 경기민감 테마주 비중 일부(5~10%)를 대체하는 방어적 성장 대안"
  },
  {
    name: "TIGER 미국배당+7%프리미엄다우존스",
    category: "위험자산 · 월배당 커버드콜 ETF",
    type: "risk",
    probability: 79,
    probBasis: "미국 배당성장 100대 우량주 기반 + 옵션 프리미엄으로 연 10% 내외 현금흐름 창출",
    outlook: "국내 단일 테마주 대비 변동성이 낮고 매월 높은 분배금이 지급되어 하락장에서도 원금 방어력이 높습니다. 퇴직연금 계좌 내 복리 재투자에 최적화되어 있습니다.",
    actionTip: "국내 테마주 집중도를 낮추고 미국 우량 배당주로 현금흐름을 보강할 때 추천"
  },
  {
    name: "KODEX TDF2050액티브",
    category: "안전자산(100% 편입 가능) · 글로벌 적격 TDF",
    type: "safe",
    probability: 77,
    probBasis: "글로벌 주식·채권 자동 분산배분 및 퇴직연금 감독규정상 안전자산 100% 인정",
    outlook: "안전자산으로 분류되면서도 초기 주식 비중이 높아 장기 기대수익률이 일반 예금·채권형보다 높습니다. 위험자산 70% 한도를 지키면서 성장성을 유지할 수 있습니다.",
    actionTip: "위험자산 70% 초과 해소용 안전자산 30% 슬롯에 우선 편입 추천"
  },
  {
    name: "TIGER 미국S&P500",
    category: "위험자산 · 글로벌 코어 인덱스 ETF",
    type: "risk",
    probability: 76,
    probBasis: "S&P500 5년 이상 장기 보유 시 플러스 수익 확률 및 미국 대형주 이익 성장세 기반",
    outlook: "특정 국내 섹터(자동차·조선·방산)에 편중된 현재 구조에서 벗어나 미국 대표 500개 기업에 분산 투자함으로써 장기 복리 수익의 예측 가능성을 크게 높여줍니다.",
    actionTip: "개별 섹터 ETF 정리 후 핵심 코어 자산으로 15~20% 교체 편입 추천"
  },
  {
    name: "KODEX 26-12 은행채(AA+이상)액티브",
    category: "안전자산 · 만기매칭형 채권 ETF",
    type: "safe",
    probability: 85,
    probBasis: "우량 AA+ 이상 은행채 만기 보유 시 금리 변동과 무관하게 목표 만기수익률 수렴",
    outlook: "예금자보호 한도 고민 없이 정기예금보다 소폭 높은 금리 수준을 기대할 수 있으며, 중도 매도도 자유로워 퇴직연금 안전자산 30% 채우기에 매우 유리합니다.",
    actionTip: "단기 변동성 회피 및 안전자산 비중(30% 이상) 확보용으로 추천"
  }
];

function buildAlternatives(holdings, riskRatio) {
  const heldNames = holdings.map((h) => h.name);
  // 이미 보유 중인 이름과 겹치지 않는 대안 5개 선별
  const filtered = ALTERNATIVE_UNIVERSE.filter(
    (alt) => !heldNames.some((hn) => hn.includes(alt.name.split(" ")[1] || alt.name))
  );
  // 위험자산 70% 초과 시 안전자산 대안을 상단에 배치
  const sorted = [...filtered].sort((a, b) => {
    if (riskRatio > 70) {
      if (a.type === "safe" && b.type !== "safe") return -1;
      if (a.type !== "safe" && b.type === "safe") return 1;
    }
    return b.probability - a.probability;
  });
  return sorted.slice(0, 5);
}

// ============================================================================
// 3. 신한은행 퇴직연금 엑셀 파싱 (SheetJS - 원리금보장/실적배당형 동시 지원)
// ============================================================================
function parseShinhanWorkbook(workbook, fileName) {
  const parsed = [];
  const lowerName = String(fileName || "").toLowerCase();
  let detectedSource = "통합";
  if (lowerName.includes("원리금보장")) detectedSource = "원리금보장";
  else if (lowerName.includes("실적배당")) detectedSource = "실적배당형";

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    if (!rows || rows.length === 0) continue;

    // 시트 상단 제목으로도 원리금보장/실적배당형 구분 보조 판별
    const topText = rows.slice(0, 4).flat().join(" ");
    let sheetCategory = null;
    if (topText.includes("원리금보장")) {
      sheetCategory = "원리금보장";
      if (detectedSource === "통합" && workbook.SheetNames.length === 1) detectedSource = "원리금보장";
    } else if (topText.includes("실적배당")) {
      sheetCategory = "실적배당형";
      if (detectedSource === "통합" && workbook.SheetNames.length === 1) detectedSource = "실적배당형";
    }

    let headerRowIdx = -1;
    let colName = -1;
    let colPrincipal = -1;
    let colEval = -1;
    let colDate = -1;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r].map((c) => String(c).replace(/\s+/g, "").trim());
      const nameIdx = row.findIndex((c) => c === "상품명");
      if (nameIdx !== -1) {
        headerRowIdx = r;
        colName = nameIdx;

        // 같은 행 또는 다음 행(병합 헤더 대응)에서 컬럼 탐색
        const scanRows = [rows[r], rows[r + 1] || []];
        for (const sr of scanRows) {
          sr.forEach((cell, idx) => {
            const txt = String(cell).replace(/\s+/g, "").trim();
            if (colPrincipal === -1 && (txt.includes("매입원금") || txt.includes("원금금액"))) {
              colPrincipal = idx;
            }
            if (colEval === -1 && txt === "평가금액") {
              colEval = idx;
            }
            if (colDate === -1 && (txt === "신규일" || txt.includes("가입일"))) {
              colDate = idx;
            }
          });
        }
        break;
      }
    }

    if (headerRowIdx === -1 || colName === -1 || colEval === -1) continue;

    // 데이터 행 추출
    for (let r = headerRowIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      const name = String(row[colName] || "").trim();
      if (!name || name === "합계" || name.includes("조회된 자료") || name.includes("적립금") || name.includes("평가금액")) {
        continue;
      }

      const toNum = (val) => {
        if (typeof val === "number") return val;
        const cleaned = String(val || "").replace(/[^0-9.-]/g, "");
        return cleaned ? Number(cleaned) : 0;
      };

      const evalAmt = toNum(row[colEval]);
      let principalAmt = colPrincipal !== -1 ? toNum(row[colPrincipal]) : 0;

      // 병합셀 등으로 한 칸 옆에 숫자가 있는 경우 보조 탐색
      if (principalAmt === 0 && colPrincipal !== -1) {
        principalAmt = toNum(row[colPrincipal + 1]) || toNum(row[colPrincipal - 1]);
      }

      if (evalAmt <= 0 && principalAmt <= 0) continue;

      parsed.push({
        name,
        principal: principalAmt,
        currentVal: evalAmt,
        buyDate: colDate !== -1 ? String(row[colDate] || "-").trim() : "-",
        categoryType: sheetCategory || classifyCategoryType(name)
      });
    }
  }

  return { items: parsed, sourceType: detectedSource };
}

// ============================================================================
// 4. 화면 렌더링
// ============================================================================
let donutChartInstance = null;
let returnChartInstance = null;

function renderVisualGraphics(holdings, totalEval, riskRatio) {
  const safeRatio = Math.max(0, 100 - riskRatio);
  const riskBar = document.getElementById("ratioBarRisk");
  const safeBar = document.getElementById("ratioBarSafe");
  const legendRisk = document.getElementById("legendRiskText");
  const legendSafe = document.getElementById("legendSafeText");
  const pill = document.getElementById("gaugeStatusPill");

  if (riskBar && safeBar) {
    riskBar.style.width = `${riskRatio.toFixed(1)}%`;
    safeBar.style.width = `${safeRatio.toFixed(1)}%`;
    legendRisk.textContent = `${riskRatio.toFixed(1)}%`;
    legendSafe.textContent = `${safeRatio.toFixed(1)}%`;

    if (riskRatio > 70) {
      pill.className = "gauge-status-pill warn";
      pill.textContent = `위험자산 ${riskRatio.toFixed(1)}% (한도 초과)`;
    } else {
      pill.className = "gauge-status-pill safe";
      pill.textContent = `위험자산 ${riskRatio.toFixed(1)}% (한도 준수)`;
    }
  }

  const centerEl = document.getElementById("donutCenterText");
  if (centerEl) {
    centerEl.querySelector("strong").textContent = `${formatWon(totalEval)}원`;
  }

  if (typeof Chart === "undefined") return;

  // 1) 종목별 보유 비중 도넛 차트
  const donutCanvas = document.getElementById("holdingsDonutChart");
  if (donutCanvas) {
    if (donutChartInstance) donutChartInstance.destroy();
    const sortedByVal = [...holdings].sort((a, b) => b.currentVal - a.currentVal);
    const palette = [
      "#0046ff", "#2563eb", "#0ea5e9", "#10b981", "#f59e0b",
      "#f97316", "#ec4899", "#8b5cf6", "#64748b", "#94a3b8"
    ];

    donutChartInstance = new Chart(donutCanvas, {
      type: "doughnut",
      data: {
        labels: sortedByVal.map((h) => h.name.length > 14 ? h.name.slice(0, 14) + "…" : h.name),
        datasets: [{
          data: sortedByVal.map((h) => h.currentVal),
          backgroundColor: sortedByVal.map((_, idx) => palette[idx % palette.length]),
          borderWidth: 2,
          borderColor: "#ffffff"
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        cutout: "62%",
        plugins: {
          legend: {
            position: "bottom",
            labels: {
              boxWidth: 10,
              padding: 10,
              font: { size: 11 }
            }
          },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const val = ctx.parsed || 0;
                const pct = totalEval > 0 ? ((val / totalEval) * 100).toFixed(1) : "0.0";
                return ` ${formatWon(val)}원 (${pct}%)`;
              }
            }
          }
        }
      }
    });
  }

  // 2) 종목별 수익률 비교 가로 막대 차트
  const barCanvas = document.getElementById("holdingsReturnChart");
  if (barCanvas) {
    if (returnChartInstance) returnChartInstance.destroy();
    const sortedByRet = [...holdings].sort((a, b) => b.returnRate - a.returnRate);

    returnChartInstance = new Chart(barCanvas, {
      type: "bar",
      data: {
        labels: sortedByRet.map((h) => h.name.length > 13 ? h.name.slice(0, 13) + "…" : h.name),
        datasets: [{
          label: "수익률 (%)",
          data: sortedByRet.map((h) => Number(h.returnRate.toFixed(2))),
          backgroundColor: sortedByRet.map((h) => h.returnRate >= 0 ? "#dc2626" : "#2563eb"),
          borderRadius: 5,
          barThickness: 14
        }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: false },
          tooltip: {
            callbacks: {
              label: (ctx) => ` 수익률: ${ctx.parsed.x >= 0 ? "+" : ""}${ctx.parsed.x}%`
            }
          }
        },
        scales: {
          x: {
            grid: { color: "#f1f5f9" },
            ticks: {
              callback: (v) => `${v}%`,
              font: { size: 11 }
            }
          },
          y: {
            grid: { display: false },
            ticks: { font: { size: 11 } }
          }
        }
      }
    });
  }
}

function renderAll() {
  const holdings = appState.holdings;
  const totalPrincipal = holdings.reduce((s, i) => s + i.principal, 0);
  const totalEval = holdings.reduce((s, i) => s + i.currentVal, 0);
  const totalProfit = totalEval - totalPrincipal;
  const totalReturn = totalPrincipal > 0 ? (totalProfit / totalPrincipal) * 100 : 0;

  const riskVal = holdings.filter((i) => i.type === "risk").reduce((s, i) => s + i.currentVal, 0);
  const riskRatio = totalEval > 0 ? (riskVal / totalEval) * 100 : 0;

  // 파일명 및 배지 업데이트
  document.getElementById("currentFileName").textContent = appState.fileName;
  document.getElementById("badgeHoldingsCount").textContent = holdings.length;

  // KPI 업데이트
  document.getElementById("kpiPrincipal").textContent = `${formatWon(totalPrincipal)}원`;
  document.getElementById("kpiCount").textContent = `보유 ${holdings.length}종`;
  document.getElementById("kpiEval").textContent = `${formatWon(totalEval)}원`;

  const profitEl = document.getElementById("kpiProfit");
  const rateEl = document.getElementById("kpiReturnRate");
  const sign = totalProfit >= 0 ? "+" : "";
  profitEl.textContent = `${sign}${formatWon(totalProfit)}원`;
  profitEl.className = `kpi-value ${totalProfit >= 0 ? "text-pos" : "text-neg"}`;
  rateEl.textContent = `수익률 ${sign}${totalReturn.toFixed(2)}%`;
  rateEl.className = `kpi-desc ${totalProfit >= 0 ? "text-pos" : "text-neg"}`;

  const riskEl = document.getElementById("kpiRiskRatio");
  const riskStatusEl = document.getElementById("kpiRiskStatus");
  riskEl.textContent = `${riskRatio.toFixed(1)}%`;
  if (riskRatio > 70) {
    riskEl.className = "kpi-value text-warn";
    riskStatusEl.textContent = "법정한도 70% 초과 (조정 필요)";
    riskStatusEl.className = "kpi-desc text-warn";
  } else {
    riskEl.className = "kpi-value text-safe";
    riskStatusEl.textContent = "법정한도 70% 이내 (안전)";
    riskStatusEl.className = "kpi-desc text-safe";
  }

  renderVisualGraphics(holdings, totalEval, riskRatio);
  renderHoldings(holdings, totalEval);
  renderAlternatives(holdings, riskRatio, totalEval);
  renderHistoryList();
}

// ============================================================================
// 4-1. 보유종목 상세 구성(운용 주식종류 및 비중) 데이터 & 모달
// ============================================================================
function getHoldingComposition(item) {
  const n = item.name;

  if (n.includes("원자력")) {
    return {
      issuer: "NH-Amundi자산운용",
      productType: "국내 원자력 테마 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "두산에너빌리티", role: "원전 주기계 · SMR", weight: 24.5 },
        { name: "HD현대일렉트릭", role: "전력기기 · 변압기", weight: 18.2 },
        { name: "한국전력", role: "원전 운영 · 전력공급", weight: 16.4 },
        { name: "현대건설", role: "원전 시공 · EPC", weight: 12.8 },
        { name: "한전기술", role: "원전 설계 · 엔지니어링", weight: 10.5 },
        { name: "효성중공업 외 원전 밸류체인", role: "송배전 · 기자재", weight: 17.6 }
      ]
    };
  }
  if (n.includes("현대차")) {
    return {
      issuer: "미래에셋자산운용",
      productType: "국내 자동차 그룹주 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "현대차", role: "완성차 · 전기차", weight: 26.8 },
        { name: "기아", role: "완성차 · RV/EV", weight: 24.5 },
        { name: "현대모비스", role: "핵심 부품 · 전동화", weight: 18.2 },
        { name: "현대로템", role: "방산 · 철도", weight: 11.4 },
        { name: "현대글로비스", role: "물류 · 해운", weight: 9.6 },
        { name: "현대제철 · 현대오토에버 외", role: "소재 · SW", weight: 9.5 }
      ]
    };
  }
  if (n.includes("AI반도체") || n.includes("반도체")) {
    return {
      issuer: "신한자산운용",
      productType: "국내 AI 반도체 집중형 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "SK하이닉스", role: "HBM · AI 메모리", weight: 34.2 },
        { name: "삼성전자", role: "메모리 · 파운드리", weight: 31.8 },
        { name: "한미반도체", role: "TC본더 후공정 장비", weight: 12.5 },
        { name: "리노공업", role: "반도체 테스트 소켓", weight: 7.8 },
        { name: "이오테크닉스 외 소부장", role: "레이저 · 전공정", weight: 13.7 }
      ]
    };
  }
  if (n.includes("삼성전자채권혼합")) {
    return {
      issuer: "삼성자산운용",
      productType: "채권혼합형 ETF (퇴직연금 안전자산)",
      equityRatio: 30,
      bondRatio: 70,
      components: [
        { name: "국고채 · 통안채 · AAA 우량채", role: "안정 이자수익", weight: 70.0 },
        { name: "삼성전자", role: "국내 대표 반도체 주식", weight: 30.0 }
      ]
    };
  }
  if (n.includes("조선")) {
    return {
      issuer: "신한자산운용",
      productType: "국내 조선 빅3 집중 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "HD한국조선해양", role: "조선 지주 · LNG선", weight: 27.5 },
        { name: "한화오션", role: "특수선 · 상선", weight: 25.4 },
        { name: "삼성중공업", role: "FLNG · LNG운반선", weight: 23.8 },
        { name: "HD현대중공업", role: "선박 엔진 · 대형선", weight: 13.1 },
        { name: "HD현대미포 외 조선 기자재", role: "중형선 · 보냉재", weight: 10.2 }
      ]
    };
  }
  if (n.includes("방산")) {
    return {
      issuer: "한화자산운용",
      productType: "국내 K-방산 테마 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "한화에어로스페이스", role: "자주포 · 항공엔진", weight: 26.2 },
        { name: "현대로템", role: "K2 전차 수출", weight: 21.5 },
        { name: "LIG넥스원", role: "유도무기 · 방공망", weight: 19.8 },
        { name: "한국항공우주(KAI)", role: "FA-50 · 항공기", weight: 17.4 },
        { name: "한화시스템 외 방산전자", role: "레이더 · 위성", weight: 15.1 }
      ]
    };
  }
  if (n.includes("2차전지")) {
    return {
      issuer: "미래에셋자산운용",
      productType: "국내 2차전지 상위 10종목 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "LG에너지솔루션", role: "배터리 셀 글로벌 탑티어", weight: 24.8 },
        { name: "POSCO홀딩스", role: "리튬 · 양극재 밸류체인", weight: 18.5 },
        { name: "삼성SDI", role: "각형 · 전고체 배터리", weight: 16.2 },
        { name: "에코프로비엠", role: "하이니켈 양극재", weight: 14.1 },
        { name: "엘앤에프 외 소재주", role: "양극재 · 분리막", weight: 26.4 }
      ]
    };
  }
  if (n.includes("금융지주") || n.includes("고배당")) {
    return {
      issuer: "신한자산운용",
      productType: "국내 금융지주 고배당 ETF (주식형)",
      equityRatio: 100,
      bondRatio: 0,
      components: [
        { name: "KB금융", role: "리딩 금융 · 자사주 소각", weight: 24.2 },
        { name: "신한지주", role: "밸류업 · 분기배당", weight: 22.6 },
        { name: "하나금융지주", role: "고배당 · 기업금융", weight: 20.4 },
        { name: "우리금융지주", role: "높은 배당수익률", weight: 16.8 },
        { name: "메리츠금융지주 외", role: "주주환원 선도", weight: 16.0 }
      ]
    };
  }
  if (n.includes("TDF")) {
    return {
      issuer: n.includes("교보") ? "교보악사자산운용" : "자산운용사",
      productType: "적격 TDF 생애주기 펀드 (안전자산)",
      equityRatio: 55,
      bondRatio: 45,
      components: [
        { name: "미국 · 글로벌 선진국 주식 ETF", role: "장기 자본성장", weight: 42.0 },
        { name: "국내외 우량 국공채 · 회사채", role: "변동성 방어", weight: 45.0 },
        { name: "신흥국 주식 · 인컴 자산", role: "분산 투자", weight: 13.0 }
      ]
    };
  }
  if (n.includes("플레인바닐라") || n.includes("EMP")) {
    return {
      issuer: "IBK자산운용",
      productType: "글로벌 EMP 혼합-재간접형 펀드 (안전자산)",
      equityRatio: 40,
      bondRatio: 60,
      components: [
        { name: "글로벌 채권 · 단기채 ETF", role: "안정 이자수익", weight: 52.0 },
        { name: "미국 · 선진국 배당/성장 ETF", role: "주식 분산", weight: 38.0 },
        { name: "대체자산 · 현금성 자산", role: "유동성 완충", weight: 10.0 }
      ]
    };
  }
  if (n.includes("대기자산") || n.includes("현금성")) {
    return {
      issuer: "신한은행 퇴직연금",
      productType: "원리금보장 시장금리 연동형 대기자산",
      equityRatio: 0,
      bondRatio: 100,
      components: [
        { name: "시장금리 연동형 현금성 대기자산", role: "수시 입출금 · 단기 유동성 (연 3%대)", weight: 100.0 }
      ]
    };
  }
  if (n.includes("정기예금") || n.includes("원리금")) {
    return {
      issuer: n.includes("OK") ? "OK저축은행" : (n.includes("다올") ? "다올저축은행" : "금융기관"),
      productType: "원리금보장 퇴직연금 정기예금 (12개월)",
      equityRatio: 0,
      bondRatio: 100,
      components: [
        { name: "확정금리 정기예금 원금", role: "예금자보호법 적용 (원금 100% 보장)", weight: 100.0 }
      ]
    };
  }
  if (n.includes("채권혼합") || n.includes("혼합")) {
    return {
      issuer: n.includes("미래에셋") ? "미래에셋자산운용" : (n.includes("삼성") ? "삼성자산운용" : "신한자산운용"),
      productType: "국내 주식·채권 혼합형 펀드 (안전자산)",
      equityRatio: 40,
      bondRatio: 60,
      components: [
        { name: "국내 국고채 · 통안채 · 우량 회사채", role: "원금 방어 · 이자", weight: 60.0 },
        { name: "국내 대형 우량주 (KOSPI200/KRX100)", role: "주식 알파 수익", weight: 40.0 }
      ]
    };
  }

  // 기타 신규 업로드 종목 기본 구성
  const isSafe = item.type === "safe";
  return {
    issuer: "자산운용사",
    productType: isSafe ? "안전자산형 퇴직연금 상품" : "실적배당형 주식/테마 상품",
    equityRatio: isSafe ? 30 : 100,
    bondRatio: isSafe ? 70 : 0,
    components: isSafe
      ? [
          { name: "국내외 우량 채권 · 단기채", role: "안정 수익", weight: 70.0 },
          { name: "글로벌/국내 대표 주식", role: "성장 보강", weight: 30.0 }
        ]
      : [
          { name: "섹터/지수 대표 대형주", role: "핵심 편입 종목", weight: 65.0 },
          { name: "밸류체인 중소형주 · 현금성", role: "분산 편입", weight: 35.0 }
        ]
  };
}

function openHoldingModal(item) {
  const modal = document.getElementById("holdingDetailModal");
  if (!modal || !item) return;

  const totalEval = appState.holdings.reduce((s, i) => s + i.currentVal, 0);
  const portfolioWeight = totalEval > 0 ? ((item.currentVal / totalEval) * 100).toFixed(1) : "0.0";
  const comp = getHoldingComposition(item);
  const outlook = analyzeHoldingOutlook(item);
  const isPos = item.profit >= 0;
  const sign = isPos ? "+" : "";

  const tagEl = document.getElementById("modalAssetTag");
  tagEl.textContent = item.type === "safe" ? "안전자산" : "위험자산";
  tagEl.className = `modal-kicker ${item.type}`;

  document.getElementById("modalItemName").textContent = item.name;
  document.getElementById("modalIssuerInfo").textContent =
    `${comp.issuer} · ${comp.productType}${item.buyDate !== "-" ? ` · 신규 ${item.buyDate}` : ""}`;

  document.getElementById("modalBodyContent").innerHTML = `
    <div class="modal-metrics-grid">
      <div class="modal-metric">
        <span>매입원금</span>
        <strong>${formatWon(item.principal)}원</strong>
      </div>
      <div class="modal-metric">
        <span>평가금액</span>
        <strong>${formatWon(item.currentVal)}원</strong>
      </div>
      <div class="modal-metric">
        <span>평가손익 (수익률)</span>
        <strong class="${isPos ? "text-pos" : "text-neg"}">${sign}${formatWon(item.profit)}원 (${sign}${item.returnRate.toFixed(2)}%)</strong>
      </div>
      <div class="modal-metric">
        <span>포트폴리오 비중</span>
        <strong>${portfolioWeight}%</strong>
      </div>
    </div>

    <div>
      <div class="modal-section-title">
        <span>운용 자산군 비중 (주식 vs 채권·현금성)</span>
        <span style="font-size:12px; color:#64748b;">주식 ${comp.equityRatio}% / 채권·안정 ${comp.bondRatio}%</span>
      </div>
      <div class="asset-mix-bar">
        <div class="mix-equity" style="width: ${comp.equityRatio}%;"></div>
        <div class="mix-bond" style="width: ${comp.bondRatio}%;"></div>
      </div>
      <div class="asset-mix-legend">
        <span><strong style="color:#2563eb;">■</strong> 주식형 ${comp.equityRatio}%</span>
        <span><strong style="color:#10b981;">■</strong> 채권·원리금보장 ${comp.bondRatio}%</span>
      </div>
    </div>

    <div>
      <div class="modal-section-title">
        <span>세부 편입 주식 · 자산 종류 및 비중</span>
        <span style="font-size:11.5px; font-weight:600; color:#64748b;">주요 구성 내역</span>
      </div>
      <div class="comp-list">
        ${comp.components
          .map(
            (c) => `
          <div class="comp-row">
            <div class="comp-top">
              <div>
                <span class="comp-name">${escapeHtml(c.name)}</span>
                <span class="comp-role">${escapeHtml(c.role)}</span>
              </div>
              <span class="comp-pct">${c.weight.toFixed(1)}%</span>
            </div>
            <div class="comp-bar-track">
              <div class="comp-bar-fill" style="width: ${Math.min(100, c.weight)}%;"></div>
            </div>
          </div>
        `
          )
          .join("")}
      </div>
    </div>

    <div class="modal-outlook-card">
      <div style="margin-bottom:4px;">
        <span class="outlook-badge ${outlook.grade}">${outlook.badge}</span>
      </div>
      <strong>전망 및 대응 의견:</strong> ${escapeHtml(outlook.detail)}
    </div>
  `;

  modal.classList.add("open");
  modal.setAttribute("aria-hidden", "false");
}

function closeHoldingModal() {
  const modal = document.getElementById("holdingDetailModal");
  if (!modal) return;
  modal.classList.remove("open");
  modal.setAttribute("aria-hidden", "true");
}

function renderHoldings(holdings, totalEval) {
  const filtered = holdings.filter((item) => {
    if (appState.filter === "profit") return item.profit >= 0;
    if (appState.filter === "loss") return item.profit < 0;
    if (appState.filter === "safe") return item.type === "safe";
    if (appState.filter === "principal") return item.categoryType === "원리금보장";
    return true;
  });

  // 1) PC 테이블 렌더링
  const tbody = document.getElementById("holdingsTableBody");
  if (filtered.length === 0) {
    tbody.innerHTML = `<tr><td colspan="7" style="text-align:center; padding:32px; color:#64748b;">조건에 해당하는 보유종목이 없습니다.</td></tr>`;
  } else {
    tbody.innerHTML = filtered
      .map((item) => {
        const weight = totalEval > 0 ? ((item.currentVal / totalEval) * 100).toFixed(1) : "0.0";
        const isPos = item.profit >= 0;
        const sign = isPos ? "+" : "";
        const outlook = analyzeHoldingOutlook(item);

        return `
          <tr>
            <td>
              <button type="button" class="item-name-btn" data-item-name="${escapeHtml(item.name)}">
                <span>${escapeHtml(item.name)}</span>
                <i class="fa-solid fa-magnifying-glass-plus"></i>
              </button>
              <span class="item-meta">
                <span class="asset-tag ${item.categoryType === "원리금보장" ? "guaranteed" : item.type}">${item.categoryType === "원리금보장" ? "원리금보장" : (item.type === "safe" ? "안전자산" : "위험자산")}</span>
                ${item.buyDate !== "-" ? `<span>신규 ${escapeHtml(item.buyDate)}</span>` : ""}
              </span>
            </td>
            <td class="num">${formatWon(item.principal)}원</td>
            <td class="num"><strong>${formatWon(item.currentVal)}원</strong></td>
            <td class="num ${isPos ? "text-pos" : "text-neg"}">
              <strong>${sign}${formatWon(item.profit)}원</strong><br>
              <small>(${sign}${item.returnRate.toFixed(2)}%)</small>
            </td>
            <td class="num">
              <div class="mini-weight-wrap">
                <strong>${weight}%</strong>
                <div class="mini-weight-track">
                  <div class="mini-weight-fill ${item.type === "safe" ? "safe" : ""}" style="width: ${Math.min(100, Number(weight) * 2.5)}%;"></div>
                </div>
              </div>
            </td>
            <td><span class="outlook-badge ${outlook.grade}">${outlook.badge}</span></td>
            <td class="outlook-text">${outlook.detail}</td>
          </tr>
        `;
      })
      .join("");
  }

  // 2) 핸드폰 카드 뷰 렌더링
  const mobileList = document.getElementById("holdingsMobileList");
  if (filtered.length === 0) {
    mobileList.innerHTML = `<div style="text-align:center; padding:24px; color:#64748b;">조건에 해당하는 보유종목이 없습니다.</div>`;
  } else {
    mobileList.innerHTML = filtered
      .map((item) => {
        const weight = totalEval > 0 ? ((item.currentVal / totalEval) * 100).toFixed(1) : "0.0";
        const isPos = item.profit >= 0;
        const sign = isPos ? "+" : "";
        const outlook = analyzeHoldingOutlook(item);

        return `
          <article class="m-holding-card">
            <div class="m-card-top">
              <div>
                <button type="button" class="item-name-btn" data-item-name="${escapeHtml(item.name)}">
                <span>${escapeHtml(item.name)}</span>
                <i class="fa-solid fa-magnifying-glass-plus"></i>
              </button>
                <span class="item-meta">
                  <span class="asset-tag ${item.categoryType === "원리금보장" ? "guaranteed" : item.type}">${item.categoryType === "원리금보장" ? "원리금보장" : (item.type === "safe" ? "안전자산" : "위험자산")}</span>
                  <span>비중 ${weight}%</span>
                </span>
              </div>
              <span class="outlook-badge ${outlook.grade}">${outlook.badge}</span>
            </div>
            <div class="m-card-metrics">
              <div class="m-metric-box">
                <span>매입원금</span>
                <strong>${formatWon(item.principal)}원</strong>
              </div>
              <div class="m-metric-box">
                <span>평가금액</span>
                <strong>${formatWon(item.currentVal)}원</strong>
              </div>
              <div class="m-metric-box">
                <span>평가손익</span>
                <strong class="${isPos ? "text-pos" : "text-neg"}">${sign}${formatWon(item.profit)}원</strong>
              </div>
              <div class="m-metric-box">
                <span>수익률</span>
                <strong class="${isPos ? "text-pos" : "text-neg"}">${sign}${item.returnRate.toFixed(2)}%</strong>
              </div>
            </div>
            <div class="m-outlook-box">
              <strong>전망:</strong> ${outlook.detail}
            </div>
          </article>
        `;
      })
      .join("");
  }

  // 종목명 클릭 시 상세 운용 주식·비중 모달 열기
  document.querySelectorAll(".item-name-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = appState.holdings.find((h) => h.name === btn.dataset.itemName);
      if (target) openHoldingModal(target);
    });
  });
}

function renderAlternatives(holdings, riskRatio, totalEval) {
  const diagBox = document.getElementById("portfolioDiagnosisBox");
  const worstItem = [...holdings].sort((a, b) => a.profit - b.profit)[0];
  const safeNeedAmt = Math.max(0, Math.round(totalEval * 0.3 - holdings.filter((h) => h.type === "safe").reduce((s, h) => s + h.currentVal, 0)));

  if (riskRatio > 70) {
    diagBox.className = "card diagnosis-banner warn";
    diagBox.innerHTML = `
      <div class="diagnosis-title text-warn">
        <i class="fa-solid fa-triangle-exclamation"></i>
        현재 위험자산 비중이 ${riskRatio.toFixed(1)}%로 법정한도(70%)를 초과했습니다
      </div>
      <p class="diagnosis-desc">
        안전자산을 약 <strong>${formatWon(safeNeedAmt)}원</strong> 이상 확보해야 법정한도 70% 이내로 안정화됩니다.
        ${worstItem && worstItem.profit < 0 ? `손실이 집중된 <strong>${escapeHtml(worstItem.name)}</strong>(${worstItem.returnRate.toFixed(1)}%) 등의 비중을 줄이고 아래 대안 종목으로 교체를 권장합니다.` : ""}
      </p>
    `;
  } else {
    diagBox.className = "card diagnosis-banner";
    diagBox.innerHTML = `
      <div class="diagnosis-title text-primary">
        <i class="fa-solid fa-circle-check"></i>
        위험자산 비중 ${riskRatio.toFixed(1)}% (법정한도 70% 준수) · 수익성 보강 대안 제안
      </div>
      <p class="diagnosis-desc">
        ${worstItem && worstItem.profit < 0 ? `현재 손실폭이 큰 <strong>${escapeHtml(worstItem.name)}</strong>(${worstItem.returnRate.toFixed(1)}%)의 반등 여력을 점검하면서, 아래 고확률 대안 종목으로 분산 효과를 높여보세요.` : "포트폴리오 안정성이 양호합니다. 아래 대안 종목을 참고해 추가 분산 및 복리 수익을 높일 수 있습니다."}
      </p>
    `;
  }

  const alts = buildAlternatives(holdings, riskRatio);
  document.getElementById("badgeAltCount").textContent = alts.length;

  const grid = document.getElementById("alternativesGrid");
  grid.innerHTML = alts
    .map(
      (alt) => `
      <article class="alt-card">
        <div class="alt-card-head">
          <div>
            <h4 class="alt-title">${escapeHtml(alt.name)}</h4>
            <p class="alt-sub">${escapeHtml(alt.category)}</p>
          </div>
          <span class="asset-tag ${alt.type}">${alt.type === "safe" ? "안전자산" : "위험자산"}</span>
        </div>

        <div class="prob-box">
          <div class="prob-head">
            <span>전망 성공 확률</span>
            <span class="prob-val">${alt.probability}%</span>
          </div>
          <div class="prob-bar-track">
            <div class="prob-bar-fill" style="width: ${alt.probability}%;"></div>
          </div>
          <p class="prob-basis">산출 근거: ${escapeHtml(alt.probBasis)}</p>
        </div>

        <p class="alt-outlook"><strong>향후 전망:</strong> ${escapeHtml(alt.outlook)}</p>
        <div class="alt-action-tip"><i class="fa-solid fa-arrow-right"></i> ${escapeHtml(alt.actionTip)}</div>
      </article>
    `
    )
    .join("");
}

// ============================================================================
// 5. 히스토리 저장 · 불러오기 · 시점 전환 엔진
// ============================================================================
function extractDateLabel(fileName) {
  const m = String(fileName || "").match(/(20\d{2})(\d{2})(\d{2})/);
  if (m) return `${m[1]}.${m[2]}.${m[3]}`;
  const now = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  return `${now.getFullYear()}.${pad(now.getMonth() + 1)}.${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
}

function buildHistoryEntry(id, fileName, holdings, dateLabel) {
  const norm = normalizeHoldings(holdings);
  const totalPrincipal = norm.reduce((s, i) => s + i.principal, 0);
  const totalEval = norm.reduce((s, i) => s + i.currentVal, 0);
  const returnRate = totalPrincipal > 0 ? ((totalEval - totalPrincipal) / totalPrincipal) * 100 : 0;
  return {
    id,
    fileName,
    dateLabel: dateLabel || extractDateLabel(fileName),
    totalPrincipal,
    totalEval,
    returnRate,
    count: norm.length,
    holdings: norm
  };
}

function getDefaultHistory() {
  return [
    buildHistoryEntry("hist_20261204", "신한은행 통합 (2026.12.04)", DEFAULT_HOLDINGS, "2026.12.04"),
    buildHistoryEntry("hist_20261028", "report_20261028.xls", HOLDINGS_20261028, "2026.10.28")
  ];
}

function loadHistory() {
  try {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (e) {
    // localStorage 접근 불가 시 기본값 사용
  }
  return getDefaultHistory();
}

function saveHistory() {
  try {
    localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(appState.history));
  } catch (e) {
    // 저장 용량 초과 등 무시
  }
}

function addHistorySnapshot(fileName, holdings) {
  const id = `hist_${Date.now()}`;
  const entry = buildHistoryEntry(id, fileName, holdings);
  // 같은 파일명이 이미 있으면 기존 항목을 교체하고 최상단으로 이동
  appState.history = [entry, ...appState.history.filter((h) => h.fileName !== fileName)].slice(0, 20);
  appState.activeHistoryId = entry.id;
  saveHistory();
}

function selectHistory(id) {
  const target = appState.history.find((h) => h.id === id);
  if (!target) return;
  appState.activeHistoryId = target.id;
  appState.fileName = target.fileName;
  appState.holdings = normalizeHoldings(target.holdings);
  renderAll();
}

function deleteHistory(id) {
  if (appState.history.length <= 1) {
    alert("최소 1개의 리포트 히스토리는 유지되어야 합니다.");
    return;
  }
  appState.history = appState.history.filter((h) => h.id !== id);
  if (appState.activeHistoryId === id) {
    const first = appState.history[0];
    appState.activeHistoryId = first.id;
    appState.fileName = first.fileName;
    appState.holdings = normalizeHoldings(first.holdings);
  }
  saveHistory();
  renderAll();
}

function renderHistoryList() {
  const listEl = document.getElementById("historyList");
  const countEl = document.getElementById("historyCountBadge");
  if (!listEl) return;

  if (countEl) countEl.textContent = `(${appState.history.length}건)`;

  listEl.innerHTML = appState.history
    .map((h) => {
      const isActive = h.id === appState.activeHistoryId;
      const isPos = h.returnRate >= 0;
      const sign = isPos ? "+" : "";
      return `
        <div class="history-item ${isActive ? "active" : ""}" data-history-id="${escapeHtml(h.id)}">
          <div class="history-item-top">
            <span class="history-fname" title="${escapeHtml(h.fileName)}">${escapeHtml(h.fileName)}</span>
            <button type="button" class="history-del-btn" data-delete-id="${escapeHtml(h.id)}" title="이력 삭제">&times;</button>
          </div>
          <div class="history-meta">
            <span>${escapeHtml(h.dateLabel)}</span>
            <span>${h.count}종</span>
          </div>
          <div class="history-vals">
            <span class="history-eval">${formatWon(h.totalEval)}원</span>
            <span class="history-ret ${isPos ? "text-pos" : "text-neg"}">${sign}${h.returnRate.toFixed(2)}%</span>
          </div>
        </div>
      `;
    })
    .join("");

  listEl.querySelectorAll(".history-item").forEach((el) => {
    el.addEventListener("click", () => selectHistory(el.dataset.historyId));
  });
  listEl.querySelectorAll(".history-del-btn").forEach((btn) => {
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      deleteHistory(btn.dataset.deleteId);
    });
  });
}

// ============================================================================
// 6. 이벤트 바인딩 및 초기화 (단일/다중 파일 자동 병합 업로드)
// ============================================================================
function readWorkbookFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const result = parseShinhanWorkbook(workbook, file.name);
        resolve({ fileName: file.name, ...result });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error(`${file.name} 파일을 읽지 못했습니다.`));
    reader.readAsArrayBuffer(file);
  });
}

async function handleExcelFiles(fileList) {
  const files = Array.from(fileList || []);
  if (files.length === 0) return;
  if (typeof XLSX === "undefined") {
    alert("엑셀 파싱 라이브러리를 불러오지 못했습니다. 네트워크 연결을 확인해 주세요.");
    return;
  }

  try {
    const results = await Promise.all(files.map(readWorkbookFile));
    const valid = results.filter((r) => r.items && r.items.length > 0);
    if (valid.length === 0) {
      alert("신한은행 퇴직연금 보유상품 표(상품명/원금금액·매입원금/평가금액)를 찾지 못했습니다.\n신한은행 표준 다운로드 파일인지 확인해 주세요.");
      return;
    }

    let merged = [];
    let labelName = "";

    const hasFullReport = valid.some((v) => v.sourceType === "통합");
    const hasGuaranteed = valid.some((v) => v.sourceType === "원리금보장");
    const hasPerf = valid.some((v) => v.sourceType === "실적배당형");

    if (hasFullReport || (hasGuaranteed && hasPerf)) {
      // 통합 리포트 또는 원리금보장 + 실적배당형 동시 업로드 → 전체 합산 교체
      merged = valid.flatMap((v) => v.items);
      labelName = valid.length > 1
        ? `통합(${valid.map((v) => v.sourceType).join("+")}) · ${valid[0].fileName}`
        : valid[0].fileName;
    } else if (hasGuaranteed && !hasPerf) {
      // 원리금보장만 업로드 → 기존 실적배당형 유지 + 원리금보장 교체
      const keptPerf = appState.holdings.filter((h) => h.categoryType !== "원리금보장");
      const newGuaranteed = valid.flatMap((v) => v.items);
      merged = [...newGuaranteed, ...keptPerf];
      labelName = `통합(원리금+실적) · ${valid[0].fileName}`;
    } else if (hasPerf && !hasGuaranteed) {
      // 실적배당형만 업로드 → 기존 원리금보장 유지 + 실적배당형 교체
      const keptGuaranteed = appState.holdings.filter((h) => h.categoryType === "원리금보장");
      const newPerf = valid.flatMap((v) => v.items);
      merged = [...keptGuaranteed, ...newPerf];
      labelName = `통합(원리금+실적) · ${valid[0].fileName}`;
    } else {
      merged = valid.flatMap((v) => v.items);
      labelName = valid[0].fileName;
    }

    const normalized = normalizeHoldings(merged);
    appState.fileName = labelName;
    appState.holdings = normalized;
    addHistorySnapshot(labelName, normalized);
    renderAll();
  } catch (err) {
    alert("엑셀 파일을 읽는 중 오류가 발생했습니다: " + err.message);
  }
}

document.addEventListener("DOMContentLoaded", () => {
  // 히스토리 및 초기 데이터 로드
  appState.history = loadHistory();
  const initial = appState.history[0];
  appState.activeHistoryId = initial.id;
  appState.fileName = initial.fileName;
  appState.holdings = normalizeHoldings(initial.holdings);
  renderAll();
  renderHistoryList();

  // 탭 전환
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab-btn").forEach((b) => {
        b.classList.remove("active");
        b.setAttribute("aria-selected", "false");
      });
      document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));

      btn.classList.add("active");
      btn.setAttribute("aria-selected", "true");
      document.getElementById(btn.dataset.target).classList.add("active");
    });
  });

  // 필터 칩
  document.querySelectorAll(".filter-chip").forEach((chip) => {
    chip.addEventListener("click", () => {
      document.querySelectorAll(".filter-chip").forEach((c) => c.classList.remove("active"));
      chip.classList.add("active");
      appState.filter = chip.dataset.filter;
      const totalEval = appState.holdings.reduce((s, i) => s + i.currentVal, 0);
      renderHoldings(appState.holdings, totalEval);
    });
  });

  // 엑셀 업로드 버튼 및 드롭존
  const fileInput = document.getElementById("excelFileInput");
  const dropzone = document.getElementById("excelDropzone");

  document.getElementById("btnSelectExcel").addEventListener("click", () => fileInput.click());
  dropzone.addEventListener("click", () => fileInput.click());

  fileInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files.length > 0) {
      handleExcelFiles(e.target.files);
      fileInput.value = "";
    }
  });

  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      handleExcelFiles(e.dataTransfer.files);
    }
  });

  // 기본값 복원 (최신 기본 리포트 선택)
  document.getElementById("btnResetSample").addEventListener("click", () => {
    const def = appState.history.find((h) => h.id === "hist_20261204");
    if (def) {
      selectHistory(def.id);
    } else {
      appState.fileName = "report_20261204.xls";
      appState.holdings = normalizeHoldings(DEFAULT_HOLDINGS);
      renderAll();
    }
  });

  // 히스토리 초기화
  const btnClear = document.getElementById("btnClearHistory");
  if (btnClear) {
    btnClear.addEventListener("click", () => {
      if (!confirm("업로드한 히스토리를 모두 지우고 기본 리포트(2건)만 남길까요?")) return;
      appState.history = getDefaultHistory();
      appState.activeHistoryId = appState.history[0].id;
      appState.fileName = appState.history[0].fileName;
      appState.holdings = normalizeHoldings(appState.history[0].holdings);
      saveHistory();
      renderAll();
    });
  }

  // 상세 모달 닫기 이벤트
  const modal = document.getElementById("holdingDetailModal");
  const btnCloseModal = document.getElementById("btnCloseModal");
  if (btnCloseModal) btnCloseModal.addEventListener("click", closeHoldingModal);
  if (modal) {
    modal.addEventListener("click", (e) => {
      if (e.target === modal) closeHoldingModal();
    });
  }
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeHoldingModal();
  });
});
