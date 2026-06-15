import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import Markdown from 'react-markdown';
import { 
  LayoutDashboard, 
  PlusCircle, 
  Car, 
  TrendingUp, 
  Clock, 
  PiggyBank, 
  Wallet, 
  AlertCircle, 
  ChevronRight, 
  Trash2, 
  Download, 
  Play, 
  CheckCircle,
  FileSpreadsheet,
  BrainCircuit,
  Loader2
} from 'lucide-react';

// ═══════════════════════════════════════════════
// 재무 진단을 위한 데이터 타입 정의
// ═══════════════════════════════════════════════
interface Transaction {
  date: string;
  desc: string;
  amount: number;
  debit: number;
  credit: number;
  cat: string;
  type: string;
  cardCompany?: string;
  detail?: string;
  splitId?: string;
  splitTotal?: number;
}

interface MonthRecord {
  month: string;
  income: number;
  loan: number;
  pension: number;
  insurance: number;
  utilities: number;
  bankItems: Transaction[];
  cardItems: Transaction[];
  items: Transaction[]; // 하위호환용
}

// 카테고리 정의와 스타일
const CAT_LABEL: Record<string, string> = {
  income: '급여·소득',
  other_income: '기타입금·환불',
  loan: '대출원리금요금', pension: '연금저축', insurance: '보험료',
  utilities: '공과금·통신', travel: '여행·레저', food: '식음료', transport: '교통·주유',
  leisure: '문화·구독', market: '마트·쇼핑', beauty: '뷰티', medical: '의료', edu: '교육', 
  exclude: '소비제외 (자산이동/대출상환·실행)', etc: '기타'
};

const CAT_COLOR: Record<string, string> = {
  income: '#00C48C',
  other_income: '#10B981',
  loan: '#378ADD', pension: '#378ADD', insurance: '#F0B429',
  utilities: '#F0B429', travel: '#00D4FF', food: '#F0B429', transport: '#8BA3BC',
  leisure: '#7F77DD', market: '#00C48C', beauty: '#D4537E', medical: '#1D9E75', edu: '#E89D3A', 
  exclude: '#9CA3AF', etc: '#4A6080'
};

const STORE_KEY = 'cfm_v3';

// 적요 기반 분류 정적 룰
const RULES: Record<string, string[]> = {
  income: ['급여', '월급', '상여', '보너스', '인센티브', '성과급', '임금', '연봉', '알바', '수입', '이체받음', '쿠팡파트너스', '이자수입', '배당', '배당금'],
  other_income: ['환불', '반환', '환급', '해제', '해지', '나머지', '반환금', '환불금', '환급금', '캐시백', '정산금', '현금피드백', '토스머니', '카카오페이입금', '주택금융공사'],
  exclude: ['대출상환', '원금상환', '중도상환', '대출실행', '신규대출', '원금상환금', '상환', '기금상환', '예적금이자', '예금가입', '적금가입', '펀드가입', '주식매수', '주식매도', '자산이동', '잔액조정', '자금조정', '소비제외'],
  loan: ['대출', '원리금', '주택담보', '모기지', '전세대출', '아파트대출', '부동산대출', '신용대출', '디딤돌', '버팀목', '마이너스통장', '대출이자'],
  pension: ['연금', '퇴직연금', 'irp', '개인연금', '연금저축', 'dc', 'db', '청약', '주택청약', '저축금', '펀드', '적금'],
  insurance: ['보험', '생명보험', '화재보험', '자동차보험', '실손', '암보험', '종신', '교보', '삼성생명', '한화생명', '흥국', '신한라이프', '국민건강', '건강보험', '국민연금', '고용보험', '산재보험'],
  utilities: ['전기', '가스', '수도', '관리비', '아파트관리', '인터넷', '통신', 'kt', 'skt', 'lg유플', 'lgu+', 'sk텔레콤', '카카오모바일', '도시가스', '한전', '알뜰폰', '정수기', '세무', '렌탈', '인터넷비', '티브이', 'tv요금'],
  travel: ['항공', '대한항공', '아시아나', '제주항공', '에어', '호텔', '숙박', '여행', '리조트', '에어비앤비', '펜션', '모텔', '투어', '환전', '외화', '환율', '유로', '달러', '엔화', '트래블', '면세', '글램핑', '해외결제', '아고다', '야놀자', '여기어때', '익스피디아', '부킹닷컴', '트립닷컴', '호텔스컴바인', '마이리얼트립', '클룩', 'agoda', 'expedia', 'booking', 'hotelscombined', 'klook', 'airbnb', '게스트하우스', '콘도', '유스호스텔', '캠핑장'],
  food: ['스타벅스', '카페', '베이커리', '빵', '식당', '밥', '도시락', '배달', '요기요', '배민', '쿠팡이츠', '맥도날드', '버거킹', 'kfc', '롯데리아', '서브웨이', '피자', '치킨', '한식', '중식', '일식', '이자카야', '삼겹', '고기', '술집', '포차', '편의점음식', '디저트', '투썸', '이디야', '컴포즈', '빽다방', '메가커피', '설빙', '구내식당', '식권', '김밥', '엽떡', '신전떡볶이', '마라탕', '보쌈', '족발', '중국집', '돈까스', '스시', '한우', '갈비', '짝태', '노가리', '먹태', '황태', '술값', '맥주', '소주', '호프', '비어', '투다리', '할맥', '역전할머니', '크라운호프', '봉구비어', '용구비어', '포장마차', '주점', '주막', '포차시대', '짝태시대', '꼬치', '야키토리', '곱창', '막창', '대창', '해장국', '국밥', '설렁탕', '부대찌개', '감자탕', '양꼬치', '샤브샤브', '커피', '원두', '로스터리', '커피숍', '커피전문점', '음료수', '식자재', '식료품', '식재료', '정육', '청과', '야채', '채소', '수산물', '농산물', '반찬', '밀키트', '정육점', '수산', '과일가게'],
  transport: ['주유소', 'gs칼텍스', '현대오일', 's-oil', 'sk에너지', '주유', 'ktx', 'srt', '기차', '고속버스', '버스', '지하철', '택시', '카카오택시', '우티', '렌터카', '톨게이트', '하이패스', '주차', '쏘카', '그린카', '따릉이', '대리운전', '티맵', '세차', '정비', '공영주차장'],
  leisure: ['cgv', '메가박스', '롯데시네마', '영화', '넷플릭스', '유튜브', '왓챠', '웨이브', '티빙', '디즈니', '애플tv', '스포티파이', '멜론', '지니', '콘서트', '공연', '뮤지컬', '헬스', '피트니스', 'pt', '요가', '필라테스', '골프', '스크린', '수영', '볼링', '넷플', '유튜브프리미엄', '밀리의서재', '네이버플러스', '쿠팡와우', '클라이밍', '테니스', '스포티비', '노래방', 'pc방', '티켓링크', '인터파크티켓', '어플구독', '앱구독', 'sns이용료', 'sns', '광고비', '광고', '이용료', '구독료', '구독', '어플', '앱스토어', '플레이스토어', '구글플레이', '아이클라우드', 'icloud', '인스타그램', '인스타', '페이스북', '트위터', '클라우드', '멤버십', '맵버십', '패키지'],
  market: ['이마트', '홈플러스', '롯데마트', '코스트코', '마트', '슈퍼', '다이소', '편의점', 'gs25', 'cu ', '세븐일레븐', '미니스톱', '이마트24', '쿠팡', '11번가', 'gmarket', '옥션', '위메프', '티몬', '무신사', '쇼핑', '마켓컬리', '컬리', '오아시스', 'ssg', '네이버쇼핑', '당근마켓', '에이블리', '지그재그', '크림', 'kream', '번개장터'],
  beauty: ['올리브영', '미용실', '헤어', '네일', '왁싱', '피부', '에스테틱', '이니스프리', '아모레', '화장품', '올영', '바버샵', '미용', '헤어샵', '네일아트', '커트', '염색', '파마', '사우나', '목욕탕', '찜질방', '스파', '온천', '세신'],
  medical: ['병원', '의원', '한의원', '치과', '안과', '약국', '의료', '진료', '건강검진', '내과', '이비인후과', '외과', '소아과', '정형외과', '피부과', '영양제', '처방전'],
  edu: ['학원', '교육', '강의', '수강', '유치원', '학교', '교습', '공부', '독서실', '인강', '스터디', '도서', '책', '교재', '서점', '교보문고', '예스24', 'yes24', '메가스터디', '클래스101'],
};

const CAT_TYPE: Record<string, string> = {
  income: 'in', other_income: 'in', loan: 'asset', pension: 'asset', insurance: 'fixed', utilities: 'fixed',
  travel: 'var', food: 'var', transport: 'var', leisure: 'var', market: 'var', beauty: 'var', medical: 'var', edu: 'var',
  exclude: 'exclude', etc: 'var'
};

function categorize(text: string): string {
  const t = String(text || '').toLowerCase();
  for (const cat in RULES) {
    for (let i = 0; i < RULES[cat].length; i++) {
      if (t.indexOf(RULES[cat][i]) >= 0) return cat;
    }
  }
  return 'etc';
}

function detectCardPaymentAndCompany(desc: string): { isCard: boolean; company: string } {
  const text = String(desc || '').replace(/\s/g, '').toLowerCase();
  
  // EXCLUSIONS: If these words are present, it is definitely a merchant/service expenditure, NOT a credit card settlement withdrawal.
  const EXCLUSIONS = [
    '투어', '백화점', '월드', '쇼핑', '마트', '슈퍼', '아울렛', '시네마', '푸드', '관광', '리조트', '호텔', '펜션', '캠핑', '콘도',
    '렌트', '렌터카', '서비스', '문화', '인재', '아트', '제과', '해상', '화재', '생명', '보험', '건강보', '의료', '약국', '병원', 
    '치과', '한의원', '검진', '교육', '학원', '학교', '대학', '고등', '초등', '유치원', '어린이집', '독서실', '서점', '문고', '도서', 
    '주유소', '오일', '칼텍스', '에너지', '가스', '전기', '수도', '관리비', '통신', '인터넷', '티브이', '택시', '철도', '항공', 
    'srt', 'ktx', '버스', '정비', '세차', '주차', '대리', '쏘카', '그린카', '따릉이', '배민', '배달', '요기요', '쿠팡', '네이버', 
    '기쁜', '우리들', '우리동네', '우리가족', '우리집', '우리나라', '하나로', '하나에스', '하나빌', '하나공', '하나물', '하나회', 
    '삼성자', '삼성전자', '삼성s', '삼성물산', '삼성중공', '삼성웰', '삼성테', '현대자', '현대자동차', '현대백', '현대백화', '현대건설', 
    '현대중공', '현대글로', '현대모비', '현대오일', '현대모터', '롯데제', '롯데케', '롯데칠', '롯데쇼', '롯데지', '롯데글', '롯데정', 
    '롯데건', '롯데시', '국민은', '국민은행', '국민연', '국민연금', '국민건', '국민건강', '비씨투어', '농협목', '농협유', '농협물', 
    '농협하', '농협하나'
  ];

  const hasExclusion = EXCLUSIONS.some(ex => text.indexOf(ex) >= 0);
  if (hasExclusion) {
    return { isCard: false, company: '' };
  }

  // Exact card billing keywords (cannot be matched by generic single-char words)
  const CARD_KEYWORDS: Record<string, string[]> = {
    '우리카드': ['우리카드', '우리bc', '우리비씨'],
    '하나카드': ['하나카드', '하나체크'],
    '신한카드': ['신한카드', '신한체크'],
    '삼성카드': ['삼성카드'],
    '현대카드': ['현대카드'],
    '롯데카드': ['롯데카드'],
    '국민카드': ['국민카드', 'kb국민카드', '국민체크'],
    '비씨카드': ['비씨카드', 'bc카드', 'bc체크'],
    '씨티카드': ['씨티카드', '시티카드'],
    '농협카드': ['농협카드', 'nh농협카드', '농협체크'],
    '카카오페이': ['카카오페이결제', '카카오페이대금']
  };

  const matchedCompanies: string[] = [];
  for (const company of Object.keys(CARD_KEYWORDS)) {
    const aliases = CARD_KEYWORDS[company];
    const hasMatch = aliases.some(alias => text.indexOf(alias.toLowerCase()) >= 0);
    if (hasMatch) {
      matchedCompanies.push(company);
    }
  }

  // If not matched by exact name, check if it contains generic card billing words (e.g. "현대카드_대금" or "체크카드결제")
  const isGenericCardBill = (
    (text.indexOf('카드') >= 0 && (text.indexOf('대금') >= 0 || text.indexOf('결제') >= 0 || text.indexOf('출금') >= 0 || text.indexOf('납부') >= 0)) ||
    (text.indexOf('페이') >= 0 && (text.indexOf('대금') >= 0 || text.indexOf('결제') >= 0 || text.indexOf('출금') >= 0))
  );

  if (matchedCompanies.length > 0) {
    const uniqueMatches = Array.from(new Set(matchedCompanies));
    return { isCard: true, company: uniqueMatches.join(', ') };
  }

  const BANK_PREFIXES = ['우리', '하나', '신한', '삼성', '현대', '롯데', '국민', 'kb', '농협', 'nh', '비씨', 'bc', '씨티', '시티', '카카오'];
  if (isGenericCardBill) {
    const matchedPrefix = BANK_PREFIXES.find(pre => text.indexOf(pre) >= 0);
    if (matchedPrefix) {
      let resolvedCompany = '기타카드';
      if (['우리'].includes(matchedPrefix)) resolvedCompany = '우리카드';
      else if (['하나'].includes(matchedPrefix)) resolvedCompany = '하나카드';
      else if (['신한'].includes(matchedPrefix)) resolvedCompany = '신한카드';
      else if (['삼성'].includes(matchedPrefix)) resolvedCompany = '삼성카드';
      else if (['현대'].includes(matchedPrefix)) resolvedCompany = '현대카드';
      else if (['롯데'].includes(matchedPrefix)) resolvedCompany = '롯데카드';
      else if (['국민', 'kb'].includes(matchedPrefix)) resolvedCompany = '국민카드';
      else if (['농협', 'nh'].includes(matchedPrefix)) resolvedCompany = '농협카드';
      else if (['비씨', 'bc'].includes(matchedPrefix)) resolvedCompany = '비씨카드';
      else if (['씨티', '시티'].includes(matchedPrefix)) resolvedCompany = '씨티카드';
      else if (['카카오'].includes(matchedPrefix)) resolvedCompany = '카카오페이';
      return { isCard: true, company: resolvedCompany };
    }
  }

  return { isCard: false, company: '' };
}

function reclassifyTransactions(
  rawBank: Transaction[],
  rawCard: Transaction[]
): { bankItems: Transaction[]; cardItems: Transaction[]; cardByCompany: Record<string, Transaction[]> } {
  const bankItems: Transaction[] = [];
  const cardItems: Transaction[] = [];
  const cardByCompany: Record<string, Transaction[]> = {};

  const allItems = [
    ...rawBank.map(it => ({ ...it, _sourceOrig: 'bank' as const })),
    ...rawCard.map(it => ({ ...it, _sourceOrig: 'card' as const }))
  ];

  allItems.forEach((it) => {
    const desc = (it.desc || '').trim();
    const debit = it.debit || 0;
    const credit = it.credit || 0;
    
    const detection = detectCardPaymentAndCompany(desc);

    // 카드 결제대출, 대금, 수납, 납부 등 통장 출금성 카드 거래 건인지 감지
    const isIndeedCardBillPayment = debit > 0 && credit === 0 && (
      detection.isCard ||
      (/카드|결제|대금|납부|이체/i.test(desc) && /우리|하나|신한|삼성|현대|롯데|국민|농협|비씨|페이/i.test(desc)) ||
      ['우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드', '비씨카드', '농협카드', '카카오페이'].some(co => desc.replace(/\s/g, '').includes(co))
    );

    if (isIndeedCardBillPayment) {
      const targetCompany = detection.company || it.cardCompany || '기타카드';
      bankItems.push({
        date: it.date,
        desc: it.desc,
        amount: it.amount,
        debit: it.debit,
        credit: it.credit,
        cat: 'card_payment',
        type: 'card_payment',
        cardCompany: targetCompany,
        detail: it.detail,
        splitId: it.splitId,
        splitTotal: it.splitTotal
      });
    } else {
      const isCardTx = it._sourceOrig === 'card' && !/통장|계좌|예금/i.test(desc);

      let cleanCat = it.cat;
      if (it.credit > 0 && it.debit === 0 && cleanCat !== 'income' && cleanCat !== 'exclude') {
        cleanCat = 'other_income';
      }

      const cleanTx: Transaction = {
        date: it.date,
        desc: it.desc,
        amount: it.amount,
        debit: it.debit,
        credit: it.credit,
        cat: cleanCat,
        type: CAT_TYPE[cleanCat] || it.type,
        cardCompany: it.cardCompany,
        detail: it.detail,
        splitId: it.splitId,
        splitTotal: it.splitTotal
      };

      if (isCardTx) {
        const company = it.cardCompany || '기타카드';
        cleanTx.cardCompany = company;
        if (!cardByCompany[company]) {
          cardByCompany[company] = [];
        }
        cardByCompany[company].push(cleanTx);
        cardItems.push(cleanTx);
      } else {
        bankItems.push(cleanTx);
      }
    }
  });

  return { bankItems, cardItems, cardByCompany };
}

export default function App() {
  const [activePage, setActivePage] = useState<string>('input');
  const [loadedMonths, setLoadedMonths] = useState<MonthRecord[]>([]);
  const [selectedMonth, setSelectedMonth] = useState<string | null>(null);

  // 파일 업로드 대기를 위한 임시 데이터 상태
  const [pendingData, setPendingData] = useState<{
    month: string;
    bankItems: Transaction[];
    cardItems: Transaction[];
    cardByCompany: Record<string, Transaction[]>;
  } | null>(null);

  const [appendMode, setAppendMode] = useState<boolean>(true);
  const [previewTab, setPreviewTab] = useState<string>('bank');
  const [isPdfProcessing, setIsPdfProcessing] = useState<boolean>(false);
  const [msg, setMsg] = useState<{ text: string; type: 'ok' | 'warn' | 'danger' | 'info' } | null>(null);

  // 대시보드 저장 완료된 내역 수정 상태
  const [dbEditTab, setDbEditTab] = useState<'bank' | 'card'>('bank');
  const [dbSearch, setDbSearch] = useState<string>('');
  const [selectedCardCompanyFilter, setSelectedCardCompanyFilter] = useState<string>('all');
  const [selectedCategoryFilter, setSelectedCategoryFilter] = useState<string>('all');
  const [dbBannerMode, setDbBannerMode] = useState<'selected' | 'average'>('selected');

  // ═══════════════════════════════════════════════
  // 시뮬레이터 인풋 폼 구조의 React 상태 정의
  // ═══════════════════════════════════════════════
  
  // 1. 차량 리스 vs 할부
  const [leaseMonthly, setLeaseMonthly] = useState<number>(800000);
  const [leaseFuel, setLeaseFuel] = useState<number>(150000);
  const [leaseTerm, setLeaseTerm] = useState<number>(36);
  const [leaseCarPrice, setLeaseCarPrice] = useState<number>(45000000);
  const [leaseRate, setLeaseRate] = useState<number>(5.5);
  const [leaseDownRate, setLeaseDownRate] = useState<number>(20);

  // 2. 대출 금리 변동
  const [rateBal, setRateBal] = useState<number>(400000000);
  const [rateYr, setRateYr] = useState<number>(25);
  const [rateCurr, setRateCurr] = useState<number>(3.5);
  const [rateUp, setRateUp] = useState<number>(5.0);
  const [rateDn, setRateDn] = useState<number>(2.5);

  // 3. 연봉 인상 시나리오
  const [salaryGross, setSalaryGross] = useState<number>(80000000);
  const [salaryLow, setSalaryLow] = useState<number>(3);
  const [salaryMid, setSalaryMid] = useState<number>(6);
  const [salaryHigh, setSalaryHigh] = useState<number>(10);
  const [salaryYrs, setSalaryYrs] = useState<number>(5);

  // 4. 비상금 적립 계획
  const [emgCurrent, setEmgCurrent] = useState<number>(5000000);
  const [emgMult, setEmgMult] = useState<number>(3);
  const [emgSave, setEmgSave] = useState<number>(500000);
  const [emgRate, setEmgRate] = useState<number>(3.5);

  // 5. 연금 수령액 예측
  const [penAge, setPenAge] = useState<number>(35);
  const [penRetire, setPenRetire] = useState<number>(60);
  const [penPeriod, setPenPeriod] = useState<number>(30);
  const [penCurr, setPenCurr] = useState<number>(20000000);
  const [penMonthly, setPenMonthly] = useState<number>(600000);
  const [penRL, setPenRL] = useState<number>(3);
  const [penRM, setPenRM] = useState<number>(5);
  const [penRH, setPenRH] = useState<number>(7);

  // 6. 투자 수익률 시나리오
  const [invSeed, setInvSeed] = useState<number>(30000000);
  const [invMonthly, setInvMonthly] = useState<number>(800000);
  const [invGoal, setInvGoal] = useState<number>(500000000);
  const [invRL, setInvRL] = useState<number>(3);
  const [invRM, setInvRM] = useState<number>(6);
  const [invRH, setInvRH] = useState<number>(10);
  const [invYrs, setInvYrs] = useState<number>(20);

  // 🤖 AI 스튜디오 정밀 현금흐름 진단 상태
  const [aiReport, setAiReport] = useState<string | null>(null);
  const [aiLoading, setAiLoading] = useState<boolean>(false);
  const [aiError, setAiError] = useState<string | null>(null);

  // ═══════════════════════════════════════════════
  // 포맷 도우미
  // ═══════════════════════════════════════════════
  const fmt = (n: number) => {
    return Math.round(n).toLocaleString('ko-KR') + '원';
  };

  // ═══════════════════════════════════════════════
  // 데이터 로드 및 초기화
  // ═══════════════════════════════════════════════
  useEffect(() => {
    try {
      const data = localStorage.getItem(STORE_KEY);
      if (data) {
        const parsed = JSON.parse(data) as MonthRecord[];
        
        // 과거 저장된 데이터 중 오분류(카드사 명칭 내역이 cardItems로 잘못 들어갔던 건)에 대해 일괄 런타임 클렌징 및 정교한 보정 적용
        // 추가로 유입되었을 수 있는 '합계', '총계' 등 요약 행도 필터링하여 정밀 디버깅 처리
        const sanitized = parsed.map((m) => {
          let { bankItems, cardItems, cardByCompany } = reclassifyTransactions(m.bankItems || [], m.cardItems || []);
          
          // '합계', '총계' 등 잘못 취합된 총액 통계 행들 완전 삭제 및 자금 뻥튀기 원인 정밀 격리
          bankItems = bankItems.filter(it => !isSummaryDesc(it.desc));
          cardItems = cardItems.filter(it => !isSummaryDesc(it.desc));

          // 💡 대출 원금 상환금, 신규 대출금 실행, 고액 이체 자금 등 '소비'로 잡히면 안 되는 비소비성 금융 거래가 
          // '대출원리금(loan)', '보험(insurance)' 혹은 '기타(etc)' 등으로 오분류되어 생활비가 수천만 원 대로 왜곡되는 현상 자동 복정 클렌징
          bankItems.forEach((it) => {
            const d = String(it.desc || '').toLowerCase();
            const isExcludeKeyword = d.includes('상환') || d.includes('원금') || d.includes('실행') || d.includes('신규대출') || d.includes('중도상환') || d.includes('자산이동') || d.includes('이체자금') || d.includes('대출상환');
            if (isExcludeKeyword && (it.cat === 'loan' || it.cat === 'etc' || !it.cat)) {
              it.cat = 'exclude';
              it.type = 'exclude';
            }

            // 입금 성격인데 부적절하게 소비성(etc) 혹은 무분류 상태인 것은 '기타입금·환불'로 일괄 자동 마이그레이션 적용
            if (it.credit > 0 && it.debit === 0 && it.cat !== 'income' && it.cat !== 'exclude') {
              it.cat = 'other_income';
              it.type = 'in';
            }
          });
          cardItems.forEach((it) => {
            const d = String(it.desc || '').toLowerCase();
            const isExcludeKeyword = d.includes('상환') || d.includes('원금') || d.includes('실행') || d.includes('중도상환') || d.includes('소비제외');
            if (isExcludeKeyword && (it.cat === 'loan' || it.cat === 'etc' || !it.cat)) {
              it.cat = 'exclude';
              it.type = 'exclude';
            }
          });
          
          const cleanCardByCompany: Record<string, Transaction[]> = {};
          Object.keys(cardByCompany || {}).forEach((co) => {
            const list = (cardByCompany[co] || []).filter(it => !isSummaryDesc(it.desc));
            if (list.length > 0) {
              cleanCardByCompany[co] = list;
            }
          });
          
          let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
          bankItems.forEach((it) => {
            if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
            else if (it.cat === 'loan') loan += it.amount;
            else if (it.cat === 'pension') pension += it.amount;
            else if (it.cat === 'insurance') insurance += it.amount;
            else if (it.cat === 'utilities') utilities += it.amount;
          });
          const allItems = bankItems.concat(cardItems);

          return {
            ...m,
            bankItems,
            cardItems,
            cardByCompany: cleanCardByCompany,
            items: allItems.filter((it) => it.cat !== 'income' && it.cat !== 'other_income'),
            income,
            loan,
            pension,
            insurance,
            utilities
          };
        });

        setLoadedMonths(sanitized);
        localStorage.setItem(STORE_KEY, JSON.stringify(sanitized));
        if (sanitized.length > 0) {
          setSelectedMonth(sanitized[sanitized.length - 1].month);
        }
      }
    } catch (e) {
      console.error(e);
    }
  }, []);

  const showMsg = (text: string, type: 'ok' | 'warn' | 'danger' | 'info') => {
    setMsg({ text, type });
    setTimeout(() => {
      setMsg(null);
    }, 5000);
  };

  // ═══════════════════════════════════════════════
  // 프로필 데이터 도출 (가용 자금, 흐름 평균)
  // ═══════════════════════════════════════════════
  const profile = useMemo(() => {
    if (loadedMonths.length === 0) return null;
    const latest = loadedMonths[loadedMonths.length - 1];
    
    const avgIncome = loadedMonths.reduce((s, m) => s + m.income, 0) / loadedMonths.length;
    const avgFixed = loadedMonths.reduce((s, m) => {
      return s + (m.loan || 0) + (m.pension || 0) + (m.insurance || 0) + (m.utilities || 0);
    }, 0) / loadedMonths.length;
    
    const avgVar = loadedMonths.reduce((s, m) => {
      const allTx = (m.bankItems || []).concat(m.cardItems || []);
      const v = allTx.filter(it => (it.type === 'var' || CAT_TYPE[it.cat] === 'var') && it.cat !== 'exclude').reduce((s2, i) => s2 + i.amount, 0);
      return s + v;
    }, 0) / loadedMonths.length;

    const avgFree = avgIncome - avgFixed - avgVar;

    return {
      latest,
      avgIncome,
      avgFixed,
      avgVar,
      avgFree,
      loan: latest.loan || 0,
      pension: latest.pension || 0,
      insurance: latest.insurance || 0,
      utilities: latest.utilities || 0
    };
  }, [loadedMonths]);

  // 이상 고액 거래 (500만원 이상 고액 가공 내역) 감지
  const suspiciousItems = useMemo(() => {
    const list: { month: string; itemType: 'bank' | 'card'; originalIndex: number; item: Transaction }[] = [];
    loadedMonths.forEach((m) => {
      (m.bankItems || []).forEach((it, idx) => {
        if (it.cat !== 'income' && it.cat !== 'other_income' && it.amount >= 5000000) {
          list.push({ month: m.month, itemType: 'bank', originalIndex: idx, item: it });
        }
      });
      (m.cardItems || []).forEach((it, idx) => {
        if (it.cat !== 'income' && it.cat !== 'other_income' && it.amount >= 5000000) {
          list.push({ month: m.month, itemType: 'card', originalIndex: idx, item: it });
        }
      });
    });
    return list;
  }, [loadedMonths]);

  const deleteSuspiciousItem = (month: string, itemType: 'bank' | 'card', index: number) => {
    const nextMonths = loadedMonths.map((m) => {
      if (m.month !== month) return m;

      const bankItems = itemType === 'bank' ? m.bankItems.filter((_, i) => i !== index) : m.bankItems;
      const cardItems = itemType === 'card' ? m.cardItems.filter((_, i) => i !== index) : m.cardItems;

      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      bankItems.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = bankItems.concat(cardItems);

      return {
        ...m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems,
        cardItems,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };
    });

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
    showMsg('고액 이상치 거래가 정상 제거되어 한달 생활비가 즉시 보정되었습니다!', 'ok');
  };

  // 프로필 반영 시뮬레이터 연산 변수들 실시간 연동
  useEffect(() => {
    if (profile) {
      // 세전 예상치 간접 도출
      const grossEst = Math.round(profile.avgIncome * 12 / 0.835 / 10000) * 10000;
      setSalaryGross(grossEst);
      
      // 비상금 적립 설정 보정
      const maxSave = Math.min(Math.max(Math.round(profile.avgFree * 0.4 / 50000) * 50000, 100000), 2000000);
      setEmgSave(maxSave);

      // 연금저축
      if (profile.pension > 0) {
        setPenMonthly(profile.pension);
      }

      // 투자 추가 적립액
      if (profile.avgFree > 0) {
        setInvMonthly(Math.round(profile.avgFree * 0.5 / 50000) * 50000);
      }
    }
  }, [profile]);

  // ═══════════════════════════════════════════════
  // 엑셀 파싱 라이브러리 연동
  // ═══════════════════════════════════════════════
  // 엑셀 파싱 라이브러리 연동
  // ═══════════════════════════════════════════════
  const parseExcelDate = (val: any): string => {
    if (val === undefined || val === null) return '';
    const valStr = String(val).trim();
    if (!valStr) return '';

    // 1. 숫자인 경우 (엑셀 날짜 일련번호 예: 45620)
    const num = Number(valStr);
    if (!isNaN(num) && num > 30000 && num < 60000) {
      const date = new Date(Math.round((num - 25569) * 86400 * 1000));
      const y = date.getFullYear();
      const m = String(date.getMonth() + 1).padStart(2, '0');
      const d = String(date.getDate()).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }

    // 전처리: 요일 괄호, 오전/오후 정규화 및 한글 년/월/일 치환
    let clean = valStr
      .replace(/\([월화수목금토일]\)/g, ' ')
      .replace(/(오전|오후)/g, ' ')
      .replace(/년\s*/g, '-')
      .replace(/월\s*/g, '-')
      .replace(/일\s*/g, ' ')
      .replace(/\./g, '-')
      .replace(/\//g, '-')
      .trim();

    // 2. YYYY-MM-DD 기점 정규식 매칭 (뒤의 시간 분회)
    const fullDateMatch = clean.match(/^(\d{4})[-_:\s]+(\d{1,2})[-_:\s]+(\d{1,2})/);
    if (fullDateMatch) {
      const year = fullDateMatch[1];
      const month = fullDateMatch[2].padStart(2, '0');
      const day = fullDateMatch[3].padStart(2, '0');
      return `${year}-${month}-${day}`;
    }

    // YY-MM-DD 형태 매칭
    const shortDateMatch = clean.match(/^(\d{2})[-_:\s]+(\d{1,2})[-_:\s]+(\d{1,2})/);
    if (shortDateMatch) {
      const year = '20' + shortDateMatch[1];
      const month = shortDateMatch[2].padStart(2, '0');
      const day = shortDateMatch[3].padStart(2, '0');
      return `${year}-${month}-${day}`;
    }

    // 3. 연도 없이 월-일과 그 뒤에 시간이 제공되는 경우 (예: "03-15 14:30" 또는 "3-15")
    const noYearMatch = clean.match(/^(\d{1,2})[-_:\s]+(\d{1,2})/);
    if (noYearMatch) {
      const matchedMonth = parseInt(noYearMatch[1]);
      const matchedDay = parseInt(noYearMatch[2]);
      if (matchedMonth >= 1 && matchedMonth <= 12 && matchedDay >= 1 && matchedDay <= 31) {
        const yr = new Date().getFullYear();
        const monthStr = String(matchedMonth).padStart(2, '0');
        const dayStr = String(matchedDay).padStart(2, '0');
        return `${yr}-${monthStr}-${dayStr}`;
      }
    }

    // 4. 자숫치 연속된 숫자로만 대처 (예: 20250315 또는 250315)
    const digits = valStr.replace(/\D/g, '');
    if (digits.length >= 8) {
      const sub = digits.slice(0, 8);
      return `${sub.slice(0, 4)}-${sub.slice(4, 6)}-${sub.slice(6, 8)}`;
    } else if (digits.length === 6) {
      return `20${digits.slice(0, 2)}-${digits.slice(2, 4)}-${digits.slice(4, 6)}`;
    } else if (digits.length === 4) {
      const yr = new Date().getFullYear();
      return `${yr}-${digits.slice(0, 2)}-${digits.slice(2, 4)}`;
    }

    return valStr;
  };

  const isSummaryDesc = (desc: string): boolean => {
    const d = String(desc || '').trim().replace(/[\s\(\)\[\]\-\*_=\+]/g, '').toLowerCase();
    return (
      d === '계' ||
      d === 'sub' ||
      d === 'total' ||
      d === 'subtotal' ||
      d === 'balance' ||
      d === '이월' ||
      d === '이월금' ||
      d === '이월금액' ||
      d.includes('합계') ||
      d.includes('소계') ||
      d.includes('총계') ||
      d.includes('누계') ||
      d.includes('잔액') ||
      d.includes('잔고') ||
      d.includes('전월이월') ||
      d.includes('이월잔액') ||
      d.includes('누적금액') ||
      d.includes('이용금액') ||
      d.includes('수납금액') ||
      d.includes('청구금액') ||
      d.includes('결제금액') ||
      d.includes('할인금액') ||
      d.includes('총합계')
    );
  };

  const parseSheet = (ws: XLSX.WorkSheet): Transaction[] => {
    if (!ws) return [];
    const rows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '' });
    if (!rows.length) return [];

    let dataStart = 0;
    let dateColIndex = -1;
    let descColIndex = -1;
    let debitColIndex = -1;
    let creditColIndex = -1;
    let amountColIndex = -1;
    let cardCompanyColIndex = -1;

    // 헤더 행 찾기 및 열 위치 파악 (최대 10개 행 탐색)
    for (let i = 0; i < Math.min(10, rows.length); i++) {
      const row = rows[i];
      if (!row) continue;
      const rowStr = row.join('').toLowerCase().replace(/\s/g, '');
      if (rowStr.match(/날짜|일자|거래일|적요|내용|가맹점명|가맹점|금액|출금|입금/)) {
        dataStart = i + 1;
        
        for (let j = 0; j < row.length; j++) {
          const colVal = String(row[j] || '').trim().toLowerCase().replace(/\s/g, '');
          if (!colVal) continue;

          if (colVal.indexOf('날짜') >= 0 || colVal.indexOf('일자') >= 0 || colVal.indexOf('거래일') >= 0 || colVal.indexOf('일시') >= 0 || colVal === 'date') {
            dateColIndex = j;
          } else if (
            colVal.indexOf('가맹점') >= 0 || 
            colVal.indexOf('적요') >= 0 || 
            colVal.indexOf('내용') >= 0 || 
            colVal.indexOf('구분') >= 0 || 
            colVal.indexOf('거래내역') >= 0 || 
            colVal === 'desc' || 
            colVal === 'merchant' ||
            colVal.indexOf('상호') >= 0
          ) {
            descColIndex = j;
          } else if (colVal.indexOf('출금') >= 0 || colVal.indexOf('지출') >= 0 || colVal === 'debit') {
            debitColIndex = j;
          } else if (colVal.indexOf('입금') >= 0 || colVal.indexOf('수입') >= 0 || colVal === 'credit') {
            creditColIndex = j;
          } else if (
            colVal.indexOf('카드사') >= 0 || 
            colVal.indexOf('카드명') >= 0 || 
            colVal === '카드' || 
            colVal === 'card' || 
            colVal === 'cardcompany'
          ) {
            cardCompanyColIndex = j;
          } else if (colVal.indexOf('금액') >= 0 || colVal.indexOf('사용금액') >= 0 || colVal === 'amount') {
            amountColIndex = j;
          }
        }
        break;
      }
    }

    // 완전히 헤더 서칭에 실패한 경우 디폴트 인덱스 매핑 시도
    if (dateColIndex === -1 && descColIndex === -1) {
      dateColIndex = 0;
      descColIndex = 1;
      amountColIndex = 2;
      debitColIndex = 2;
      creditColIndex = 3;
    }

    const items: Transaction[] = [];
    let lastValidDate = '';

    for (let r = dataStart; r < rows.length; r++) {
      const row2 = rows[r];
      if (!row2 || row2.every(c => c === '')) continue;

      let date = '';
      if (dateColIndex !== -1 && row2[dateColIndex] !== undefined && row2[dateColIndex] !== '') {
        date = parseExcelDate(row2[dateColIndex]);
        if (date) lastValidDate = date;
      } else {
        date = lastValidDate;
      }

      let desc = '';
      if (descColIndex !== -1 && row2[descColIndex] !== undefined) {
        desc = String(row2[descColIndex]).trim();
      }

      if (!desc) continue;

      // Skip summary / subtotal rows
      if (isSummaryDesc(desc)) continue;

      // Check other cells for exact summary keywords to prevent row parsing
      let cellsContainSummary = false;
      for (let j = 0; j < row2.length; j++) {
        const valStr = String(row2[j] || '').trim().replace(/\s/g, '').toLowerCase();
        if (
          valStr === '합계' ||
          valStr === '총계' ||
          valStr === '소계' ||
          valStr === '총합계' ||
          valStr === 'total' ||
          valStr === 'subtotal'
        ) {
          cellsContainSummary = true;
          break;
        }
      }
      if (cellsContainSummary) continue;

      let debit = 0;
      let credit = 0;

      // 1. 개별 입출금 열이 존재하는 경우
      if (debitColIndex !== -1 && creditColIndex !== -1 && debitColIndex !== creditColIndex) {
        debit = parseFloat(String(row2[debitColIndex] || '').replace(/[^0-9.-]/g, '')) || 0;
        credit = parseFloat(String(row2[creditColIndex] || '').replace(/[^0-9.-]/g, '')) || 0;
      } 
      
      // 2. 통합 금액 열만 있는 경우 또는 위에서 금액 인식이 안 된 경우
      if (debit === 0 && credit === 0 && amountColIndex !== -1 && row2[amountColIndex] !== undefined) {
        const amt = parseFloat(String(row2[amountColIndex] || '').replace(/[^0-9.-]/g, '')) || 0;
        if (amt > 0) {
          const checkCat = categorize(desc);
          if (checkCat === 'income' || checkCat === 'other_income') {
            credit = amt;
          } else {
            debit = amt;
          }
        }
      }

      const amount = debit > 0 ? debit : credit;
      if (amount <= 0) continue;

      let cat = categorize(desc);
      if (credit > 0 && debit === 0 && cat !== 'income' && cat !== 'exclude') {
        cat = 'other_income';
      }

      const txCardCompany = cardCompanyColIndex !== -1 && row2[cardCompanyColIndex]
        ? String(row2[cardCompanyColIndex]).trim()
        : '';

      items.push({
        date,
        desc,
        amount,
        debit,
        credit,
        cat,
        type: CAT_TYPE[cat] || 'var',
        ...(txCardCompany ? { cardCompany: txCardCompany } : {})
      });
    }
    return items;
  };

  const mergePendingData = (
    prev: {
      month: string;
      bankItems: Transaction[];
      cardItems: Transaction[];
      cardByCompany: Record<string, Transaction[]>;
    },
    newMonth: string,
    newBankItems: Transaction[],
    newCardItems: Transaction[],
    newCardByCompany: Record<string, Transaction[]>
  ) => {
    const mergedBank = [...prev.bankItems];
    const mergedCard = [...prev.cardItems];
    const mergedCardByCompany: Record<string, Transaction[]> = {};

    Object.keys(prev.cardByCompany).forEach((co) => {
      mergedCardByCompany[co] = [...prev.cardByCompany[co]];
    });

    newBankItems.forEach((it) => {
      const exists = mergedBank.some(
        (existing) =>
          existing.date === it.date &&
          existing.desc === it.desc &&
          existing.amount === it.amount &&
          existing.debit === it.debit &&
          existing.credit === it.credit
      );
      if (!exists) {
        mergedBank.push(it);
      }
    });

    Object.keys(newCardByCompany).forEach((co) => {
      if (!mergedCardByCompany[co]) {
        mergedCardByCompany[co] = [];
      }
      newCardByCompany[co].forEach((it) => {
        const exists = mergedCardByCompany[co].some(
          (existing) =>
            existing.date === it.date &&
            existing.desc === it.desc &&
            existing.amount === it.amount
        );
        if (!exists) {
          mergedCardByCompany[co].push(it);
          mergedCard.push(it);
        }
      });
    });

    const finalMonth = prev.month && prev.month !== '현재' ? prev.month : newMonth;

    return {
      month: finalMonth,
      bankItems: mergedBank,
      cardItems: mergedCard,
      cardByCompany: mergedCardByCompany
    };
  };

  const handleXlsx = (file: File) => {
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        if (!ev.target?.result) return;
        const dataArr = new Uint8Array(ev.target.result as ArrayBuffer);
        const wb = XLSX.read(dataArr, { type: 'array' });
        let bankItems: Transaction[] = [];
        const cardByCompany: Record<string, Transaction[]> = {};

        const CARD_COMPANIES = ['우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', 'kb카드', '국민카드', 'bc카드', '씨티카드', '카카오페이'];

        wb.SheetNames.forEach((name) => {
          const lower = name.toLowerCase().replace(/\s/g, '');
          const isBank = lower.indexOf('통장') >= 0 || lower.indexOf('bank') >= 0 || lower.indexOf('계좌') >= 0;
          let matchedCompany: string | null = null;
          
          CARD_COMPANIES.forEach((co) => {
            if (lower.indexOf(co.replace(/\s/g, '')) >= 0) matchedCompany = co;
          });

          if (isBank || (wb.SheetNames.indexOf(name) === 0 && !matchedCompany)) {
            const parsedBank = parseSheet(wb.Sheets[name]);
            bankItems = bankItems.concat(parsedBank);
          } else {
            const parsed = parseSheet(wb.Sheets[name]);
            const defaultCompany = matchedCompany || name;
            parsed.forEach((it) => {
              let activeCompany = it.cardCompany || defaultCompany;
              const normalized = activeCompany.toLowerCase().replace(/\s/g, '');
              if (
                normalized === '카드내역' || 
                normalized === '카드내역입력란' || 
                normalized === '양식' || 
                normalized.includes('sheet') || 
                normalized === 'template'
              ) {
                activeCompany = '기타카드';
              }
              it.cardCompany = activeCompany;
              if (!cardByCompany[activeCompany]) {
                cardByCompany[activeCompany] = [];
              }
              cardByCompany[activeCompany].push(it);
            });
          }
        });

        let cardItemsRaw: Transaction[] = [];
        Object.keys(cardByCompany).forEach((co) => {
          cardItemsRaw = cardItemsRaw.concat(cardByCompany[co]);
        });

        // reclassifyTransactions를 통해 통장 출금성 카드 대대납부(이중지출방지) 및 일반 지출 완벽한 재분류 적용
        const reclassified = reclassifyTransactions(bankItems, cardItemsRaw);
        
        bankItems = reclassified.bankItems;
        const cardItems = reclassified.cardItems;
        // cardByCompany 파싱 사본 교체
        Object.keys(cardByCompany).forEach(k => delete cardByCompany[k]);
        Object.assign(cardByCompany, reclassified.cardByCompany);

        const allItems = bankItems.concat(cardItems);
        let month = '현재';
        for (let i = 0; i < allItems.length; i++) {
          const d = allItems[i].date;
          if (d) {
            const m = String(d).replace(/[./]/g, '-').match(/(\d{4})-(\d{1,2})/);
            if (m) {
              month = m[1] + '-' + String(m[2]).padStart(2, '0');
              break;
            }
          }
        }
        if (month === '현재') {
          const now = new Date();
          month = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
        }

        setPendingData((prev) => {
          if (appendMode && prev) {
            const merged = mergePendingData(prev, month, bankItems, cardItems, cardByCompany);
            setTimeout(() => {
              showMsg(`기존 파일 내용에 추가로 누적되었습니다! 총 ${merged.bankItems.length + merged.cardItems.length}건 거래 대기 중 (${Object.keys(merged.cardByCompany).length}개 카드사)`, 'ok');
            }, 50);
            return merged;
          } else {
            setTimeout(() => {
              showMsg(`엑셀 파일 파싱 성공 — 총 ${allItems.length}건 거래 인식 (${Object.keys(cardByCompany).length}개 카드사)`, 'ok');
            }, 50);
            return {
              month,
              bankItems,
              cardItems,
              cardByCompany
            };
          }
        });
        setPreviewTab(bankItems.length > 0 ? 'bank' : (Object.keys(cardByCompany)[0] ? `card-${Object.keys(cardByCompany)[0]}` : 'bank'));
      } catch (err) {
        showMsg('엑셀 파일을 온전히 읽지 못했습니다. 올바른 양식을 이용해 주세요.', 'danger');
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handlePdf = (file: File) => {
    setIsPdfProcessing(true);
    showMsg('AI가 PDF 문서에서 거래 내역을 정밀 추출하고 있습니다. 잠시만 기다려 주세요 (약 10~15초 소요)...', 'info');
    
    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        if (!ev.target?.result) {
          throw new Error('파일을 읽어오지 못했습니다.');
        }
        
        const dataUrl = ev.target.result as string;
        const pdfBase64 = dataUrl.split(',')[1];
        
        const response = await fetch('/api/parse-pdf', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ pdfBase64 })
        });
        
        if (!response.ok) {
          const errData = await response.json().catch(() => ({}));
          throw new Error(errData.error || 'PDF 내역 분석 중 에러가 발생했습니다.');
        }
        
        const data = await response.json();
        const extractedTransactions = data.transactions || [];
        const month = data.month || '현재';
        
        if (extractedTransactions.length === 0) {
          showMsg('PDF에서 감지된 거래 내역이 없거나 분석에 실패했습니다.', 'warn');
          setIsPdfProcessing(false);
          return;
        }
        
        let bankItems: Transaction[] = [];
        const cardByCompany: Record<string, Transaction[]> = {};
        const CARD_COMPANIES = ['우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', 'kb카드', '국민카드', 'bc카드', '씨티카드', '카카오페이'];
        
        extractedTransactions.forEach((tx: any) => {
          const desc = String(tx.desc || '').trim();
          const cat = categorize(desc);
          const debit = parseFloat(tx.debit) || 0;
          const credit = parseFloat(tx.credit) || 0;
          const amount = debit > 0 ? debit : credit;
          
          let cardCompany = tx.cardCompany ? String(tx.cardCompany).trim() : '';
          
          // 실 통장 내역에서 카드 대금 납부(예: '현대카드 대금', '우리카드 결제' 등)는 카드 사용 개별 내역이 아니므로 bankItems로 분류해야 합니다.
          const detection = detectCardPaymentAndCompany(desc);
          const isIndeedCardBillPayment = debit > 0 && (
            detection.isCard ||
            (/카드|결제|대금|납부|이체/g.test(desc) && /우리|하나|신한|삼성|현대|롯데|국민|농협|비씨/g.test(desc)) ||
            ['우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드', '비씨카드', '농협카드', '카카오페이'].some(co => desc.replace(/\s/g, '').includes(co))
          );

          const transaction: Transaction = {
            date: tx.date || '',
            desc,
            amount,
            debit,
            credit,
            cat: isIndeedCardBillPayment ? 'card_payment' : cat,
            type: isIndeedCardBillPayment ? 'card_payment' : (CAT_TYPE[cat] || 'var'),
            cardCompany: isIndeedCardBillPayment ? (detection.company || cardCompany || '기타카드') : (cardCompany || undefined)
          };
          
          // tx.source가 'card'여도 실제 카드대금 납부(isIndeedCardBillPayment)에 해당하는 경우 bank(통장) 내역으로 교정해 강제 이동시킵니다.
          const finalSource = isIndeedCardBillPayment ? 'bank' : (tx.source || 'bank');
          
          if (finalSource === 'card') {
            const company = cardCompany || '기타카드';
            if (!cardByCompany[company]) cardByCompany[company] = [];
            transaction.cardCompany = company;
            cardByCompany[company].push(transaction);
          } else {
            if (debit > 0 && (isIndeedCardBillPayment || detection.isCard)) {
              transaction.cat = 'card_payment';
              transaction.type = 'card_payment';
              transaction.cardCompany = detection.company || cardCompany || '기타카드';
            }
            bankItems.push(transaction);
          }
        });
        
        let cardItemsRaw: Transaction[] = [];
        Object.keys(cardByCompany).forEach((co) => {
          cardItemsRaw = cardItemsRaw.concat(cardByCompany[co]);
        });

        // reclassifyTransactions를 통하여 중복 및 오판정 전송된 개별 PDF 카드 지출/납부 내역 재분배 보정
        const reclassified = reclassifyTransactions(bankItems, cardItemsRaw);
        
        bankItems = reclassified.bankItems;
        const cardItems = reclassified.cardItems;
        Object.keys(cardByCompany).forEach(k => delete cardByCompany[k]);
        Object.assign(cardByCompany, reclassified.cardByCompany);
        
        setPendingData((prev) => {
          if (appendMode && prev) {
            const merged = mergePendingData(prev, month, bankItems, cardItems, cardByCompany);
            setTimeout(() => {
              showMsg(`기존 파일 내용에 PDF 번역 내용이 추가 누적되었습니다! 총 ${merged.bankItems.length + merged.cardItems.length}건 거래 대기 중 (${Object.keys(merged.cardByCompany).length}개 카드사)`, 'ok');
            }, 50);
            return merged;
          } else {
            setTimeout(() => {
              showMsg(`AI PDF 분석 성공 — 총 ${extractedTransactions.length}건 거래 인식 (${Object.keys(cardByCompany).length}개 카드사)`, 'ok');
            }, 50);
            return {
              month,
              bankItems,
              cardItems,
              cardByCompany
            };
          }
        });
        setPreviewTab(bankItems.length > 0 ? 'bank' : `card-${Object.keys(cardByCompany)[0]}`);
      } catch (err: any) {
        showMsg(err.message || 'PDF 분석에 실패했습니다. 올바른 문서 형식인지 확인해 주세요.', 'danger');
        console.error(err);
      } finally {
        setIsPdfProcessing(false);
      }
    };
    reader.onerror = () => {
      showMsg('파일을 읽어오는 중 문제가 발생했습니다.', 'danger');
      setIsPdfProcessing(false);
    };
    reader.readAsDataURL(file);
  };

  const handleFile = (file: File) => {
    if (file.name.toLowerCase().endsWith('.pdf') || file.type === 'application/pdf') {
      handlePdf(file);
    } else {
      handleXlsx(file);
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  };

  // ═══════════════════════════════════════════════
  // 데이터 저장, 삭제, 샘플 가계부 로드
  // ═══════════════════════════════════════════════
  const getPendingMonths = useMemo(() => {
    if (!pendingData) return [];
    const setOfMonths = new Set<string>();
    const getTxMonth = (dateStr: string): string => {
      const clean = String(dateStr || '').trim().replace(/[./]/g, '-');
      const m = clean.match(/^(\d{4})-(\d{1,2})/);
      return m ? `${m[1]}-${m[2].padStart(2, '0')}` : '';
    };

    pendingData.bankItems.forEach(it => {
      const m = getTxMonth(it.date);
      if (m) setOfMonths.add(m);
    });
    pendingData.cardItems.forEach(it => {
      const m = getTxMonth(it.date);
      if (m) setOfMonths.add(m);
    });

    if (setOfMonths.size === 0 && pendingData.month) {
      setOfMonths.add(pendingData.month);
    }
    return Array.from(setOfMonths).sort();
  }, [pendingData]);

  const saveMonth = () => {
    if (!pendingData) {
      showMsg('저장할 파싱 내역이 없습니다. 파일을 먼저 드롭해 주세요.', 'warn');
      return;
    }

    const allBank = pendingData.bankItems;
    const allCard = pendingData.cardItems;

    // 월별 분할 그룹화
    const monthsGroup: Record<string, { bank: Transaction[]; card: Transaction[] }> = {};

    const getTxMonth = (dateStr: string): string => {
      const clean = String(dateStr || '').trim().replace(/[./]/g, '-');
      const m = clean.match(/^(\d{4})-(\d{1,2})/);
      return m ? `${m[1]}-${m[2].padStart(2, '0')}` : '';
    };

    allBank.forEach((it) => {
      const m = getTxMonth(it.date) || pendingData.month;
      if (!monthsGroup[m]) monthsGroup[m] = { bank: [], card: [] };
      monthsGroup[m].bank.push(it);
    });

    allCard.forEach((it) => {
      const m = getTxMonth(it.date) || pendingData.month;
      if (!monthsGroup[m]) monthsGroup[m] = { bank: [], card: [] };
      monthsGroup[m].card.push(it);
    });

    const nextMonths = [...loadedMonths];
    const savedMonthNames: string[] = [];

    Object.keys(monthsGroup).forEach((m) => {
      const group = monthsGroup[m];
      const idx = nextMonths.findIndex(existing => existing.month === m);
      
      let mergedBank = [...group.bank];
      let mergedCard = [...group.card];
      
      if (idx >= 0) {
        // 기존에 이미 저장된 월 기록이 있을 경우 덮어쓰지 않고 중복을 제외하고 병합
        const existingRecord = nextMonths[idx];
        mergedBank = [...(existingRecord.bankItems || [])];
        mergedCard = [...(existingRecord.cardItems || [])];
        
        group.bank.forEach((it) => {
          const exists = mergedBank.some(
            (existing) =>
              existing.date === it.date &&
              existing.desc === it.desc &&
              existing.amount === it.amount &&
              existing.debit === it.debit &&
              existing.credit === it.credit
          );
          if (!exists) {
            mergedBank.push(it);
          }
        });
        
        group.card.forEach((it) => {
          const exists = mergedCard.some(
            (existing) =>
              existing.date === it.date &&
              existing.desc === it.desc &&
              existing.amount === it.amount &&
              (existing.cardCompany || '') === (it.cardCompany || '')
          );
          if (!exists) {
            mergedCard.push(it);
          }
        });
      }

      // 수입 및 고정비 성격 재계산
      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      mergedBank.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = mergedBank.concat(mergedCard);

      const record: MonthRecord = {
        month: m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems: mergedBank,
        cardItems: mergedCard,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };

      if (idx >= 0) {
        nextMonths[idx] = record;
      } else {
        nextMonths.push(record);
      }
      savedMonthNames.push(m);
    });

    nextMonths.sort((a, b) => (a.month > b.month ? 1 : -1));

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
    
    // 마지막 월 선택
    if (savedMonthNames.length > 0) {
      const sortedSaved = [...savedMonthNames].sort();
      setSelectedMonth(sortedSaved[sortedSaved.length - 1]);
    }

    setPendingData(null);
    showMsg(`성공적으로 [${savedMonthNames.sort().join(', ')}] 내역을 저장 및 대시보드에 보관했습니다. 이제 대시보드 및 현금흐름 분석에서 확인하실 수 있습니다!`, 'ok');
  };

  const deleteMonth = (mName: string) => {
    const next = loadedMonths.filter(m => m.month !== mName);
    setLoadedMonths(next);
    localStorage.setItem(STORE_KEY, JSON.stringify(next));
    if (selectedMonth === mName) {
      setSelectedMonth(next.length > 0 ? next[next.length - 1].month : null);
    }
    showMsg(`${mName} 내역이 정식 삭제되었습니다.`, 'warn');
  };

  const addTransactionToSavedMonth = (monthName: string, itemType: 'bank' | 'card') => {
    const nextMonths = loadedMonths.map((m) => {
      if (m.month !== monthName) return m;

      const newTx: Transaction = {
        date: `${monthName}-15`,
        desc: '새로운 ' + (itemType === 'bank' ? '통장' : '카드') + ' 내역',
        amount: 0,
        debit: itemType === 'bank' ? 0 : 0,
        credit: 0,
        cat: itemType === 'bank' ? 'income' : 'etc',
        type: itemType === 'bank' ? 'in' : 'var',
        detail: '',
        ...(itemType === 'card' ? { cardCompany: '기타카드' } : {})
      };

      const bankItems = itemType === 'bank' ? [newTx, ...m.bankItems] : m.bankItems;
      const cardItems = itemType === 'card' ? [newTx, ...m.cardItems] : m.cardItems;

      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      bankItems.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = bankItems.concat(cardItems);

      return {
        ...m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems,
        cardItems,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };
    });

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
    showMsg('새로운 내역이 추가되었습니다. 아래 리스트에서 상세 정보를 수정해 주세요!', 'ok');
  };

  const deleteTransactionFromSavedMonth = (monthName: string, itemType: 'bank' | 'card', index: number) => {
    if (!window.confirm('이 거래 내역을 정말 삭제하시겠습니까?')) return;

    const nextMonths = loadedMonths.map((m) => {
      if (m.month !== monthName) return m;

      const bankItems = itemType === 'bank' ? m.bankItems.filter((_, i) => i !== index) : m.bankItems;
      const cardItems = itemType === 'card' ? m.cardItems.filter((_, i) => i !== index) : m.cardItems;

      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      bankItems.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = bankItems.concat(cardItems);

      return {
        ...m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems,
        cardItems,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };
    });

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
    showMsg('거래 내역이 제거되었습니다.', 'warn');
  };

  const splitTransactionInSavedMonth = (monthName: string, itemType: 'bank' | 'card', index: number) => {
    const nextMonths = loadedMonths.map((m) => {
      if (m.month !== monthName) return m;

      const bankItems = [...m.bankItems];
      const cardItems = [...m.cardItems];

      if (itemType === 'bank') {
        const item = { ...bankItems[index] };
        const totalAmount = item.amount || 0;
        const half1 = Math.floor(totalAmount / 2);
        const half2 = totalAmount - half1;
        const sId = 'split_' + Date.now() + '_' + Math.random().toString(36).substring(2, 11);

        // 첫 번째 쪼개진 행
        item.amount = half1;
        item.splitId = sId;
        item.splitTotal = totalAmount;
        const isInc = item.cat === 'income' || item.cat === 'other_income';
        if (isInc) {
          item.credit = half1;
          item.debit = 0;
        } else {
          item.debit = half1;
          item.credit = 0;
        }
        item.detail = item.detail ? `${item.detail} (분할 1)` : `${item.desc} (분할 1)`;
        bankItems[index] = item;

        // 두 번째 쪼개진 행
        const newItem: Transaction = {
          ...item,
          amount: half2,
          splitId: sId,
          splitTotal: totalAmount,
          credit: isInc ? half2 : 0,
          debit: !isInc ? half2 : 0,
          detail: item.detail.replace('(분할 1)', '(분할 2)'),
        };
        bankItems.splice(index + 1, 0, newItem);
      } else {
        const item = { ...cardItems[index] };
        const totalAmount = item.amount || 0;
        const half1 = Math.floor(totalAmount / 2);
        const half2 = totalAmount - half1;
        const sId = 'split_' + Date.now() + '_' + Math.random().toString(36).substring(2, 11);

        item.amount = half1;
        item.splitId = sId;
        item.splitTotal = totalAmount;
        item.detail = item.detail ? `${item.detail} (분할 1)` : `${item.desc} (분할 1)`;
        cardItems[index] = item;

        const newItem: Transaction = {
          ...item,
          amount: half2,
          splitId: sId,
          splitTotal: totalAmount,
          detail: item.detail.replace('(분할 1)', '(분할 2)'),
        };
        cardItems.splice(index + 1, 0, newItem);
      }

      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      bankItems.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = bankItems.concat(cardItems);

      return {
        ...m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems,
        cardItems,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };
    });

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
    showMsg('내역이 분할되었습니다! 두 내역은 한 쌍으로 연동되며, 한쪽의 금액을 수정하면 다른 쪽 금액이 차액으로 자동 계산됩니다.', 'ok');
  };

  const editTransactionInSavedMonth = (
    monthName: string,
    itemType: 'bank' | 'card',
    index: number,
    field: keyof Transaction,
    value: any
  ) => {
    const nextMonths = loadedMonths.map((m) => {
      if (m.month !== monthName) return m;

      const bankItems = [...m.bankItems];
      const cardItems = [...m.cardItems];

      if (itemType === 'bank') {
        const item = { ...bankItems[index], [field]: value };
        if (field === 'detail') {
          const strVal = String(value || '');
          if (strVal.trim()) {
            const autoCat = categorize(strVal);
            if (autoCat && autoCat !== 'etc') {
              item.cat = autoCat;
              item.type = autoCat === 'card_payment' ? 'card_payment' : (CAT_TYPE[autoCat] || 'var');
              if (autoCat === 'income' || autoCat === 'other_income') {
                item.credit = item.amount || item.credit || 0;
                item.debit = 0;
              } else {
                item.debit = item.amount || item.debit || 0;
                item.credit = 0;
              }
            }
          }
        }
        if (field === 'cat') {
          item.type = value === 'card_payment' ? 'card_payment' : (CAT_TYPE[value] || 'var');
          if (value === 'income' || value === 'other_income') {
            item.credit = item.amount || item.credit || 0;
            item.debit = 0;
          } else {
            item.debit = item.amount || item.debit || 0;
            item.credit = 0;
          }
        } else if (field === 'amount') {
          const num = Number(value) || 0;
          item.amount = num;
          if (item.cat === 'income' || item.cat === 'other_income') {
            item.credit = num;
            item.debit = 0;
          } else {
            item.debit = num;
            item.credit = 0;
          }

          // 연동된 분할 거래 차액 실시간 갱신
          if (item.splitId && item.splitTotal) {
            const otherIdx = bankItems.findIndex((it, idx) => idx !== index && it.splitId === item.splitId);
            if (otherIdx >= 0) {
              const otherItem = { ...bankItems[otherIdx] };
              const remainingAmount = Math.max(0, item.splitTotal - num);
              otherItem.amount = remainingAmount;
              if (otherItem.cat === 'income' || otherItem.cat === 'other_income') {
                otherItem.credit = remainingAmount;
                otherItem.debit = 0;
              } else {
                otherItem.debit = remainingAmount;
                otherItem.credit = 0;
              }
              bankItems[otherIdx] = otherItem;
            }
          }
        }
        bankItems[index] = item;
      } else {
        const item = { ...cardItems[index], [field]: value };
        if (field === 'detail') {
          const strVal = String(value || '');
          if (strVal.trim()) {
            const autoCat = categorize(strVal);
            if (autoCat && autoCat !== 'etc') {
              item.cat = autoCat;
              item.type = CAT_TYPE[autoCat] || 'var';
            }
          }
        }
        if (field === 'cat') {
          item.type = CAT_TYPE[value] || 'var';
        } else if (field === 'amount') {
          const num = Number(value) || 0;
          item.amount = num;

          // 연동된 분할 거래 차액 실시간 갱신 (카드)
          if (item.splitId && item.splitTotal) {
            const otherIdx = cardItems.findIndex((it, idx) => idx !== index && it.splitId === item.splitId);
            if (otherIdx >= 0) {
              const otherItem = { ...cardItems[otherIdx] };
              const remainingAmount = Math.max(0, item.splitTotal - num);
              otherItem.amount = remainingAmount;
              cardItems[otherIdx] = otherItem;
            }
          }
        }
        cardItems[index] = item;
      }

      let income = 0, loan = 0, pension = 0, insurance = 0, utilities = 0;
      bankItems.forEach((it) => {
        if (it.cat === 'income' || it.cat === 'other_income') income += it.credit || it.amount;
        else if (it.cat === 'loan') loan += it.amount;
        else if (it.cat === 'pension') pension += it.amount;
        else if (it.cat === 'insurance') insurance += it.amount;
        else if (it.cat === 'utilities') utilities += it.amount;
      });

      const allItems = bankItems.concat(cardItems);

      return {
        ...m,
        income,
        loan,
        pension,
        insurance,
        utilities,
        bankItems,
        cardItems,
        items: allItems.filter(it => it.cat !== 'income' && it.cat !== 'other_income')
      };
    });

    setLoadedMonths(nextMonths);
    localStorage.setItem(STORE_KEY, JSON.stringify(nextMonths));
  };

  const loadSampleData = () => {
    const samples: MonthRecord[] = [
      {
        month: '2025-04',
        income: 6500000, loan: 1500000, pension: 600000, insurance: 320000, utilities: 195000,
        bankItems: [
          { date: '2025-04-01', desc: '급여입금', amount: 6500000, debit: 0, credit: 6500000, cat: 'income', type: 'in' },
          { date: '2025-04-05', desc: '주택담보대출원리금', amount: 1500000, debit: 1500000, credit: 0, cat: 'loan', type: 'asset' },
          { date: '2025-04-07', desc: '연금저축납입', amount: 600000, debit: 600000, credit: 0, cat: 'pension', type: 'asset' },
          { date: '2025-04-10', desc: '생명보험료', amount: 220000, debit: 220000, credit: 0, cat: 'insurance', type: 'fixed' },
          { date: '2025-04-10', desc: '자동차보험', amount: 100000, debit: 100000, credit: 0, cat: 'insurance', type: 'fixed' },
          { date: '2025-04-15', desc: '관리비', amount: 120000, debit: 120000, credit: 0, cat: 'utilities', type: 'fixed' },
          { date: '2025-04-15', desc: 'KT인터넷통신', amount: 75000, debit: 75000, credit: 0, cat: 'utilities', type: 'fixed' },
        ],
        cardItems: [
          { date: '2025-04-03', desc: '스타벅스', amount: 52000, debit: 52000, credit: 0, cat: 'food', type: 'var' },
          { date: '2025-04-07', desc: '이마트', amount: 142000, debit: 142000, credit: 0, cat: 'market', type: 'var' },
          { date: '2025-04-09', desc: 'GS주유소', amount: 88000, debit: 88000, credit: 0, cat: 'transport', type: 'var' },
          { date: '2025-04-12', desc: '배달앱', amount: 95000, debit: 95000, credit: 0, cat: 'food', type: 'var' },
          { date: '2025-04-14', desc: '넷플릭스 단독', amount: 17000, debit: 17000, credit: 0, cat: 'leisure', type: 'var' },
          { date: '2025-04-18', desc: '헬스장PT', amount: 88000, debit: 88000, credit: 0, cat: 'leisure', type: 'var' },
          { date: '2025-04-22', desc: 'CGV영화', amount: 26000, debit: 26000, credit: 0, cat: 'leisure', type: 'var' },
          { date: '2025-04-25', desc: '올리브영', amount: 45000, debit: 45000, credit: 0, cat: 'beauty', type: 'var' },
        ],
        items: []
      },
      {
        month: '2025-05',
        income: 6500000, loan: 1500000, pension: 600000, insurance: 320000, utilities: 210000,
        bankItems: [
          { date: '2025-05-01', desc: '급여입금', amount: 6500000, debit: 0, credit: 6500000, cat: 'income', type: 'in' },
          { date: '2025-05-05', desc: '주택담보대출원리금', amount: 1500000, debit: 1500000, credit: 0, cat: 'loan', type: 'asset' },
          { date: '2025-05-07', desc: '연금저축납입', amount: 600000, debit: 600000, credit: 0, cat: 'pension', type: 'asset' },
          { date: '2025-05-10', desc: '생명보험료', amount: 220000, debit: 220000, credit: 0, cat: 'insurance', type: 'fixed' },
          { date: '2025-05-10', desc: '자동차보험', amount: 100000, debit: 100000, credit: 0, cat: 'insurance', type: 'fixed' },
          { date: '2025-05-15', desc: '관리비', amount: 135000, debit: 135000, credit: 0, cat: 'utilities', type: 'fixed' },
          { date: '2025-05-15', desc: 'KT인터넷통신', amount: 75000, debit: 75000, credit: 0, cat: 'utilities', type: 'fixed' },
        ],
        cardItems: [
          { date: '2025-05-04', desc: '스타벅스', amount: 38000, debit: 38000, credit: 0, cat: 'food', type: 'var' },
          { date: '2025-05-08', desc: '대한항공항공권', amount: 450000, debit: 450000, credit: 0, cat: 'travel', type: 'var' },
          { date: '2025-05-09', desc: '제주호텔숙박', amount: 320000, debit: 320000, credit: 0, cat: 'travel', type: 'var' },
          { date: '2025-05-11', desc: '이마트', amount: 158000, debit: 158000, credit: 0, cat: 'market', type: 'var' },
          { date: '2025-05-14', desc: 'GS주유소', amount: 102000, debit: 102000, credit: 0, cat: 'transport', type: 'var' },
          { date: '2025-05-18', desc: '배달지출앱', amount: 62000, debit: 62000, credit: 0, cat: 'food', type: 'var' },
          { date: '2025-05-20', desc: '넷플릭스', amount: 17000, debit: 17000, credit: 0, cat: 'leisure', type: 'var' },
          { date: '2025-05-25', desc: '스크린골프', amount: 180000, debit: 180000, credit: 0, cat: 'leisure', type: 'var' },
        ],
        items: []
      }
    ];

    samples.forEach((s) => {
      s.items = s.bankItems.concat(s.cardItems).filter(it => it.cat !== 'income');
    });

    setLoadedMonths(samples);
    localStorage.setItem(STORE_KEY, JSON.stringify(samples));
    setSelectedMonth('2025-05');
    showMsg('가상 2개월 데이터 샘플이 정상 복구되어 탑재되었습니다.', 'ok');
  };

  const downloadTemplate = () => {
    const wb = XLSX.utils.book_new();

    const bankData = [
      ['날짜', '적요', '출금(원)', '입금(원)'],
      ['2025-06-01', '급여입금', '', '6500000'],
      ['2025-06-05', '주택담보대출원리금', '1500000', ''],
      ['2025-06-07', '연금저축납입', '60000', ''],
      ['2025-06-10', '생명보험료', '220000', ''],
      ['2025-06-10', '자동차보험', '100000', ''],
      ['2025-06-15', '관리비', '120000', ''],
      ['2025-06-15', 'KT인터넷통신', '75000', ''],
      ['2025-06-25', '우리카드결제', '850000', ''],
      ['2025-06-25', '하나카드결제', '620000', ''],
      ['', '', '', ''],
      ['※ 카드사 결제 출금은 적요에 카드사명을 포함하면 자동으로 잡힙니다 (예: 우리카드결제, 하나카드...)', '', '', ''],
      ['※ 수동 송금 등은 분석 대기 화면에서 카테고리를 [카드대금 납부]로 직접 바꿀 수 있습니다!', '', '', ''],
      ['※ 이 샘플 행들은 지우고 실제 내역을 붙여넣으세요', '', '', ''],
    ];

    const cardData = [
      ['날짜', '가맹점명', '금액(원)', '카드사', '비고'],
      ['2025-06-03', '스타벅스', '7500', '우리카드', ''],
      ['2025-06-05', 'GS주유소', '85000', '우리카드', ''],
      ['2025-06-08', '이마트', '125000', '우리카드', ''],
      ['2025-06-10', '배달지출앱', '38000', '우리카드', ''],
      ['2025-06-15', 'CGV영화관', '26000', '우리카드', ''],
      ['2025-06-18', '올리브영', '45000', '우리카드', ''],
      ['2025-06-20', '식당', '52000', '우리카드', ''],
      ['2025-06-22', '헬스장', '88000', '우리카드', ''],
      ['2025-06-04', '넷플릭스', '17000', '하나카드', ''],
      ['2025-06-07', '항공권', '320000', '하나카드', ''],
      ['2025-06-12', '호텔숙박', '250000', '하나카드', ''],
      ['2025-06-19', '마트', '142000', '하나카드', ''],
      ['2025-06-23', '카페', '12000', '하나카드', ''],
      ['', '', '', '', ''],
      ['※ 카드사 열(4번째 열)에 특정 카드사명을 입력하면 해당 내역으로 개별 구분 및 집계됩니다.', '', '', '', ''],
      ['※ 여러 카드사의 내역을 이 하나의 시트에 모아서 작성해 한 번에 업로드할 수 있습니다.', '', '', '', ''],
      ['※ 시트명을 바꾸지 마세요 (카드내역)', '', '', '', ''],
    ];

    const wsBank = XLSX.utils.aoa_to_sheet(bankData);
    const wsCard = XLSX.utils.aoa_to_sheet(cardData);

    wsBank['!cols'] = [{ wch: 14 }, { wch: 26 }, { wch: 14 }, { wch: 14 }];
    wsCard['!cols'] = [{ wch: 14 }, { wch: 26 }, { wch: 14 }, { wch: 14 }, { wch: 18 }];

    XLSX.utils.book_append_sheet(wb, wsBank, '통장내역');
    XLSX.utils.book_append_sheet(wb, wsCard, '카드내역');

    try {
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = '현금흐름_거래내역양식.xlsx';
      a.target = '_blank';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showMsg('엑셀 양식 다운로드를 시도했습니다. 다운로드 창이 열리지 않을 경우 우측 상단의 [새 탭에서 열기]를 눌러 시도해 보세요.', 'ok');
    } catch (err) {
      console.error(err);
      try {
        XLSX.writeFile(wb, '현금흐름_거래내역양식.xlsx');
        showMsg('엑셀 양식을 다운로드했습니다.', 'ok');
      } catch (writeErr) {
        console.error(writeErr);
        showMsg('브라우저 보안으로 차단되었습니다. 우측 상단의 [새 탭에서 열기] 버튼을 눌러 새 홈에서 다시 다운로드해 주세요.', 'danger');
      }
    }
  };

  // ═══════════════════════════════════════════════
  // 실시간 다이나믹 대시보드 구조 도출
  // ═══════════════════════════════════════════════
  const currentMonthRecord = useMemo(() => {
    return loadedMonths.find(m => m.month === selectedMonth) || null;
  }, [loadedMonths, selectedMonth]);

  const bankSearchMatched = useMemo(() => {
    if (!currentMonthRecord) return [];
    return currentMonthRecord.bankItems
      .map((it, idx) => ({ it, originalIdx: idx }))
      .filter(({ it }) => {
        // 대분목 카테고리 필터 적용
        if (selectedCategoryFilter !== 'all') {
          if (it.cat !== selectedCategoryFilter) return false;
        }

        if (!dbSearch.trim()) return true;
        const searchLower = dbSearch.toLowerCase();
        return (
          it.desc.toLowerCase().includes(searchLower) ||
          (it.detail || '').toLowerCase().includes(searchLower) ||
          (CAT_LABEL[it.cat] || '').toLowerCase().includes(searchLower)
        );
      });
  }, [currentMonthRecord, dbSearch, selectedCategoryFilter]);

  const availableCardCompanies = useMemo(() => {
    if (!currentMonthRecord) return [];
    const cos = currentMonthRecord.cardItems
      .map(it => it.cardCompany || '기타카드')
      .filter(Boolean);
    return Array.from(new Set(cos)).sort();
  }, [currentMonthRecord]);

  const availableCategories = useMemo(() => {
    if (!currentMonthRecord) return [];
    const items = dbEditTab === 'bank' ? currentMonthRecord.bankItems : currentMonthRecord.cardItems;
    const cats = items.map(it => it.cat || 'etc').filter(Boolean);
    return Array.from(new Set(cats)).sort((a, b) => {
      if (a === 'etc') return 1;
      if (b === 'etc') return -1;
      return a.localeCompare(b);
    });
  }, [currentMonthRecord, dbEditTab]);

  const cardSearchMatched = useMemo(() => {
    if (!currentMonthRecord) return [];
    return currentMonthRecord.cardItems
      .map((it, idx) => ({ it, originalIdx: idx }))
      .filter(({ it }) => {
        // 카드사 퀵 필터 적용
        if (selectedCardCompanyFilter !== 'all') {
          const itemCo = it.cardCompany || '기타카드';
          if (itemCo !== selectedCardCompanyFilter) return false;
        }

        // 대분목 카테고리 필터 적용
        if (selectedCategoryFilter !== 'all') {
          if (it.cat !== selectedCategoryFilter) return false;
        }

        if (!dbSearch.trim()) return true;
        const searchLower = dbSearch.toLowerCase();
        return (
          it.desc.toLowerCase().includes(searchLower) ||
          (it.detail || '').toLowerCase().includes(searchLower) ||
          (CAT_LABEL[it.cat] || '').toLowerCase().includes(searchLower) ||
          (it.cardCompany || '').toLowerCase().includes(searchLower)
        );
      });
  }, [currentMonthRecord, dbSearch, selectedCardCompanyFilter, selectedCategoryFilter]);

  const dashboardData = useMemo(() => {
    if (!currentMonthRecord) return null;

    const cur = currentMonthRecord;
    const fixed = (cur.loan || 0) + (cur.pension || 0) + (cur.insurance || 0) + (cur.utilities || 0);
    const allTx = (cur.bankItems || []).concat(cur.cardItems || []);
    const varItems = allTx.filter(it => it.type === 'var' || CAT_TYPE[it.cat] === 'var');
    const varTotal = varItems.reduce((s, i) => s + i.amount, 0);
    const free = cur.income - fixed - varTotal;

    const fRatio = cur.income ? Math.round(fixed / cur.income * 100) : 0;
    const vRatio = cur.income ? Math.round(varTotal / cur.income * 100) : 0;
    const frRatio = cur.income ? Math.round(free / cur.income * 100) : 0;

    // 카테고리 맵
    const catTotals: Record<string, number> = {};
    varItems.forEach((i) => {
      catTotals[i.cat] = (catTotals[i.cat] || 0) + i.amount;
    });
    const sortedCats = Object.keys(catTotals).sort((a, b) => catTotals[b] - catTotals[a]);

    // 다이어트 어드바이스
    const advices = [];
    const travelAmt = varItems.filter(i => i.cat === 'travel').reduce((s, i) => s + i.amount, 0);
    const foodAmt = varItems.filter(i => i.cat === 'food').reduce((s, i) => s + i.amount, 0);

    if (cur.income && travelAmt > cur.income * 0.1) {
      advices.push({ cls: 'alert-warn', msg: `여행·레저 ${fmt(travelAmt)} (소득의 ${Math.round(travelAmt / cur.income * 100)}%) — CMA 여행 별도 통장으로 개별 관리 및 격리 처방 권장` });
    }
    if (cur.income && foodAmt > cur.income * 0.08) {
      advices.push({ cls: 'alert-warn', msg: `식음료 ${fmt(foodAmt)} — 일상 소식 및 외식·배달 절감 여력이 높음` });
    }
    if (free < 0) {
      advices.push({ cls: 'alert-danger', msg: `지출 과다로 소득 전액 상회 — 가용 자금 위기. 즉각적인 변동 소비 중단 제언` });
    } else if (frRatio >= 15) {
      advices.push({ cls: 'alert-ok', msg: `가용자금 ${frRatio}%로 매우 건전 — 잉여금은 적립식 펀드 혹은 비상 파킹통장 이동 추천` });
    }
    if (advices.length === 0) {
      advices.push({ cls: 'alert-ok', msg: '이번 달 현금흐름 특이 징후 없음 — 지향적인 현 가이드라인 유지 가능' });
    }

    // 카드사별 합계 집계
    const cardTotals: Record<string, number> = {};
    cur.cardItems.forEach((it) => {
      const co = it.cardCompany || '기타카드';
      cardTotals[co] = (cardTotals[co] || 0) + it.amount;
    });

    // 통장에서 빠져나간 카드대금 출금내역 집계
    const bankCardPayments: { desc: string; date: string; amount: number; cardCompany: string }[] = [];
    cur.bankItems.forEach((it) => {
      if (it.cat === 'card_payment') {
        bankCardPayments.push({
          desc: it.detail || it.desc,
          date: it.date || '',
          amount: it.debit || it.amount,
          cardCompany: it.cardCompany || '기타카드'
        });
      }
    });

    return {
      fixed,
      varTotal,
      free,
      fRatio,
      vRatio,
      frRatio,
      catTotals,
      sortedCats,
      advices,
      cardTotals,
      bankCardPayments
    };
  }, [currentMonthRecord]);

  // ═══════════════════════════════════════════════
  // 실시간 다이나믹 대화형 시뮬레이터 연산 로직들
  // ═══════════════════════════════════════════════

  // 1. 차량 리스 vs 할부 연산
  const leaseResults = useMemo(() => {
    const inc = profile ? profile.avgIncome : 6500000;
    const net = leaseMonthly - leaseFuel;
    const downAmt = leaseCarPrice * (leaseDownRate / 100);
    const loan = leaseCarPrice - downAmt;
    const mr = (leaseRate / 100) / 12;
    
    const instM = mr === 0 
      ? loan / leaseTerm 
      : loan * (mr * Math.pow(1 + mr, leaseTerm)) / (Math.pow(1 + mr, leaseTerm) - 1);

    const saving = (downAmt + instM * leaseTerm) - (leaseMonthly * leaseTerm);
    const dr = Math.round(net / inc * 100);

    const emgExpense = profile ? (profile.avgFixed + profile.avgVar) : 4000000;
    const free = profile ? profile.avgFree : 1500000; // 가용 자금 기본값 150만 원

    // 가용 자금 대비 차량 리스 한도 등급 기준
    const recSafeLimit = Math.max(0, Math.round(free * 0.2));
    const recNormalLimit = Math.max(0, Math.round(free * 0.4));
    const recBorderLimit = Math.max(0, Math.round(free * 0.6));

    let recStatus: 'safe' | 'balanced' | 'borderline' | 'danger' = 'safe';
    let recDesc = '';
    let recColor = 'text-[#00C48C]';
    let recBgColor = 'bg-[#00C48C]/10 border-[#00C48C]/20';

    if (net <= recSafeLimit) {
      recStatus = 'safe';
      recDesc = '내 현금흐름과 소비 성향 기준 "초안전 추천 범위"에 속합니다. 매월 가용 금액의 20% 미만을 사용하여 재무 기둥과 미래 준비(저축/투자)에 거의 영향을 주지 않는 우수한 차량 운용 규격을 지키고 계십니다.';
      recColor = 'text-[#00C48C]';
      recBgColor = 'bg-[#00C48C]/10 border-[#00C48C]/20';
    } else if (net <= recNormalLimit) {
      recStatus = 'balanced';
      recDesc = '내 소비 성향 대비 "적정 균형 범위"에 위치해 만족도와 지출 저축 밸런스가 조화로운 상태입니다. 월 가용 자금의 20%~40% 사이이므로 평시 자산 회전에 지장이 없습니다.';
      recColor = 'text-[#00D4FF]';
      recBgColor = 'bg-[#00D4FF]/10 border-[#00D4FF]/20';
    } else if (net <= recBorderLimit) {
      recStatus = 'borderline';
      recDesc = '차 운영비가 "타협 한계 경계선"에 걸쳐있습니다. 월 가용 잉여력의 40%~60%가 차량 고정성 자금으로 소실되므로 저축 목표를 하향 조정하거나, 다른 생활비/변동 지출 영역을 축소해야만 합니다.';
      recColor = 'text-[#F0B429]';
      recBgColor = 'bg-[#F0B429]/10 border-[#F0B429]/20';
    } else {
      recStatus = 'danger';
      recDesc = '가용 자금 대비 차량 실질 유지비가 "위험 한도"를 초과했습니다! 월 잉여 가용자금의 60%를 초과하는 과도한 부담이며, 마이너스 통장 적자 축적이나 자산안전 완충망 고갈이 우려되니 리스 요금을 적극 조절해 주십시오.';
      recColor = 'text-[#FF5C5C]';
      recBgColor = 'bg-[#FF5C5C]/10 border-[#FF5C5C]/20';
    }

    const freeRatio = free > 0 ? Math.round(net / free * 100) : 100;

    return {
      net,
      downAmt,
      instM,
      saving,
      dr,
      riskLevel: dr > 20 ? 'danger' : dr > 15 ? 'warn' : 'ok',
      leasePostFixedRatio: Math.round(((profile?.avgFixed || 2500000) + net) / inc * 100),
      leasePostFree: inc - (profile?.avgFixed || 2500000) - (profile?.avgVar || 1500000) - net,
      free,
      recSafeLimit,
      recNormalLimit,
      recBorderLimit,
      recStatus,
      recDesc,
      recColor,
      recBgColor,
      freeRatio
    };
  }, [leaseMonthly, leaseFuel, leaseTerm, leaseCarPrice, leaseRate, leaseDownRate, profile]);

  // 2. 대출 금리 변동 연산
  const rateResults = useMemo(() => {
    const inc = profile ? profile.avgIncome : 6500000;
    const calcMp = (b: number, r: number, y: number) => {
      const mr = (r / 100) / 12;
      const n = y * 12;
      if (mr === 0) return b / n;
      return b * (mr * Math.pow(1 + mr, n)) / (Math.pow(1 + mr, n) - 1);
    };

    const mc = calcMp(rateBal, rateCurr, rateYr);
    const mu = calcMp(rateBal, rateUp, rateYr);
    const md = calcMp(rateBal, rateDn, rateYr);

    const dti = Math.round(mc / inc * 100);
    const dtiU = Math.round(mu / inc * 100);

    return {
      mc,
      mu,
      md,
      dti,
      dtiU,
      addInterest: (mu - mc) * rateYr * 12,
      riskLevel: dtiU > 50 ? 'danger' : dtiU > 40 ? 'warn' : 'ok'
    };
  }, [rateBal, rateYr, rateCurr, rateUp, rateDn, profile]);

  // 3. 연봉 인상 연산
  const salaryResults = useMemo(() => {
    const fixed = profile ? profile.avgFixed : 2600000;
    const varExp = profile ? profile.avgVar : 1400000;

    const calcNet = (g: number) => (g * 0.835) / 12;
    const calcFv = (g: number, r: number, n: number) => g * Math.pow(1 + r / 100, n);

    const rows = [];
    for (let y = 1; y <= salaryYrs; y++) {
      const gL = calcFv(salaryGross, salaryLow, y);
      const gM = calcFv(salaryGross, salaryMid, y);
      const gH = calcFv(salaryGross, salaryHigh, y);

      const nL = calcNet(gL);
      const nM = calcNet(gM);
      const nH = calcNet(gH);

      rows.push({
        year: y,
        lowNet: nL,
        lowFree: nL - fixed - varExp,
        midNet: nM,
        midFree: nM - fixed - varExp,
        highNet: nH,
        highFree: nH - fixed - varExp
      });
    }

    const finalRow = rows[rows.length - 1] || { lowFree: 0, midFree: 0, highFree: 0 };

    return {
      rows,
      finalL: finalRow.lowFree,
      finalM: finalRow.midFree,
      finalH: finalRow.highFree
    };
  }, [salaryGross, salaryLow, salaryMid, salaryHigh, salaryYrs, profile]);

  // 4. 비상금 연산
  const emgResults = useMemo(() => {
    const inc = profile ? profile.avgIncome : 6500000;
    const expense = profile ? (profile.avgFixed + profile.avgVar) : 4000000;
    const target = expense * emgMult;

    const mr = (emgRate / 100) / 12;
    let months = 0;
    let bal = emgCurrent;

    if (bal < target && emgSave > 0) {
      while (bal < target && months < 600) {
        bal = bal * (1 + mr) + emgSave;
        months++;
      }
    }

    const interest = Math.max(0, bal - target - (months * emgSave));

    const roadmap = [];
    const points = [1, 3, 6, 12];
    for (const mo of points) {
      let b = emgCurrent;
      for (let m = 0; m < mo; m++) {
        b = b * (1 + mr) + emgSave;
      }
      roadmap.push({ mo, bal: b });
    }

    return {
      target,
      months,
      interest,
      roadmap,
      achieved: emgCurrent >= target,
      ratio: Math.min(100, Math.round(emgCurrent / target * 100)),
      saveRatio: Math.round(emgSave / inc * 100)
    };
  }, [emgCurrent, emgMult, emgSave, emgRate, profile]);

  // 5. 연금 수령 연산
  const penResults = useMemo(() => {
    const yrs = Math.max(1, penRetire - penAge);
    const calcFv = (c: number, mo: number, r: number, y: number) => {
      const mr = (r / 100) / 12;
      const n = y * 12;
      if (mr === 0) return c + mo * n;
      return c * Math.pow(1 + mr, n) + mo * (Math.pow(1 + mr, n) - 1) / mr;
    };

    const calcDraw = (a: number, r: number, y: number) => {
      const mr = (r / 100) / 12;
      const n = y * 12;
      if (mr === 0) return a / n;
      return a * mr / (1 - Math.pow(1 + mr, -n));
    };

    const fL = calcFv(penCurr, penMonthly, penRL, yrs);
    const fM = calcFv(penCurr, penMonthly, penRM, yrs);
    const fH = calcFv(penCurr, penMonthly, penRH, yrs);

    const dL = calcDraw(fL, penRL * 0.5, penPeriod);
    const dM = calcDraw(fM, penRM * 0.5, penPeriod);
    const dH = calcDraw(fH, penRH * 0.5, penPeriod);

    return {
      yrs,
      fL,
      fM,
      fH,
      dL,
      dM,
      dH,
      totalPaid: penMonthly * yrs * 12 + penCurr
    };
  }, [penAge, penRetire, penPeriod, penCurr, penMonthly, penRL, penRM, penRH]);

  // 6. 투자 연산
  const invResults = useMemo(() => {
    const calcFv = (s: number, mo: number, r: number, y: number) => {
      const mr = (r / 100) / 12;
      const n = y * 12;
      if (mr === 0) return s + mo * n;
      return s * Math.pow(1 + mr, n) + mo * (Math.pow(1 + mr, n) - 1) / mr;
    };

    const calcGoalMonths = (s: number, mo: number, r: number, g: number) => {
      const mr = (r / 100) / 12;
      let b = s;
      let m = 0;
      if (mo <= 0 && s * (1 + mr) <= s) return null;
      while (b < g && m < 600) {
        b = b * (1 + mr) + mo;
        m++;
      }
      return b >= g ? m : null;
    };

    const totalIn = invSeed + invMonthly * invYrs * 12;
    const fL = calcFv(invSeed, invMonthly, invRL, invYrs);
    const fM = calcFv(invSeed, invMonthly, invRM, invYrs);
    const fH = calcFv(invSeed, invMonthly, invRH, invYrs);

    // 5년 단위 도표 생성
    const intervals = [];
    for (let y = 5; y <= invYrs; y += 5) {
      intervals.push({
        y,
        l: calcFv(invSeed, invMonthly, invRL, y),
        m: calcFv(invSeed, invMonthly, invRM, y),
        h: calcFv(invSeed, invMonthly, invRH, y)
      });
    }
    if (invYrs % 5 !== 0) {
      intervals.push({
        y: invYrs,
        l: fL,
        m: fM,
        h: fH
      });
    }

    const gL = calcGoalMonths(invSeed, invMonthly, invRL, invGoal);
    const gM = calcGoalMonths(invSeed, invMonthly, invRM, invGoal);
    const gH = calcGoalMonths(invSeed, invMonthly, invRH, invGoal);

    const fmtYearMonth = (m: number | null) => {
      if (m === null) return '예상 범위 내 달성 불안정';
      const y = Math.floor(m / 12);
      const rm = m % 12;
      return `${y}년 ${rm}개월`;
    };

    return {
      fL,
      fM,
      fH,
      totalIn,
      intervals,
      gLText: fmtYearMonth(gL),
      gMText: fmtYearMonth(gM),
      gHText: fmtYearMonth(gH),
      gLSuccess: gL !== null,
      gMSuccess: gM !== null,
      gHSuccess: gH !== null
    };
  }, [invSeed, invMonthly, invGoal, invRL, invRM, invRH, invYrs]);

  // ═══════════════════════════════════════════════
  // 🤖 AI 스튜디오 정밀 현금흐름 진단 API 호출
  // ═══════════════════════════════════════════════
  const requestAiAnalysis = async () => {
    if (!currentMonthRecord || !dashboardData) {
      showMsg('분석할 월 거래 데이터를 선택해 주세요.', 'warn');
      return;
    }

    setAiLoading(true);
    setAiError(null);
    setAiReport(null);

    const mappedCategories: Record<string, number> = {};
    Object.entries(dashboardData.catTotals).forEach(([cat, val]) => {
      mappedCategories[CAT_LABEL[cat] || cat] = val;
    });

    const payload = {
      month: currentMonthRecord.month,
      income: currentMonthRecord.income,
      fixedExpenses: {
        total: dashboardData.fixed,
        loan: currentMonthRecord.loan,
        pension: currentMonthRecord.pension,
        insurance: currentMonthRecord.insurance,
        utilities: currentMonthRecord.utilities
      },
      variableExpenses: dashboardData.varTotal,
      byCategory: mappedCategories,
      byCard: dashboardData.cardTotals,
      simulators: {
        lease: {
          monthly: leaseMonthly,
          fuel: leaseFuel,
          term: leaseTerm,
          price: leaseCarPrice
        },
        emergency: {
          current: emgCurrent,
          target: emgResults.target,
          saveAmt: emgSave
        },
        pension: {
          current: penCurr,
          wishAmt: penResults.dL // 보수 예측값 기준 참고
        }
      }
    };

    try {
      const response = await fetch('/api/analyze', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });

      const resData = await response.json();
      if (!response.ok) {
        throw new Error(resData.error || '진단 중 오류 발생');
      }

      setAiReport(resData.analysis);
      showMsg('AI 현금흐름 정밀 진단서 배포 완료!', 'ok');
    } catch (err: any) {
      console.error(err);
      setAiError(err.message || '인프라 불안정으로 진단을 수행할 수 없었습니다. 잠시 후 시도해 주세요.');
    } finally {
      setAiLoading(false);
    }
  };

  return (
    <div className="shell">
      {/* 사이드바 */}
      <aside className="sidebar">
        <div className="logo">
          <div className="logo-mark">Cashflow</div>
          <div className="logo-title">내 재무 분석</div>
        </div>
        
        <div className="nav-section">
          <div className="nav-label">데이터</div>
          
          <button 
            onClick={() => setActivePage('input')} 
            className={`w-full text-left nav-item ${activePage === 'input' ? 'active' : ''}`}
          >
            <PlusCircle className="mr-2" size={16} />
            내역 입력
            <span className="nav-badge" id="badge-months">{loadedMonths.length}</span>
          </button>
          
          <button 
            onClick={() => setActivePage('dashboard')} 
            className={`w-full text-left nav-item ${activePage === 'dashboard' ? 'active' : ''}`}
          >
            <LayoutDashboard className="mr-2" size={16} />
            현금흐름 현황
          </button>
        </div>

        <div className="nav-section">
          <div className="nav-label">시뮬레이터</div>
          
          <button 
            onClick={() => setActivePage('lease')}  
            className={`w-full text-left nav-item ${activePage === 'lease' ? 'active' : ''}`}
          >
            <Car className="mr-2" size={16} />
            차량 리스 vs 할부
          </button>
          
          <button 
            onClick={() => setActivePage('rate')} 
            className={`w-full text-left nav-item ${activePage === 'rate' ? 'active' : ''}`}
          >
            <TrendingUp className="mr-2" size={16} />
            대출 금리 변동
          </button>
          
          <button 
            onClick={() => setActivePage('salary')} 
            className={`w-full text-left nav-item ${activePage === 'salary' ? 'active' : ''}`}
          >
            <Clock className="mr-2" size={16} />
            연봉 인상 시나리오
          </button>
          
          <button 
            onClick={() => setActivePage('emergency')} 
            className={`w-full text-left nav-item ${activePage === 'emergency' ? 'active' : ''}`}
          >
            <PiggyBank className="mr-2" size={16} />
            비상금 적립 계획
          </button>
          
          <button 
            onClick={() => setActivePage('pension')} 
            className={`w-full text-left nav-item ${activePage === 'pension' ? 'active' : ''}`}
          >
            <Wallet className="mr-2" size={16} />
            연금 수령액 예측
          </button>
          
          <button 
            onClick={() => setActivePage('invest')} 
            className={`w-full text-left nav-item ${activePage === 'invest' ? 'active' : ''}`}
          >
            <TrendingUp className="mr-2" size={16} />
            투자 수익률
          </button>
        </div>

        <div className="sidebar-footer">
          내 데이터 기반 맞춤 시뮬레이션<br />데이터는 브라우저 기기에만 정밀 격리 저장해
        </div>
      </aside>

      {/* 메인 콘텐츠 영역 */}
      <main className="main">
        {/* 알림 메시지 배너 */}
        {msg && (
          <div className={`alert alert-${msg.type} flex items-center gap-3 animate-fade-in`}>
            <AlertCircle size={16} />
            <span>{msg.text}</span>
          </div>
        )}

        {/* ──────── 1. 내역 입력 ──────── */}
        {activePage === 'input' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Data Entry</div>
              <h1 className="page-title">내역 입력</h1>
              <p className="page-desc">엑셀 양식에 통장·카드 거래내역을 양식 시트대로 채워넣고 업로드하세요</p>
            </div>

            {/* 업로드 카드 */}
            <div className="card">
              <div className="card-title">파일 업로드 (엑셀 또는 PDF 통장/카드내역서)</div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 items-end">
                <div>
                  <div className="text-xs text-[#8BA3BC] mb-2 font-medium">거래내역 파일 (.xlsx, .xls, .pdf)</div>
                  <label 
                    id="upload-label"
                    onDragOver={handleDragOver}
                    onDrop={handleDrop}
                    className="flex flex-col items-center justify-center p-8 border-1.5 border-dashed border-[#00D4FF]/30 hover:border-[#00D4FF] rounded-xl cursor-pointer transition-all bg-[#0A1628] relative overflow-hidden"
                  >
                    {isPdfProcessing ? (
                      <Loader2 className="animate-spin text-[#00D4FF] mb-2" size={32} />
                    ) : (
                      <FileSpreadsheet className="text-[#00D4FF] mb-2" size={32} />
                    )}
                    <span className="text-xs text-[#8BA3BC] text-center" id="upload-label-text">
                      {isPdfProcessing 
                        ? 'AI가 PDF 문서 내 보관된 입출금/결제 내역을 꼼꼼하게 읽어와 전산화하는 중입니다...' 
                        : pendingData 
                          ? `[${getPendingMonths.join(', ')}] 데이터 임시 대기 중` 
                          : '클릭하거나 엑셀 또는 PDF 명세서를 이 곳에 드래그하세요'}
                    </span>
                    <input 
                      type="file" 
                      accept=".xlsx, .xls, .pdf" 
                      className="hidden" 
                      disabled={isPdfProcessing}
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (file) handleFile(file);
                      }}
                    />
                  </label>
                  <div className="flex justify-between items-center mt-2 px-1 gap-2">
                    <label className="flex items-center gap-1.5 cursor-pointer text-xs text-[#8BA3BC] hover:text-white select-none">
                      <input 
                        type="checkbox" 
                        checked={appendMode}
                        onChange={(e) => setAppendMode(e.target.checked)}
                        className="rounded border-[#00D4FF]/30 text-[#00D4FF] focus:ring-0 focus:ring-offset-0 bg-[#0A1628] w-3.5 h-3.5"
                      />
                      <span>업로드 시 기존 대기 내역에 추가 (누적)</span>
                    </label>
                    {pendingData && (
                      <button 
                        onClick={() => {
                          setPendingData(null);
                          showMsg('대기 데이터가 초기화되었습니다.', 'info');
                        }}
                        className="text-[10px] text-red-400 hover:text-red-300 font-medium underline flex-shrink-0"
                      >
                        대기 비우기
                      </button>
                    )}
                  </div>
                </div>

                <div className="flex flex-col gap-2">
                  <button onClick={saveMonth} className="btn btn-primary w-full justify-center">
                    <CheckCircle size={15} />
                    {pendingData && getPendingMonths.length > 0
                      ? `[${getPendingMonths.map(m => m.split('-')[1] + '월').join(', ')}] 대시보드 저장`
                      : '대시보드 저장하기'}
                  </button>
                  <button onClick={downloadTemplate} className="btn w-full justify-center text-xs">
                    <Download size={14} />
                    양식 다운로드
                  </button>
                  <button onClick={loadSampleData} className="btn w-full justify-center text-xs text-[#00D4FF]">
                    <Play size={14} />
                    샘플 월 데이터 로드
                  </button>
                </div>
              </div>

              {pendingData && (
                <div className="mt-3 p-3 bg-[#0B1A30] border border-[#00D4FF]/30 rounded-xl text-xs flex items-start gap-2.5 text-[#E8F0F8]">
                  <span className="text-xl">💡</span>
                  <div>
                    <span className="font-semibold text-[#00D4FF]">저장 전 점검 필수!</span>
                    <p className="text-[#8BA3BC] mt-0.5 leading-relaxed">
                      현재 데이터는 <b>'임시대기 (미리보기)'</b> 상태입니다. 아래 내용이 올바른지 검토한 뒤, 위의 <b>[대시보드 저장]</b> 버튼을 클릭해 주세요. 저장 시 자동으로 월별 거래가 분할되어 현금흐름 대시보드(월별 칩 등록)에 기록 및 반영됩니다!
                    </p>
                  </div>
                </div>
              )}

              {/* iframe 다운로드 차단 경고 및 팁 */}
              <div className="mt-4 p-3 bg-[#11243E] border border-[#00D4FF]/25 rounded-xl text-xs leading-relaxed text-[#8BA3BC]">
                <div className="flex gap-1.5 items-center text-[#00D4FF] font-semibold mb-1">
                  <AlertCircle size={13} className="flex-shrink-0" />
                  <span>💡 브라우저 다운로드 창이 뜨지 않나요?</span>
                </div>
                현재 보고 계시는 화면은 보안 미리보기 창(Iframe Sandbox)이라 일부 환경에서 브라우저 파일 다운로드가 차단될 수 있습니다.<br />
                우측 상단에 있는 <span className="text-[#00D4FF] font-semibold bg-[#1a385c]/40 px-1 py-0.5 rounded">상자 모양의 화살표 [새 탭에서 열기]</span> 버튼을 눌러 새 창에서 앱을 실행한 후 누르시면 원활하게 즉시 다운로드됩니다!
              </div>
            </div>

            {/* 파싱 미리보기 */}
            {pendingData && (
              <div className="card animate-fade-in">
                <div className="card-title flex justify-between items-center">
                  <span>[${getPendingMonths.join(', ')}] 파싱 미리보기</span>
                  <span className="text-[10px] text-[#8BA3BC] bg-[#1E3A5F] px-2 py-0.5 rounded-full">임시 대기</span>
                </div>

                {/* 임시 합계 리스트 */}
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 mb-4">
                  <div className="background-[#1E3A5F] p-3 rounded-lg border border-[#00D4FF]/20">
                    <div className="text-[10px] text-[#8BA3BC]">식별된 수입</div>
                    <div className="text-sm font-semibold text-[#00C48C] font-mono">
                      {fmt(pendingData.bankItems.filter(it => it.cat === 'income' || it.cat === 'other_income').reduce((s, c) => s + (c.credit || c.amount), 0))}
                    </div>
                  </div>
                  <div className="background-[#1E3A5F] p-3 rounded-lg border border-[#00D4FF]/20">
                    <div className="text-[10px] text-[#8BA3BC]">식별된 고정비</div>
                    <div className="text-sm font-semibold text-[#F0B429] font-mono">
                      {fmt(pendingData.bankItems.filter(it => ['loan', 'pension', 'insurance', 'utilities'].includes(it.cat)).reduce((s, c) => s + c.amount, 0))}
                    </div>
                  </div>
                  <div className="background-[#1E3A5F] p-3 rounded-lg border border-[#00D4FF]/20">
                    <div className="text-[10px] text-[#8BA3BC]">식별된 변동비</div>
                    <div className="text-sm font-semibold text-[#FF5C5C] font-mono">
                      {fmt(pendingData.cardItems.reduce((s, c) => s + c.amount, 0))}
                    </div>
                  </div>
                  <div className="background-[#1E3A5F] p-3 rounded-lg border border-[#00D4FF]/20">
                    <div className="text-[10px] text-[#8BA3BC]">카드사 식별</div>
                    <div className="text-sm font-semibold text-[#00D4FF] font-mono">
                      {Object.keys(pendingData.cardByCompany).length}개사
                    </div>
                  </div>
                </div>

                {/* 탭 헤더 */}
                <div className="flex gap-2 border-b border-[#8BA3BC]/15 mb-4">
                  <button 
                    onClick={() => setPreviewTab('bank')} 
                    className={`pb-2 px-3 text-xs ${previewTab === 'bank' ? 'text-[#00D4FF] border-b-2 border-[#00D4FF]' : 'text-[#8BA3BC]'}`}
                  >
                    통장 내역 ({pendingData.bankItems.length}건)
                  </button>
                  {Object.keys(pendingData.cardByCompany).map((co) => (
                    <button 
                      key={co} 
                      onClick={() => setPreviewTab(`card-${co}`)} 
                      className={`pb-2 px-3 text-xs ${previewTab === `card-${co}` ? 'text-[#00D4FF] border-b-2 border-[#00D4FF]' : 'text-[#8BA3BC]'}`}
                    >
                      {co} ({pendingData.cardByCompany[co].length}건)
                    </button>
                  ))}
                </div>

                {/* 탭 내용 */}
                <div className="max-h-60 overflow-y-auto">
                  {previewTab === 'bank' ? (
                    <table>
                      <thead>
                        <tr>
                          <th>일자</th>
                          <th>적요명</th>
                          <th>카테고리 및 내역 용도입력 (자동 분류 지원)</th>
                          <th style={{ textAlign: 'right' }}>금액 변동</th>
                        </tr>
                      </thead>
                      <tbody>
                        {pendingData.bankItems.map((it, idx) => (
                          <tr key={idx}>
                            <td className="td-mono text-[11px] text-[#8BA3BC]">{it.date}</td>
                            <td>{it.desc}</td>
                            <td>
                              <div className="flex flex-col gap-1.5 sm:flex-row sm:items-center">
                                <select
                                  value={it.cat}
                                  onChange={(e) => {
                                    const newCat = e.target.value;
                                    setPendingData(prev => {
                                      if (!prev) return null;
                                      const updatedBankItems = [...prev.bankItems];
                                      updatedBankItems[idx] = {
                                        ...updatedBankItems[idx],
                                        cat: newCat,
                                        type: newCat === 'card_payment' ? 'card_payment' : (CAT_TYPE[newCat] || 'var')
                                      };
                                      return {
                                        ...prev,
                                        bankItems: updatedBankItems
                                      };
                                    });
                                  }}
                                  className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:ring-0 focus:outline-none cursor-pointer max-w-[145px] font-sans flex-shrink-0"
                                >
                                  {Object.keys(CAT_LABEL).map((catKey) => (
                                    <option key={catKey} value={catKey}>
                                      {CAT_LABEL[catKey]}
                                    </option>
                                  ))}
                                  <option value="card_payment">💳 카드대금 납부 (이중지출방지)</option>
                                </select>

                                <input
                                  type="text"
                                  placeholder="상세 내역 입력... (예: 스타벅스, 연금 등)"
                                  value={it.detail || ''}
                                  onChange={(e) => {
                                    const newDetail = e.target.value;
                                    let nextCat = it.cat;
                                    
                                    if (newDetail.trim()) {
                                      const autoCat = categorize(newDetail);
                                      if (autoCat && autoCat !== 'etc') {
                                        nextCat = autoCat;
                                      }
                                    }

                                    setPendingData(prev => {
                                      if (!prev) return null;
                                      const updatedBankItems = [...prev.bankItems];
                                      updatedBankItems[idx] = {
                                        ...updatedBankItems[idx],
                                        detail: newDetail,
                                        cat: nextCat,
                                        type: nextCat === 'card_payment' ? 'card_payment' : (CAT_TYPE[nextCat] || 'var')
                                      };
                                      return {
                                        ...prev,
                                        bankItems: updatedBankItems
                                      };
                                    });
                                  }}
                                  className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2.5 py-1 focus:border-[#00D4FF] focus:outline-none focus:ring-1 focus:ring-[#00D4FF] w-full sm:max-w-[200px] font-sans placeholder-[#8BA3BC]/30"
                                />

                                {it.cat === 'card_payment' && (
                                  <div className="flex flex-wrap gap-1 mt-1 sm:mt-0 max-w-[280px]">
                                    {['우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드', '농협카드', '비씨카드', '카카오페이'].map((co) => {
                                      const activeCompanies = (it.cardCompany || '').split(',').map(s => s.trim()).filter(Boolean);
                                      const isSelected = activeCompanies.includes(co);
                                      return (
                                        <button
                                          key={co}
                                          type="button"
                                          onClick={() => {
                                            let nextCompanies = [...activeCompanies];
                                            if (isSelected) {
                                              nextCompanies = nextCompanies.filter(x => x !== co);
                                            } else {
                                              nextCompanies.push(co);
                                            }
                                            const coStr = nextCompanies.join(', ');
                                            setPendingData(prev => {
                                              if (!prev) return null;
                                              const updatedBankItems = [...prev.bankItems];
                                              updatedBankItems[idx] = {
                                                ...updatedBankItems[idx],
                                                cardCompany: coStr || undefined
                                              };
                                              return {
                                                ...prev,
                                                bankItems: updatedBankItems
                                              };
                                            });
                                          }}
                                          className={`px-1.5 py-0.5 rounded text-[10px] transition-all font-medium border ${
                                            isSelected
                                              ? 'bg-[#00D4FF]/20 text-[#00D4FF] border-[#00D4FF]/50 shadow-[0_0_6px_rgba(0,212,255,0.2)]'
                                              : 'bg-[#0A1628] text-[#8BA3BC]/70 border-[#8BA3BC]/15 hover:text-white hover:border-[#8BA3BC]/30'
                                          }`}
                                        >
                                          {co.replace('카드', '')}
                                        </button>
                                      );
                                    })}
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setPendingData(prev => {
                                          if (!prev) return null;
                                          const updatedBankItems = [...prev.bankItems];
                                          updatedBankItems[idx] = {
                                            ...updatedBankItems[idx],
                                            cardCompany: undefined
                                          };
                                          return {
                                            ...prev,
                                            bankItems: updatedBankItems
                                          };
                                        });
                                      }}
                                      className="px-1 py-0.5 rounded text-[9px] text-[#FF5C5C] hover:text-[#FF8080] transition-colors font-sans underline"
                                    >
                                      비우기
                                    </button>
                                  </div>
                                )}
                              </div>
                            </td>
                            <td style={{ textAlign: 'right' }} className="font-mono">
                              {it.debit > 0 ? <span className="text-[#FF5C5C]">-{fmt(it.debit)}</span> : null}
                              {it.credit > 0 ? <span className="text-[#00C48C] font-semibold">+{fmt(it.credit)}</span> : null}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <table>
                      <thead>
                        <tr>
                          <th>일자</th>
                          <th>가맹점명</th>
                          <th>분류 및 용도메모 (자동분류 지원)</th>
                          <th style={{ textAlign: 'right' }}>변동금</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(pendingData.cardByCompany[previewTab.replace('card-', '')] || []).map((it, idx) => (
                          <tr key={idx}>
                            <td className="td-mono text-[11px] text-[#8BA3BC]">{it.date}</td>
                            <td>{it.desc}</td>
                            <td>
                              <div className="flex flex-col gap-1.5 sm:flex-row sm:items-center">
                                <select
                                  value={it.cat}
                                  onChange={(e) => {
                                    const nextCat = e.target.value;
                                    setPendingData(prev => {
                                      if (!prev) return null;
                                      const companyKey = previewTab.replace('card-', '');
                                      const updatedCompanyList = [...(prev.cardByCompany[companyKey] || [])];
                                      updatedCompanyList[idx] = {
                                        ...updatedCompanyList[idx],
                                        cat: nextCat,
                                        type: CAT_TYPE[nextCat] || 'var'
                                      };
                                      
                                      const newCardByCompany = {
                                        ...prev.cardByCompany,
                                        [companyKey]: updatedCompanyList
                                      };
                                      let newCardItems: Transaction[] = [];
                                      Object.keys(newCardByCompany).forEach(co => {
                                        newCardItems = newCardItems.concat(newCardByCompany[co]);
                                      });
                                      return {
                                        ...prev,
                                        cardByCompany: newCardByCompany,
                                        cardItems: newCardItems
                                      };
                                    });
                                  }}
                                  className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:ring-0 focus:outline-none cursor-pointer max-w-[145px] font-sans flex-shrink-0"
                                >
                                  {Object.keys(CAT_LABEL).map((catKey) => (
                                    <option key={catKey} value={catKey}>
                                      {CAT_LABEL[catKey]}
                                    </option>
                                  ))}
                                </select>

                                <input
                                  type="text"
                                  placeholder="용도 입력... (예: 스타벅스, 마트 등)"
                                  value={it.detail || ''}
                                  onChange={(e) => {
                                    const newDetail = e.target.value;
                                    let nextCat = it.cat;
                                    
                                    if (newDetail.trim()) {
                                      const autoCat = categorize(newDetail);
                                      if (autoCat && autoCat !== 'etc') {
                                        nextCat = autoCat;
                                      }
                                    }

                                    setPendingData(prev => {
                                      if (!prev) return null;
                                      const companyKey = previewTab.replace('card-', '');
                                      const updatedCompanyList = [...(prev.cardByCompany[companyKey] || [])];
                                      updatedCompanyList[idx] = {
                                        ...updatedCompanyList[idx],
                                        detail: newDetail,
                                        cat: nextCat,
                                        type: CAT_TYPE[nextCat] || 'var'
                                      };
                                      
                                      const newCardByCompany = {
                                        ...prev.cardByCompany,
                                        [companyKey]: updatedCompanyList
                                      };
                                      let newCardItems: Transaction[] = [];
                                      Object.keys(newCardByCompany).forEach(co => {
                                        newCardItems = newCardItems.concat(newCardByCompany[co]);
                                      });
                                      return {
                                        ...prev,
                                        cardByCompany: newCardByCompany,
                                        cardItems: newCardItems
                                      };
                                    });
                                  }}
                                  className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2.5 py-1 focus:border-[#00D4FF] focus:outline-none focus:ring-1 focus:ring-[#00D4FF] w-full sm:max-w-[200px] font-sans placeholder-[#8BA3BC]/30"
                                />
                              </div>
                            </td>
                            <td style={{ textAlign: 'right' }} className="text-[#FF5C5C] font-mono">
                              -{fmt(it.amount)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>
              </div>
            )}

            {/* 저장된 데이터 이력 */}
            {loadedMonths.length > 0 && (
              <div className="card mt-6">
                <div className="card-title">저장 완료된 월별 내역</div>
                <div className="flex flex-col gap-2">
                  {loadedMonths.map((m) => {
                    const totalFixed = (m.loan || 0) + (m.pension || 0) + (m.insurance || 0) + (m.utilities || 0);
                    const totalVar = m.cardItems.reduce((s, c) => s + c.amount, 0);
                    const freeMoney = m.income - totalFixed - totalVar;
                    return (
                      <div key={m.month} className="flex justify-between items-center py-2.5 border-b border-[#8BA3BC]/15 last:border-0">
                        <div>
                          <div className="font-semibold text-sm text-[#E8F0F8]">{m.month} 분석 이력</div>
                          <div className="text-xs text-[#8BA3BC] mt-0.5">
                            소득 {fmt(m.income)} · 고정 {fmt(totalFixed)} · 카드소비 {fmt(totalVar)} · 가용{' '}
                            <span className={freeMoney >= 0 ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}>
                              {fmt(freeMoney)}
                            </span>
                          </div>
                        </div>
                        <button 
                          onClick={() => deleteMonth(m.month)} 
                          className="btn btn-danger p-2 hover:bg-red-500/10 cursor-pointer"
                        >
                          <Trash2 size={14} />
                        </button>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        )}

        {/* ──────── 2. 현금흐름 대시보드 ──────── */}
        {activePage === 'dashboard' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Overview</div>
              <h1 className="page-title">현금흐름 대시보드</h1>
              <p className="page-desc">저장된 거래 월 이력을 통합 추적으로 한 눈에 분석해줍니다</p>
            </div>

            {loadedMonths.length === 0 ? (
              <div className="no-data flex flex-col items-center py-20 bg-[#0F1F3D]/30 rounded-2xl border border-dashed border-[#8BA3BC]/15">
                <LayoutDashboard className="text-[#4A6080] mb-4" size={48} />
                <p className="text-[#8BA3BC] font-medium text-base mb-1">내역을 먼저 입력해줘</p>
                <p className="text-xs text-[#4A6080] mb-4">엑셀 파일 업로드 혹은 샘플 데이터를 넣어주시면 대시보드 진단이 가능합니다.</p>
                <button onClick={() => setActivePage('input')} className="btn btn-primary">
                  내역 입력하기
                </button>
              </div>
            ) : (
              <div>
                {/* 월 선택 필터 */}
                <div className="chip-row">
                  {loadedMonths.map(m => (
                    <button 
                      key={m.month} 
                      onClick={() => {
                        setSelectedMonth(m.month);
                        setAiReport(null);
                        setAiError(null);
                      }} 
                      className={`month-chip ${selectedMonth === m.month ? 'active' : ''}`}
                    >
                      {m.month}
                    </button>
                  ))}
                </div>

                {/* 지표 집계 기준 선택 */}
                <div className="flex justify-between items-center mb-3">
                  <span className="text-xs text-[#8BA3BC] font-medium font-sans flex items-center gap-1.5">
                    <span>📊</span> 지표 집계 기준 선택
                  </span>
                  <div className="flex bg-[#081525] p-1 rounded-lg border border-[#8BA3BC]/10">
                    <button
                      onClick={() => setDbBannerMode('selected')}
                      className={`px-3 py-1 text-xs rounded-md transition-all font-medium cursor-pointer ${
                        dbBannerMode === 'selected'
                          ? 'bg-[#00D4FF] text-[#030d1a] font-semibold'
                          : 'text-[#8BA3BC] hover:text-white'
                      }`}
                    >
                      선택월 실적 ({selectedMonth})
                    </button>
                    <button
                      onClick={() => setDbBannerMode('average')}
                      className={`px-3 py-1 text-xs rounded-md transition-all font-medium cursor-pointer ${
                        dbBannerMode === 'average'
                          ? 'bg-[#00D4FF] text-[#030d1a] font-semibold'
                          : 'text-[#8BA3BC] hover:text-white'
                      }`}
                    >
                      전체 월 평균
                    </button>
                  </div>
                </div>

                {/* 누적 데이터 정보 패널 */}
                <div className="profile-banner">
                  <div className="profile-stat">
                    <div className="profile-stat-val font-mono">
                      {dbBannerMode === 'selected' ? selectedMonth : `${loadedMonths.length}개월`}
                    </div>
                    <div className="profile-stat-label">
                      {dbBannerMode === 'selected' ? '조회 기준월' : '수집 월수'}
                    </div>
                  </div>
                  <div className="profile-stat">
                    <div className="profile-stat-val font-mono">
                      {fmt(dbBannerMode === 'selected' ? (currentMonthRecord?.income || 0) : (profile?.avgIncome || 0))}
                    </div>
                    <div className="profile-stat-label">
                      {dbBannerMode === 'selected' ? '당월 소득' : '평균 월 소득'}
                    </div>
                  </div>
                  <div className="profile-stat">
                    <div className="profile-stat-val font-mono">
                      {fmt(dbBannerMode === 'selected' ? (dashboardData?.fixed || 0) : (profile?.avgFixed || 0))}
                    </div>
                    <div className="profile-stat-label">
                      {dbBannerMode === 'selected' ? '당월 고정비' : '평균 월 고정비'}
                    </div>
                  </div>
                  <div className="profile-stat">
                    <div className="profile-stat-val font-mono">
                      {fmt(dbBannerMode === 'selected' ? (dashboardData?.varTotal || 0) : (profile?.avgVar || 0))}
                    </div>
                    <div className="profile-stat-label">
                      {dbBannerMode === 'selected' ? '당월 변동비' : '평균 월 변동비'}
                    </div>
                  </div>
                  <div className="profile-stat">
                    <div className="profile-stat-val font-mono text-[#00C48C]">
                      {fmt(dbBannerMode === 'selected' ? (dashboardData?.free || 0) : (profile?.avgFree || 0))}
                    </div>
                    <div className="profile-stat-label">
                      {dbBannerMode === 'selected' ? '당월 가용 자금' : '평균 가용 자금'}
                    </div>
                  </div>
                </div>

                {dashboardData && currentMonthRecord && (
                  <div>
                    {/* 당월 지표 메트릭 */}
                    <div className="grid grid-cols-2 md:grid-cols-4 gap-3 mb-4">
                      <div className="metric">
                        <div className="metric-label">당월 세후 수입</div>
                        <div className="metric-value text-[#E8F0F8]">{fmt(currentMonthRecord.income)}</div>
                        <div className="metric-sub">실 납입원 확보금</div>
                      </div>
                      <div className="metric warn">
                        <div className="metric-label">총 고정 절감액</div>
                        <div className="metric-value text-[#F0B429]">{fmt(dashboardData.fixed)}</div>
                        <div className="metric-sub">{dashboardData.fRatio}% 소득 점유율</div>
                      </div>
                      <div className="metric danger">
                        <div className="metric-label">다이어트 변동소비</div>
                        <div className="metric-value text-[#FF5C5C]">{fmt(dashboardData.varTotal)}</div>
                        <div className="metric-sub">{dashboardData.vRatio}% 카드 소비율</div>
                      </div>
                      <div className="metric accent">
                        <div className="metric-label">실 산출 가용자금</div>
                        <div className="metric-value text-[#00D4FF]">{fmt(dashboardData.free)}</div>
                        <div className="metric-sub">{dashboardData.frRatio}% 저축 체력수위</div>
                      </div>
                    </div>

                    <div className="col2 mb-4">
                      {/* 파이프라인 흐름 진도율 */}
                      <div className="card">
                        <div className="card-title">현금 지도 점유율</div>
                        <div className="flex flex-col gap-3">
                          <div>
                            <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                              <span>고정 자산 형성 (대출상환, 연금저축)</span>
                              <span>{currentMonthRecord.income ? Math.round(((currentMonthRecord.loan || 0) + (currentMonthRecord.pension || 0)) / currentMonthRecord.income * 100) : 0}%</span>
                            </div>
                            <div className="prog-wrap">
                              <div className="prog-bar bg-[#00D4FF]" style={{ width: `${currentMonthRecord.income ? Math.round(((currentMonthRecord.loan || 0) + (currentMonthRecord.pension || 0)) / currentMonthRecord.income * 100) : 0}%` }}></div>
                            </div>
                          </div>
                          <div>
                            <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                              <span>비용 고정 소모 (보험, 공과금)</span>
                              <span>{currentMonthRecord.income ? Math.round(((currentMonthRecord.insurance || 0) + (currentMonthRecord.utilities || 0)) / currentMonthRecord.income * 100) : 0}%</span>
                            </div>
                            <div className="prog-wrap">
                              <div className="prog-bar bg-[#F0B429]" style={{ width: `${currentMonthRecord.income ? Math.round(((currentMonthRecord.insurance || 0) + (currentMonthRecord.utilities || 0)) / currentMonthRecord.income * 100) : 0}%` }}></div>
                            </div>
                          </div>
                          <div>
                            <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                              <span>변동 카드 소비총합</span>
                              <span>{dashboardData.vRatio}%</span>
                            </div>
                            <div className="prog-wrap">
                              <div className="prog-bar bg-[#00C48C]" style={{ width: `${dashboardData.vRatio}%` }}></div>
                            </div>
                          </div>
                          <div>
                            <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                              <span>순수 자유 가용 흐름</span>
                              <span>{dashboardData.frRatio}%</span>
                            </div>
                            <div className="prog-wrap">
                              <div className="prog-bar bg-[#7F77DD]" style={{ width: `${Math.max(0, dashboardData.frRatio)}%` }}></div>
                            </div>
                          </div>
                        </div>
                      </div>

                      {/* 소비 카테고리 요약 */}
                      <div className="card">
                        <div className="card-title">소비 성향 카테고리 순위</div>
                        <div className="max-h-56 overflow-y-auto flex flex-col gap-2">
                          {dashboardData.sortedCats.map((catKey) => (
                            <div key={catKey} className="flex justify-between items-center text-xs py-1.5 border-b border-[#8BA3BC]/10 last:border-0">
                              <span className="text-[#8BA3BC]">{CAT_LABEL[catKey] || catKey}</span>
                              <span className="font-mono text-[#E8F0F8] font-medium">{fmt(dashboardData.catTotals[catKey])}</span>
                            </div>
                          ))}
                          {dashboardData.sortedCats.length === 0 && (
                            <div className="no-data">소비 카테고리 기입된 정보 없음</div>
                          )}
                        </div>
                      </div>
                    </div>

                    {/* 카드사별 결제정보 & 당월 소소 진찰 보고서 */}
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
                      {/* 카드대금 청구 vs 통장 납부액 대조 */}
                      <div className="card">
                        <div className="card-title">💳 카드사 청구 vs 통장 대납액 대조</div>
                        
                        <div className="flex flex-col gap-4 mt-2">
                          <div>
                            <div className="text-[11px] font-semibold text-[#8BA3BC]/80 uppercase tracking-wider mb-2">
                              ① 카드 명세서 청구합계 (세부 내역서)
                            </div>
                            <div className="flex flex-col gap-1.5 bg-[#0A1628]/40 p-2.5 rounded-lg border border-[#8BA3BC]/10">
                              {Object.keys(dashboardData.cardTotals).map((co) => (
                                <div key={co} className="flex justify-between items-center text-xs py-1">
                                  <span className="text-[#8BA3BC]">{co} 사용금액</span>
                                  <span className="font-mono text-[#00D4FF] font-semibold">{fmt(dashboardData.cardTotals[co])}</span>
                                </div>
                              ))}
                              {Object.keys(dashboardData.cardTotals).length === 0 && (
                                <div className="text-xs text-[#8BA3BC]/60 italic py-2 text-center">
                                  업로드된 카드 명세서 정보가 없습니다.
                                </div>
                              )}
                              <div className="flex justify-between items-center text-xs pt-1.5 border-t border-[#8BA3BC]/10 font-bold">
                                <span className="text-[#E8F0F8]">총 청구합계</span>
                                <span className="font-mono text-[#00D4FF]">
                                  {fmt(Object.values(dashboardData.cardTotals).reduce((s, x) => s + x, 0))}
                                </span>
                              </div>
                            </div>
                          </div>

                          <div>
                            <div className="text-[11px] font-semibold text-[#8BA3BC]/80 uppercase tracking-wider mb-2">
                              ② 통장 내역서 내 카드대금 납부 (이중지출 자동제외)
                            </div>
                            <div className="flex flex-col gap-1.5 bg-[#0A1628]/40 p-2.5 rounded-lg border border-[#8BA3BC]/10">
                              {dashboardData.bankCardPayments.map((p, pIdx) => {
                                const companiesAbbrev = p.cardCompany.split(',').map(s => s.trim().replace('카드', '')).join('+');
                                return (
                                  <div key={pIdx} className="flex justify-between items-start text-xs py-1">
                                    <div className="flex flex-col">
                                      <span className="text-[#E8F0F8] font-medium">{p.desc}</span>
                                      <span className="text-[10px] text-[#8BA3BC]/60 font-mono">
                                        {p.date} • {companiesAbbrev ? `매핑: ${companiesAbbrev}` : '미지정'}
                                      </span>
                                    </div>
                                    <span className="font-mono text-[#FF5C5C] font-semibold">-{fmt(p.amount)}</span>
                                  </div>
                                );
                              })}
                              {dashboardData.bankCardPayments.length === 0 && (
                                <div className="text-xs text-[#8BA3BC]/60 italic py-2 text-center">
                                  카드대금 납부 이력이 분류되지 않았습니다.
                                </div>
                              )}
                              <div className="flex justify-between items-center text-xs pt-1.5 border-t border-[#8BA3BC]/10 font-bold">
                                <span className="text-[#E8F0F8]">통장 대납액 합계</span>
                                <span className="font-mono text-[#FF5C5C]">
                                  -{fmt(dashboardData.bankCardPayments.reduce((s, x) => s + x.amount, 0))}
                                </span>
                              </div>
                            </div>
                          </div>

                          <div className="text-[10px] text-[#8BA3BC]/70 leading-relaxed bg-[#11243E]/40 p-2.5 rounded-lg border border-[#00D4FF]/10">
                            💡 <b>중복방지 가이드</b>: 통장에서 빠져나간 카드대금(CMA 송금)은 단순 이체 성격이며, 실제 지출 분석은 <b>각 카드별 상세 전표</b>를 분석하여 집계됩니다. 따라서 통장의 이체 금액이 여러 카드사(예: 삼성+롯데)를 포함하여 한꺼번에 나가더라도, 개별 카드의 소비 총합과 직관적으로 대조만 해주시면 됩니다.
                          </div>
                        </div>
                      </div>

                      {/* 현 장치 어드바이스 피드백 */}
                      <div className="card">
                        <div className="card-title">소소한 소비 다이어트 지시자</div>
                        <div className="flex flex-col gap-2 font-sans">
                          {dashboardData.advices.map((ad, index) => (
                            <div key={index} className={`alert ${ad.cls} text-xs py-2 px-3 mb-1`}>
                              {ad.msg}
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>

                    {/* 🤖 AI 정밀 진단 섹션 */}
                    <div className="card border-[#00D4FF]/40 bg-[#0F1F3D]/90 mt-5">
                      <div className="flex justify-between items-center mb-4">
                        <div className="flex items-center gap-2">
                          <BrainCircuit size={20} className="text-[#00D4FF]" />
                          <h2 className="text-sm font-bold text-[#E8F0F8]">🤖 AI 스튜디오 정밀 현금흐름 진단</h2>
                        </div>
                        <button 
                          onClick={requestAiAnalysis} 
                          disabled={aiLoading}
                          className="btn btn-primary text-xs py-1.5 px-4 cursor-pointer disabled:opacity-50 flex items-center gap-2"
                        >
                          {aiLoading ? <Loader2 size={13} className="animate-spin" /> : <BrainCircuit size={13} />}
                          정밀 진단 시작
                        </button>
                      </div>

                      {aiLoading && (
                        <div className="py-12 flex flex-col items-center justify-center gap-3">
                          <Loader2 size={36} className="text-[#00D4FF] animate-spin" />
                          <p className="text-xs text-[#8BA3BC] animate-pulse">
                            Gemini AI가 고정비 분류, 카드 소비량 추적 및 리스 분석을 정밀 진단하고 있습니다. 약 5~10초 소요됩니다...
                          </p>
                        </div>
                      )}

                      {aiError && (
                        <div className="alert alert-danger py-3 px-4 flex items-center gap-3">
                          <AlertCircle size={16} />
                          <div className="text-xs">{aiError}</div>
                        </div>
                      )}

                      {aiReport && (
                        <div className="bg-[#0A1628] rounded-lg p-5 border border-[#8BA3BC]/15 ai-report max-h-[500px] overflow-y-auto animate-fade-in mini-scrollbar">
                          <Markdown>{aiReport}</Markdown>
                        </div>
                      )}

                      {!aiLoading && !aiReport && !aiError && (
                        <p className="text-xs text-[#8BA3BC] text-center py-6">
                          진단 시작 버튼을 누르면 대출과 고정비 비율, 카테고리 통찰, 차량 리스 조건 영향성을 가상 재무 컨설턴트가 한눈에 요약해 줍니다.
                        </p>
                      )}
                    </div>

                    {/* 📁 실시간 지출 및 수입 거래 내역 수정/적요 관리 */}
                    <div className="card mt-5 border border-[#8BA3BC]/20 bg-[#0B1E36]/95">
                      <div className="card-title flex justify-between items-center flex-wrap gap-2">
                        <div className="flex items-center gap-2">
                          <span className="text-xl">📁</span>
                          <div>
                            <span className="font-bold text-white">[{selectedMonth}] 실시간 거래 내역 및 적요 편집</span>
                            <div className="text-[10px] text-[#8BA3BC] mt-0.5 font-normal">
                              수정 시 실시간으로 대시보드 지표, 고정비 분석, 미래 저축 가용 수치에 즉시 반영됩니다.
                            </div>
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => addTransactionToSavedMonth(selectedMonth || '', dbEditTab)}
                            className="btn btn-primary text-xs py-1 px-3 flex items-center gap-1.5 cursor-pointer bg-[#00D4FF]/20 text-[#00D4FF] border border-[#00D4FF]/35 hover:bg-[#00D4FF]/30"
                          >
                            <PlusCircle size={13} />
                            새 내역 추가
                          </button>
                        </div>
                      </div>

                      {/* 탭 헤더 및 검색 필터 */}
                      <div className="flex flex-col sm:flex-row justify-between items-stretch sm:items-center gap-3 border-b border-[#8BA3BC]/15 pb-3 mb-4">
                        <div className="flex gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              setDbEditTab('bank');
                              setDbSearch('');
                              setSelectedCardCompanyFilter('all');
                              setSelectedCategoryFilter('all');
                            }}
                            className={`pb-1 px-3 text-xs font-semibold transition-all ${
                              dbEditTab === 'bank'
                                ? 'text-[#00D4FF] border-b-2 border-[#00D4FF]'
                                : 'text-[#8BA3BC] hover:text-white'
                            }`}
                          >
                            🏦 통장 내역 ({currentMonthRecord.bankItems.length}건)
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              setDbEditTab('card');
                              setDbSearch('');
                              setSelectedCardCompanyFilter('all');
                              setSelectedCategoryFilter('all');
                            }}
                            className={`pb-1 px-3 text-xs font-semibold transition-all ${
                              dbEditTab === 'card'
                                ? 'text-[#00D4FF] border-b-2 border-[#00D4FF]'
                                : 'text-[#8BA3BC] hover:text-white'
                            }`}
                          >
                            💳 카드 내역 ({currentMonthRecord.cardItems.length}건)
                          </button>
                        </div>

                        {/* 검색어 필터 */}
                        <div className="relative">
                          <input
                            type="text"
                            placeholder="적요 또는 메모 검색..."
                            value={dbSearch}
                            onChange={(e) => setDbSearch(e.target.value)}
                            className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded-lg px-3 py-1.5 w-full sm:w-[200px] focus:outline-none focus:border-[#00D4FF] font-sans placeholder-[#8BA3BC]/40"
                          />
                          {dbSearch && (
                            <button
                              onClick={() => setDbSearch('')}
                              className="absolute right-2.5 top-2 text-[#8BA3BC] hover:text-white text-xs font-bold"
                            >
                              ✕
                            </button>
                          )}
                        </div>
                      </div>

                      {/* 카드사별 가로 한눈필터 칩 세트 */}
                      {dbEditTab === 'card' && availableCardCompanies.length > 0 && (
                        <div className="flex flex-wrap gap-1.5 mb-3 p-2 bg-[#0A1628]/40 rounded-lg border border-[#8BA3BC]/10 animate-fade-in">
                          <span className="text-[11px] text-[#8BA3BC] self-center mr-1.5 font-medium ml-1">카드사 구분:</span>
                          <button
                            type="button"
                            onClick={() => setSelectedCardCompanyFilter('all')}
                            className={`px-2 py-0.5 rounded text-[10.5px] transition-all font-medium border ${
                              selectedCardCompanyFilter === 'all'
                                ? 'bg-[#00D4FF]/20 text-[#00D4FF] border-[#00D4FF]/40'
                                : 'bg-[#11243E] text-[#8BA3BC] hover:text-white border-[#8BA3BC]/10'
                            }`}
                          >
                            전체 ({currentMonthRecord.cardItems.length})
                          </button>
                          {availableCardCompanies.map((co) => {
                            const count = currentMonthRecord.cardItems.filter(it => (it.cardCompany || '기타카드') === co).length;
                            return (
                              <button
                                key={co}
                                type="button"
                                onClick={() => setSelectedCardCompanyFilter(co)}
                                className={`px-2 py-0.5 rounded text-[10.5px] transition-all font-medium border ${
                                  selectedCardCompanyFilter === co
                                    ? 'bg-[#00D4FF]/20 text-[#00D4FF] border-[#00D4FF]/40'
                                    : 'bg-[#11243E] text-[#8BA3BC] hover:text-white border-[#8BA3BC]/10'
                                }`}
                              >
                                {co} ({count})
                              </button>
                            );
                          })}
                        </div>
                      )}

                      {/* 대분목 카테고리별 가로 한눈필터 칩 세트 */}
                      {availableCategories.length > 0 && (
                        <div className="flex flex-wrap gap-1.5 mb-4 p-2 bg-[#0C1E36]/50 rounded-lg border border-[#00D4FF]/10 animate-fade-in">
                          <span className="text-[11px] text-[#8BA3BC] self-center mr-1.5 font-medium ml-1">지출 대분목 필터:</span>
                          <button
                            type="button"
                            onClick={() => setSelectedCategoryFilter('all')}
                            className={`px-2 py-0.5 rounded text-[10.5px] transition-all font-medium border ${
                              selectedCategoryFilter === 'all'
                                ? 'bg-[#CD9933]/25 text-[#F0B429] border-[#F0B429]/40'
                                : 'bg-[#11243E] text-[#8BA3BC] hover:text-white border-[#8BA3BC]/10'
                            }`}
                          >
                            전체 대분목 ({dbEditTab === 'bank' ? currentMonthRecord.bankItems.length : currentMonthRecord.cardItems.length})
                          </button>
                          {availableCategories.map((catKey) => {
                            const count = (dbEditTab === 'bank' ? currentMonthRecord.bankItems : currentMonthRecord.cardItems)
                              .filter(it => (it.cat || 'etc') === catKey).length;
                            return (
                              <button
                                key={catKey}
                                type="button"
                                onClick={() => setSelectedCategoryFilter(catKey)}
                                className={`px-2 py-0.5 rounded text-[10.5px] transition-all font-medium border ${
                                  selectedCategoryFilter === catKey
                                    ? 'bg-[#CD9933]/25 text-[#F0B429] border-[#F0B429]/40'
                                    : 'bg-[#11243E] text-[#8BA3BC] hover:text-white border-[#8BA3BC]/10'
                                }`}
                              >
                                {CAT_LABEL[catKey] || catKey} ({count})
                              </button>
                            );
                          })}
                        </div>
                      )}

                      {/* 상세 수정 테이블 */}
                      <div className="max-h-96 overflow-y-auto mini-scrollbar">
                        {dbEditTab === 'bank' ? (
                          <>
                            <table className="w-full text-left border-collapse">
                              <thead>
                                <tr className="border-b border-[#8BA3BC]/10 text-xs text-[#8BA3BC]">
                                  <th className="pb-2 font-semibold text-center" style={{ width: '110px' }}>일자</th>
                                  <th className="pb-2 font-semibold">원래 적요명</th>
                                  <th className="pb-2 font-semibold" style={{ width: '150px' }}>적요 성격분류</th>
                                  <th className="pb-2 font-semibold">용도/메모 (수정가능)</th>
                                  <th className="pb-2 font-semibold text-right" style={{ width: '110px' }}>금액(원)</th>
                                  <th className="pb-2 font-semibold text-center" style={{ width: '60px' }}>분할</th>
                                  <th className="pb-2 font-semibold text-center" style={{ width: '50px' }}>삭제</th>
                                </tr>
                              </thead>
                              <tbody>
                                {bankSearchMatched.map(({ it, originalIdx }) => (
                                  <tr key={originalIdx} className="border-b border-[#8BA3BC]/10 last:border-0 hover:bg-[#11243E]/30 transition-all">
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        value={it.date}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx, 'date', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-mono text-center focus:outline-none focus:border-[#00D4FF]"
                                      />
                                    </td>
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        value={it.desc}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx, 'desc', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-semibold focus:outline-none focus:border-[#00D4FF]"
                                      />
                                    </td>
                                    <td className="py-2 pr-2">
                                      <select
                                        value={it.cat}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx, 'cat', e.target.value)}
                                        className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:outline-none cursor-pointer w-full font-sans"
                                      >
                                        {Object.keys(CAT_LABEL).map((catKey) => (
                                          <option key={catKey} value={catKey}>
                                            {CAT_LABEL[catKey]}
                                          </option>
                                        ))}
                                        <option value="card_payment">💳 카드대금 납부 (이중지출방지)</option>
                                      </select>
                                    </td>
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        placeholder="상세 내역/메모 입력..."
                                        value={it.detail || ''}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx, 'detail', e.target.value)}
                                        className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:outline-none focus:border-[#00D4FF] w-full font-sans placeholder-[#8BA3BC]/30"
                                      />
                                    </td>
                                    <td className="py-2 pr-2 text-right">
                                      <input
                                        type="number"
                                        value={it.amount}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx, 'amount', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-mono text-right focus:outline-none focus:border-[#00D4FF]"
                                      />
                                      {it.splitId && it.splitTotal && (
                                        <div className="text-[9px] text-amber-300/80 font-medium mt-1 text-right font-sans whitespace-nowrap overflow-hidden text-ellipsis" title={`총 ${it.splitTotal.toLocaleString()}원 중 남은 차액 자동 차감`}>
                                          🔗 연동 (총 {it.splitTotal.toLocaleString()}원)
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 text-center">
                                      <button
                                        type="button"
                                        onClick={() => splitTransactionInSavedMonth(selectedMonth || '', 'bank', originalIdx)}
                                        className="px-1.5 py-0.5 rounded bg-[#00D4FF]/10 hover:bg-[#00D4FF]/30 border border-[#00D4FF]/20 text-[10.5px] text-[#00D4FF] hover:text-white transition-all font-sans font-medium"
                                        title="가계부 분석을 위해 이 거래를 50:50 비율의 두 내역으로 분해합니다"
                                      >
                                        ✂️ 분할
                                      </button>
                                    </td>
                                    <td className="py-2 text-center text-[#FF5C5C]">
                                      <button
                                        type="button"
                                        onClick={() => deleteTransactionFromSavedMonth(selectedMonth || '', 'bank', originalIdx)}
                                        className="text-[#FF5C5C] hover:text-red-400 p-1.5 cursor-pointer"
                                      >
                                        <Trash2 size={13} />
                                      </button>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                            {currentMonthRecord.bankItems.length > 0 && bankSearchMatched.length === 0 && (
                              <div className="text-center py-8 text-xs text-amber-400/80">
                                🔍 검색 조건과 일치하는 통장 거래 내역이 없습니다. (검색어: "{dbSearch}")
                              </div>
                            )}
                          </>
                        ) : (
                          <>
                            <table className="w-full text-left border-collapse">
                              <thead>
                                <tr className="border-b border-[#8BA3BC]/10 text-xs text-[#8BA3BC]">
                                  <th className="pb-2 font-semibold text-center" style={{ width: '110px' }}>일자</th>
                                  <th className="pb-2 font-semibold">가맹점명</th>
                                  <th className="pb-2 font-semibold" style={{ width: '115px' }}>카드사</th>
                                  <th className="pb-2 font-semibold" style={{ width: '135px' }}>지출 대분목</th>
                                  <th className="pb-2 font-semibold">용도/메모 (수정가능)</th>
                                  <th className="pb-2 font-semibold text-right" style={{ width: '110px' }}>금액(원)</th>
                                  <th className="pb-2 font-semibold text-center" style={{ width: '60px' }}>분할</th>
                                  <th className="pb-2 font-semibold text-center" style={{ width: '50px' }}>삭제</th>
                                </tr>
                              </thead>
                              <tbody>
                                {cardSearchMatched.map(({ it, originalIdx }) => (
                                  <tr key={originalIdx} className="border-b border-[#8BA3BC]/10 last:border-0 hover:bg-[#11243E]/30 transition-all">
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        value={it.date}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'date', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-mono text-center focus:outline-none focus:border-[#00D4FF]"
                                      />
                                    </td>
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        value={it.desc}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'desc', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-semibold focus:outline-none focus:border-[#00D4FF]"
                                      />
                                    </td>
                                    <td className="py-2 pr-2">
                                      <select
                                        value={it.cardCompany || '기타카드'}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'cardCompany', e.target.value)}
                                        className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:outline-none cursor-pointer w-full font-sans"
                                      >
                                        {Array.from(new Set([
                                          ...(it.cardCompany ? [it.cardCompany] : []),
                                          '우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드', '농협카드', '비씨카드', '카카오페이', '기타카드'
                                        ])).map((co) => (
                                          <option key={co} value={co}>
                                            {co}
                                          </option>
                                        ))}
                                      </select>
                                    </td>
                                    <td className="py-2 pr-2">
                                      <select
                                        value={it.cat}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'cat', e.target.value)}
                                        className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:outline-none cursor-pointer w-full font-sans"
                                      >
                                        {Object.keys(CAT_LABEL).map((catKey) => (
                                          <option key={catKey} value={catKey}>
                                            {CAT_LABEL[catKey]}
                                          </option>
                                        ))}
                                      </select>
                                    </td>
                                    <td className="py-2 pr-2">
                                      <input
                                        type="text"
                                        placeholder="상세 용도 입력..."
                                        value={it.detail || ''}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'detail', e.target.value)}
                                        className="bg-[#11243E] text-xs text-[#E8F0F8] border border-[#00D4FF]/25 rounded px-2 py-1 focus:outline-none focus:border-[#00D4FF] w-full font-sans placeholder-[#8BA3BC]/30"
                                      />
                                    </td>
                                    <td className="py-2 pr-2 text-right">
                                      <input
                                        type="number"
                                        value={it.amount}
                                        onChange={(e) => editTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx, 'amount', e.target.value)}
                                        className="bg-[#11243E]/50 text-xs text-[#E8F0F8] border border-[#00D4FF]/20 rounded px-1.5 py-1 w-full font-mono text-right focus:outline-none focus:border-[#00D4FF]"
                                      />
                                      {it.splitId && it.splitTotal && (
                                        <div className="text-[9px] text-amber-300/80 font-medium mt-1 text-right font-sans whitespace-nowrap overflow-hidden text-ellipsis" title={`총 ${it.splitTotal.toLocaleString()}원 중 남은 차액 자동 차감`}>
                                          🔗 연동 (총 {it.splitTotal.toLocaleString()}원)
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 text-center">
                                      <button
                                        type="button"
                                        onClick={() => splitTransactionInSavedMonth(selectedMonth || '', 'card', originalIdx)}
                                        className="px-1.5 py-0.5 rounded bg-[#00D4FF]/10 hover:bg-[#00D4FF]/30 border border-[#00D4FF]/20 text-[10.5px] text-[#00D4FF] hover:text-white transition-all font-sans font-medium"
                                        title="가계부 분석을 위해 이 거래를 50:50 비율의 두 내역으로 분해합니다"
                                      >
                                        ✂️ 분할
                                      </button>
                                    </td>
                                    <td className="py-2 text-center text-[#FF5C5C]">
                                      <button
                                        type="button"
                                        onClick={() => deleteTransactionFromSavedMonth(selectedMonth || '', 'card', originalIdx)}
                                        className="text-[#FF5C5C] hover:text-red-400 p-1.5 cursor-pointer"
                                      >
                                        <Trash2 size={13} />
                                      </button>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                            {currentMonthRecord.cardItems.length > 0 && cardSearchMatched.length === 0 && (
                              <div className="text-center py-8 text-xs text-amber-400/80">
                                🔍 검색 조건과 일치하는 카드 거래 내역이 없습니다. (검색어: "{dbSearch}")
                              </div>
                            )}
                          </>
                        )}
                        {((dbEditTab === 'bank' && currentMonthRecord.bankItems.length === 0) ||
                          (dbEditTab === 'card' && currentMonthRecord.cardItems.length === 0)) && (
                          <div className="text-center py-8 text-xs text-[#8BA3BC]/60">
                            해당 분류에 기입된 내역이 현재 없습니다. 우측 상단의 [새 내역 추가]를 눌러 새로 기입해 보세요!
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {/* ──────── 3. 차량 리스 vs 할부 시뮬레이터 ──────── */}
        {activePage === 'lease' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Vehicle</div>
              <h1 className="page-title">차량 리스 vs 할부</h1>
              <p className="page-desc">소득과 고정비 요소를 대조해 내 차량 운영 안전 마진을 판단합니다</p>
            </div>

            <div className="col2">
              <div className="card">
                <div className="card-title">리스 조건</div>
                
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">월 리스료</span>
                    <span className="slider-value">{fmt(leaseMonthly)}</span>
                  </div>
                  <input 
                    type="range" 
                    min={300300} 
                    max={1500000} 
                    step={10000} 
                    value={leaseMonthly} 
                    onChange={(e) => setLeaseMonthly(parseInt(e.target.value))} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기름값 회사카드 지원</span>
                    <span className="slider-value">{fmt(leaseFuel)}</span>
                  </div>
                  <input 
                    type="range" 
                    min={0} 
                    max={400000} 
                    step={10000} 
                    value={leaseFuel} 
                    onChange={(e) => setLeaseFuel(parseInt(e.target.value))} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">계약 기간</span>
                    <span className="slider-value">{leaseTerm}개월</span>
                  </div>
                  <input 
                    type="range" 
                    min={24} 
                    max={60} 
                    step={12} 
                    value={leaseTerm} 
                    onChange={(e) => setLeaseTerm(parseInt(e.target.value))} 
                  />
                </div>
              </div>

              <div className="card">
                <div className="card-title">할부 조건</div>
                
                <div className="fg mb-3">
                  <label>차량 가격 (원)</label>
                  <input 
                    type="number" 
                    value={leaseCarPrice} 
                    onChange={(e) => setLeaseCarPrice(parseFloat(e.target.value) || 0)} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">할부 고정 금리</span>
                    <span className="slider-value">{leaseRate}%</span>
                  </div>
                  <input 
                    type="range" 
                    min={2} 
                    max={12} 
                    step={0.1} 
                    value={leaseRate} 
                    onChange={(e) => setLeaseRate(parseFloat(e.target.value))} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">선납금 비율</span>
                    <span className="slider-value">{leaseDownRate}%</span>
                  </div>
                  <input 
                    type="range" 
                    min={0} 
                    max={50} 
                    step={5} 
                    value={leaseDownRate} 
                    onChange={(e) => setLeaseDownRate(parseInt(e.target.value))} 
                  />
                </div>
              </div>
            </div>

            {/* 안전 마진 진단 배너 */}
            <div className={`alert alert-${leaseResults.riskLevel} text-sm font-medium`}>
              월 평균 세후 소득 ({fmt(profile?.avgIncome || 6500000)}) 대비 리스 실질 지출 부담률: {leaseResults.dr}% {
                leaseResults.dr > 20 
                  ? '⚠️ 가용현금이 조기 고갈될 위험이 높습니다. 월 리스료를 재조정하십시오.' 
                  : leaseResults.dr > 15 
                  ? '⚠️ 생활 변동비 여유 폭이 제한적입니다. 고정비 축소가 수반되어야 합니다.' 
                  : '✨ 본 가계 재무 흐름 기준 충분히 감내할 수 있는 안전한 마진입니다.'
              }
            </div>

            {/* 소비성향 및 가용자금 기반 최적 차량 예산 추천 엔진 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <span className="text-[#00D4FF]">🎯</span>
                  <span>소비 성향 & 가용 자금 기반 최적 차량 예산 추천</span>
                </div>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    나의 실제 현금흐름 연동 중
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    소비성향 표준모델 연동 중 (실가계부 업로드 시 자동 맞춤)
                  </span>
                )}
              </div>

              <div className="space-y-4 pt-1">
                {/* 현재 상태 어드바이스 패널 */}
                <div className={`p-3.5 rounded-xl border ${leaseResults.recBgColor} flex items-start gap-2.5`}>
                  <span className="text-base">💡</span>
                  <div className="text-xs leading-relaxed">
                    <span className="font-bold block mb-0.5 text-white">
                      현금흐름 진단 결과: <span className={leaseResults.recColor}>{leaseResults.recStatus.toUpperCase()} ({leaseResults.freeRatio}% 점유)</span>
                    </span>
                    <span className="text-[#8BA3BC]">{leaseResults.recDesc}</span>
                  </div>
                </div>

                {/* 이상 고액 거래(오파싱 의심 건) 경고 및 해결 패널 */}
                {suspiciousItems.length > 0 && (
                  <div className="p-3.5 rounded-xl border border-red-500/30 bg-red-500/10 space-y-3">
                    <div className="flex items-start gap-2.5 text-red-400">
                      <span className="text-base">⚠️</span>
                      <div className="text-xs leading-relaxed">
                        <span className="font-bold block mb-0.5 text-white">
                          이상 고액 지출 의심거래가 감지되었습니다!
                        </span>
                        <span className="text-[#B9C6D5]">
                          가계부 엑셀 내 <b>승인번호, 카드번호, 계좌잔액</b> 등이 금액란에 오파싱되어 자금이 급격히 왜곡되는 현상(예: 고액지출 또는 생활비가 {fmt(profile?.avgFixed + profile?.avgVar || 0)} 대로 높게 인식되는 문제)이거나, 한 차례 큰 보증금/일시금 납부 성격의 금액일 가능성이 높습니다. 아래 내역을 확인하고 불필요하거나 잘못된 내역은 삭제해 주세요!
                        </span>
                      </div>
                    </div>
                    <div className="space-y-1.5 pl-7">
                      {suspiciousItems.map((item, idx) => (
                        <div key={idx} className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 bg-[#0B1E36] p-2.5 rounded-lg border border-red-500/10 text-[11px]">
                          <div className="font-mono text-[#8BA3BC]">
                            <span className="text-red-400 font-semibold">[{item.month}]</span> {item.item.date} | <span className="text-white font-medium">{item.item.desc}</span> (분류: {item.item.cat})
                          </div>
                          <div className="flex items-center gap-2 justify-between sm:justify-end">
                            <span className="font-mono font-bold text-red-400 text-xs text-right min-w-[100px]">
                              {fmt(item.item.amount)}
                            </span>
                            <button
                              onClick={() => deleteSuspiciousItem(item.month, item.itemType, item.originalIndex)}
                              className="px-2 py-1 rounded bg-red-600 hover:bg-red-500 text-white font-semibold transition-all shadow text-[10px]"
                            >
                              즉시 삭제
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {/* 가용 자금 대비 가능한 선 바 차트 */}
                <div className="bg-[#081525] p-4 rounded-xl border border-[#8BA3BC]/10">
                  <div className="flex justify-between items-center text-xs mb-3 text-[#8BA3BC]">
                    <div>
                      <span>평균 가용 자금 (월 잉여력): </span>
                      <span className="font-mono text-white font-semibold">{fmt(leaseResults.free)}</span>
                    </div>
                    <div>
                      <span>실부담 차량 월 유지비: </span>
                      <span className="font-mono text-[#00D4FF] font-semibold">{fmt(leaseResults.net)}</span>
                    </div>
                  </div>

                  {/* 게이지 바 */}
                  <div className="relative pt-6 pb-2">
                    {/* 게이지 트랙 */}
                    <div className="h-2.5 w-full bg-[#11243E] rounded-full flex overflow-hidden">
                      <div className="h-full bg-[#00C48C]/70 w-[20%]" title="안전선 (가용자금 ~20%)"></div>
                      <div className="h-full bg-[#00D4FF]/70 w-[20%]" title="적정선 (가용자금 20%~40%)"></div>
                      <div className="h-full bg-[#F0B429]/70 w-[20%]" title="한계선 (가용자금 40%~60%)"></div>
                      <div className="h-full bg-[#FF5C5C]/70 w-[40%]" title="위험선 (가용자금 60%~)"></div>
                    </div>

                    {/* 임계점 눈금 라벨 */}
                    <div className="flex justify-between text-[10px] text-[#4A6080] font-mono mt-1 px-1">
                      <span>0</span>
                      <span>{fmt(leaseResults.recSafeLimit)} (안전추천 20%)</span>
                      <span>{fmt(leaseResults.recNormalLimit)} (적정균형 40%)</span>
                      <span>{fmt(leaseResults.recBorderLimit)} (타협한계 60%)</span>
                    </div>

                    {/* 현재 차량 실부담 포인터 핀 */}
                    {(() => {
                      const posPercent = Math.min(100, Math.max(0, leaseResults.freeRatio));
                      const pinColor = leaseResults.freeRatio > 60 
                        ? 'bg-[#FF5C5C] text-[#FF5C5C] border-[#FF5C5C]/30' 
                        : leaseResults.freeRatio > 40 
                        ? 'bg-[#F0B429] text-[#F0B429] border-[#F0B429]/30'
                        : leaseResults.freeRatio > 20 
                        ? 'bg-[#00D4FF] text-[#00D4FF] border-[#00D4FF]/30'
                        : 'bg-[#00C48C] text-[#00C48C] border-[#00C48C]/30';

                      return (
                        <div 
                          className="absolute -top-1 transition-all duration-300 transform -translate-x-1/2 flex flex-col items-center"
                          style={{ left: `${posPercent}%` }}
                        >
                          <span className={`text-[9.5px] px-1.5 py-0.5 rounded font-mono font-bold text-white ${pinColor} bg-[#081525]/95 shadow-md border mb-0.5 whitespace-nowrap`}>
                            현재 {fmt(leaseResults.net)} ({leaseResults.freeRatio}%)
                          </span>
                          <div className={`w-2.5 h-2.5 rounded-full ${pinColor} border-2 border-[#0B1E36]`}></div>
                        </div>
                      );
                    })()}
                  </div>
                </div>

                {/* 구간별 가이드 테이블 */}
                <div className="grid grid-cols-1 md:grid-cols-4 gap-2 text-center text-xs">
                  <div className="bg-[#081525]/60 p-2.5 rounded-xl border border-[#00C48C]/20">
                    <span className="text-[10px] text-[#00C48C] font-semibold block mb-0.5">🟢 초안전 추천선 (~20%)</span>
                    <span className="font-mono text-white font-medium">~ {fmt(leaseResults.recSafeLimit)}</span>
                  </div>
                  <div className="bg-[#081525]/60 p-2.5 rounded-xl border border-[#00D4FF]/20">
                    <span className="text-[10px] text-[#00D4FF] font-semibold block mb-0.5">🔵 적정 균형선 (20%~40%)</span>
                    <span className="font-mono text-white font-medium">{fmt(leaseResults.recSafeLimit + 100)} ~ {fmt(leaseResults.recNormalLimit)}</span>
                  </div>
                  <div className="bg-[#081525]/60 p-2.5 rounded-xl border border-[#F0B429]/20">
                    <span className="text-[10px] text-[#F0B429] font-semibold block mb-0.5">🟡 타협 한계선 (40%~60%)</span>
                    <span className="font-mono text-white font-medium">{fmt(leaseResults.recNormalLimit + 100)} ~ {fmt(leaseResults.recBorderLimit)}</span>
                  </div>
                  <div className="bg-[#081525]/60 p-2.5 rounded-xl border border-[#FF5C5C]/20">
                    <span className="text-[10px] text-[#FF5C5C] font-semibold block mb-0.5">🔴 적자 위험선 (60% 초과)</span>
                    <span className="font-mono text-white font-medium">{fmt(leaseResults.recBorderLimit + 100)} 초과</span>
                  </div>
                </div>
              </div>
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>나의 실제 가계부 연계 정합성 진단</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">월 평균 세후 소득</div>
                      <div className="font-mono text-sm font-semibold text-[#E8F0F8]">{fmt(profile.avgIncome)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">한 달 기본 생활비 (고정+변동)</div>
                      <div className="font-mono text-sm font-semibold text-[#FF5C5C]">{fmt(profile.avgFixed + profile.avgVar)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">현재 평균 월 가용 자금</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(profile.avgFree)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">차량 유지 시 예상 여유 자금</div>
                      <div className={`font-mono text-sm font-semibold ${leaseResults.leasePostFree >= 300000 ? 'text-[#00C48C]' : leaseResults.leasePostFree > 0 ? 'text-[#F0B429]' : 'text-[#FF5C5C]'}`}>
                        {fmt(leaseResults.leasePostFree)}
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs">
                    {leaseResults.leasePostFree < 0 ? (
                      <div className="text-red-400">
                        <span className="font-bold">🚨 [가용 자금 적자 경고]: </span>
                        차량 운영비(<span className="font-semibold text-white">{fmt(leaseResults.net)}</span>)가 현재 월평균 가용 자금(<span className="font-semibold text-white">{fmt(profile.avgFree)}</span>)을 초과하여 매달 <span className="underline font-bold font-mono">{fmt(Math.abs(leaseResults.leasePostFree))}</span> 가량의 마이너스가 누적될 위험이 있습니다! 생활비를 감축하거나 훨씬 등급이 낮고 저렴한 차종을 택하지 않으면 가계 안정성이 크게 흔들리게 됩니다.
                      </div>
                    ) : leaseResults.leasePostFree < 300000 ? (
                      <div className="text-amber-400">
                        <span className="font-bold">⚠️ [자금 버퍼 주의]: </span>
                        차량을 유지하고 나면 매수/저축 여력으로 남는 한 달 가선이 <span className="font-bold font-mono text-white">{fmt(leaseResults.leasePostFree)}</span>으로 매우 얇아집니다. 경조사, 병원비, 수리비 등 불확실한 지출이 찾아올 때 신용카드로 메워야 하는 '지출 연쇄 침체'가 야기될 수 있어 각별한 대비와 기획이 권장됩니다.
                      </div>
                    ) : (
                      <div className="text-green-400">
                        <span className="font-bold">✅ [안정 균형 조건 충족]: </span>
                        차량을 성공적으로 인수하여 운영한 뒤에도 매월 <span className="font-bold font-mono text-white">{fmt(leaseResults.leasePostFree)}</span>가량의 풍성한 저축 및 가용 완충벽이 유지됩니다! 본 가계 자금 흐름에서 계획하고 계신 차량 계약 조건은 충분히 감내할 수 있는 건강한 재무 결정입니다.
                      </div>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>아직 본인의 실제 가계 통장 및 카드 거래 명세서 데이터를 마운트하지 않으셨습니다!</b><br />
                    상단 좌측 <b>[내역 입력]</b> 메뉴에서 본인의 가계 데이터(엑셀 또는 PDF)를 단 1개월이라도 업로드 및 저장하시면, 평균 소득 및 잉여 자금 흐름을 자동으로 학습하여 <b>이 차가 내 소득선에서 정말 안전하게 운영 가능한지</b> 1:1 맞춤 정밀 가계 진단을 내려드립니다.
                  </div>
                </div>
              )}
            </div>

            {/* 시뮬레이터 요약 메트릭 */}
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
              <div className="metric">
                <div className="metric-label">리스 월 실부담</div>
                <div className="metric-value text-[#00D4FF]">{fmt(leaseResults.net)}</div>
                <div className="metric-sub">지원이 반영된 순 부담</div>
              </div>
              <div className="metric">
                <div className="metric-label">할부 표준 월상환</div>
                <div className="metric-value text-[#E8F0F8]">{fmt(leaseResults.instM)}</div>
                <div className="metric-sub">원리금 분할 원상액</div>
              </div>
              <div className="metric">
                <div className="metric-label">총 납부 원금차이</div>
                <div className="metric-value text-[#00C48C]">{fmt(Math.abs(leaseResults.saving))}</div>
                <div className="metric-sub">{leaseResults.saving > 0 ? '리스 지출이 상대적 저렴' : '할부 구매가 상대적 저렴'}</div>
              </div>
              <div className="metric">
                <div className="metric-label">총 소득 비중률</div>
                <div className="metric-value text-[#F0B429]">{leaseResults.dr}%</div>
                <div className="metric-sub">리스 순부담 소득 점유도</div>
              </div>
            </div>

            <div className="col2">
              <div className="card">
                <div className="card-title">리스 구조 명세</div>
                <div className="flex flex-col gap-1 text-xs">
                  <div className="data-row"><span>매달 청구 월 리스비</span><span className="font-mono">{fmt(leaseMonthly)}</span></div>
                  <div className="data-row"><span>기름값 혜택 (차감형)</span><span className="font-mono text-[#00C48C]">-{fmt(leaseFuel)}</span></div>
                  <div className="data-row font-semibold"><span>실부담 월 비용</span><span className="font-mono text-[#00D4FF]">{fmt(leaseResults.net)}</span></div>
                  <div className="data-row text-[#8BA3BC]"><span>만기 계약 총 발생료</span><span className="font-mono">{fmt(leaseMonthly * leaseTerm)}</span></div>
                </div>
              </div>

              <div className="card">
                <div className="card-title">할부 구조 명세</div>
                <div className="flex flex-col gap-1 text-xs">
                  <div className="data-row"><span>할부 선납금 수준 ({leaseDownRate}%)</span><span className="font-mono text-[#FF5C5C]">{fmt(leaseResults.downAmt)}</span></div>
                  <div className="data-row"><span>대출 원리금 분할액</span><span className="font-mono">{fmt(leaseResults.instM)}</span></div>
                  <div className="data-row"><span>계약 만기 총 이자 발생</span><span className="font-mono text-[#FF5C5C]">{fmt(leaseResults.downAmt + leaseResults.instM * leaseTerm - leaseCarPrice)}</span></div>
                  <div className="data-row font-semibold"><span>최종 인수 차량 원가</span><span className="font-mono text-[#00D4FF]">{fmt(leaseResults.downAmt + leaseResults.instM * leaseTerm)}</span></div>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* ──────── 4. 대출 금리 변동 시뮬레이터 ──────── */}
        {activePage === 'rate' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Mortgage</div>
              <h1 className="page-title">대출 금리 변동</h1>
              <p className="page-desc">금리 기조가 급변할 때 내 현금지도의 생존력(DTI) 상태를 진척합니다</p>
            </div>

            <div className="col2">
              <div className="card">
                <div className="card-title">대출 정보</div>
                <div className="fg mb-3">
                  <label>대출 원금 잔액 (원)</label>
                  <input 
                    type="number" 
                    value={rateBal} 
                    onChange={(e) => setRateBal(parseFloat(e.target.value) || 0)} 
                  />
                </div>
                <div className="fg">
                  <label>잔여 연도 상환 기간 (년)</label>
                  <input 
                    type="number" 
                    value={rateYr} 
                    onChange={(e) => setRateYr(parseInt(e.target.value) || 0)} 
                  />
                </div>
              </div>

              <div className="card">
                <div className="card-title">금리 시나리오</div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기준 금리</span>
                    <span className="slider-value">{rateCurr}%</span>
                  </div>
                  <input 
                    type="range" 
                    min={1} 
                    max={8} 
                    step={0.1} 
                    value={rateCurr} 
                    onChange={(e) => setRateCurr(parseFloat(e.target.value))} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">금리 급등 시나리오</span>
                    <span className="slider-value">{rateUp}%</span>
                  </div>
                  <input 
                    type="range" 
                    min={1} 
                    max={10} 
                    step={0.1} 
                    value={rateUp} 
                    onChange={(e) => setRateUp(parseFloat(e.target.value))} 
                  />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">금리 인하 우대 조건</span>
                    <span className="slider-value">{rateDn}%</span>
                  </div>
                  <input 
                    type="range" 
                    min={0.5} 
                    max={8} 
                    step={0.1} 
                    value={rateDn} 
                    onChange={(e) => setRateDn(parseFloat(e.target.value))} 
                  />
                </div>
              </div>
            </div>

            {/* 금리 경보 지시 배너 */}
            <div className={`alert alert-${rateResults.riskLevel} text-sm font-medium`}>
              현재 DTI: {rateResults.dti}% → {rateUp}% 상향 시 예상 DTI: {rateResults.dtiU}% {
                rateResults.dtiU > 50 
                  ? '🚨 상환압박 한계선을 돌파하여 대수술 수준의 소비 감축이나 저금리 대환 대책이 절급합니다.' 
                  : rateResults.dtiU > 40 
                  ? '⚠️ 가계 위험 수위에 접근합니다. 생활 비상금을 두텁게 쌓고 예산을 통제하여 준비하세요.' 
                  : '✨ 금리가 급등하여도 가계 완충력이 충분히 견뎌낼 수 있는 범위입니다.'
              }
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>금리 변동에 따른 나의 실제 가용자금 여력 변화</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 월 평균 고정비</div>
                      <div className="font-mono text-sm font-semibold text-[#E8F0F8]">{fmt(profile.avgFixed)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#FF5C5C] mb-1">금리 급등 시 추가 고정비</div>
                      <div className="font-mono text-sm font-semibold text-[#FF5C5C] font-semibold">+{fmt(Math.max(0, Math.round(rateResults.mu - rateResults.mc)))}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">현재 평균 월 가용 자금</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(profile.avgFree)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">금리 급등 시 예상 가용 자금</div>
                      <div className={`font-mono text-sm font-semibold ${profile.avgFree - (rateResults.mu - rateResults.mc) >= 300000 ? 'text-[#00C48C]' : profile.avgFree - (rateResults.mu - rateResults.mc) > 0 ? 'text-[#F0B429]' : 'text-[#FF5C5C]'}`}>
                        {fmt(Math.round(profile.avgFree - (rateResults.mu - rateResults.mc)))}
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs">
                    {profile.avgFree - (rateResults.mu - rateResults.mc) < 0 ? (
                      <div className="text-red-400">
                        <span className="font-bold">🚨 [가용 자금 적자 경고]: </span>
                        금리가 <span className="font-semibold text-white">{rateUp}%</span>로 상승하면 추가 고정 지출(<span className="font-bold text-white">+{fmt(Math.round(rateResults.mu - rateResults.mc))}</span>)로 인해, 현재의 월평균 가용 자산 완충선이 적자로 무너져 매달 <span className="underline font-bold font-mono text-white">{fmt(Math.abs(Math.round(profile.avgFree - (rateResults.mu - rateResults.mc))))}</span>의 신규 적자가 발생합니다! 고정비 구조조정을 계획하시거나, 고정금리로의 조기 전환을 정밀 검토하십시오.
                      </div>
                    ) : profile.avgFree - (rateResults.mu - rateResults.mc) < 300000 ? (
                      <div className="text-amber-400">
                        <span className="font-bold">⚠️ [가계 적자 경계]: </span>
                        시나리오 금리 상승 부담을 반영하고 나면 월 저축 여력(가용 버퍼)이 <span className="font-bold font-mono text-white">{fmt(Math.round(profile.avgFree - (rateResults.mu - rateResults.mc)))}</span>까지 축소되어, 작은 비정기 지출 폭등에도 쉽게 적자로 전이될 수 있는 가냘픈 상태가 됩니다. 비상 예비금을 미리 평소의 1.5배 이상 축적해둘 것을 권장합니다.
                      </div>
                    ) : (
                      <div className="text-green-400">
                        <span className="font-bold">✅ [안정적 체력 가동]: </span>
                        금리가 예측 시나리오 최대인 <span className="font-semibold text-white">{rateUp}%</span>까지 수직 상승하여 매월 가계 고정비가 늘어나더라도, 평상시 탄탄한 저축 여건 덕에 월 <span className="font-bold font-mono text-white">{fmt(Math.round(profile.avgFree - (rateResults.mu - rateResults.mc)))}</span>씩 꾸준히 순 가용 자산이 모입니다. 가계 안전성이 굳건하게 유지되고 있음을 시사합니다.
                      </div>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>아직 실제 가계 데이터를 올리지 않으셨습니다!</b><br />
                    좌측 메뉴의 <b>[내역 입력]</b>에서 명세서 자료를 저장하시면, 수집된 소득과 생활 소비 총량에 맞춰 <b>금리가 오를 때 내 생활 저축 자금이 적자로 붕괴되는지 여부</b>를 자동으로 1:1 진단하고 재무 긴급 처방 리포트를 드립니다.
                  </div>
                </div>
              )}
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
              <div className="metric">
                <div className="metric-label">현재 월 원리금액</div>
                <div className="metric-value text-[#E8F0F8]">{fmt(rateResults.mc)}</div>
                <div className="metric-sub">DTI {rateResults.dti}%</div>
              </div>
              <div className="metric warn">
                <div className="metric-label">금리 급등 시</div>
                <div className="metric-value text-[#FF5C5C]">{fmt(rateResults.mu)}</div>
                <div className="metric-sub">매월 +{fmt(Math.round(rateResults.mu - rateResults.mc))} 추가</div>
              </div>
              <div className="metric good">
                <div className="metric-label">금리 인하 시</div>
                <div className="metric-value text-[#00C48C]">{fmt(rateResults.md)}</div>
                <div className="metric-sub">매월 -{fmt(Math.round(rateResults.mc - rateResults.md))} 여유 확보</div>
              </div>
              <div className="metric info">
                <div className="metric-label">급등 시 총이자 증가액</div>
                <div className="metric-value text-[#00D4FF] font-mono">{fmt(rateResults.addInterest)}</div>
                <div className="metric-sub">남은 {rateYr}년 총 누적액</div>
              </div>
            </div>
          </div>
        )}

        {/* ──────── 5. 연봉 인상 시나리오 시뮬레이터 ──────── */}
        {activePage === 'salary' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Income</div>
              <h1 className="page-title">연봉 인상 시나리오</h1>
              <p className="page-desc">소득 선박이 커질 때 내 미래 순 자금 형성 가속도를 동적으로 산출해줍니다</p>
            </div>

            <div className="col2 mb-3">
              <div className="card">
                <div className="card-title">현재 소득</div>
                <div className="fg">
                  <label>세전 현재 총 연봉 계약 금액 (원)</label>
                  <input 
                    type="number" 
                    value={salaryGross} 
                    onChange={(e) => setSalaryGross(parseFloat(e.target.value) || 0)} 
                  />
                  <span className="text-[11px] text-[#8BA3BC] mt-1 italic">세후 실수령액은 원천징수 평균 16.5% 세액 격리를 적용해 계산됩니다</span>
                </div>
              </div>

              <div className="card">
                <div className="card-title">인상률 시나리오</div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">보수적</span>
                    <span className="slider-value">{salaryLow}%</span>
                  </div>
                  <input type="range" min={0} max={15} step={0.5} value={salaryLow} onChange={(e) => setSalaryLow(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기대치</span>
                    <span className="slider-value">{salaryMid}%</span>
                  </div>
                  <input type="range" min={0} max={20} step={0.5} value={salaryMid} onChange={(e) => setSalaryMid(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">목표치</span>
                    <span className="slider-value">{salaryHigh}%</span>
                  </div>
                  <input type="range" min={0} max={30} step={0.5} value={salaryHigh} onChange={(e) => setSalaryHigh(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기간</span>
                    <span className="slider-value">{salaryYrs}년</span>
                  </div>
                  <input type="range" min={1} max={20} step={1} value={salaryYrs} onChange={(e) => setSalaryYrs(parseInt(e.target.value))} />
                </div>
              </div>
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>연봉의 점진적 인상과 실가용 자금 성장 탄력도</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 월 평균 세후 소득</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(profile.avgIncome)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 월 가용 자금</div>
                      <div className="font-mono text-sm font-semibold text-[#00C48C]">{fmt(profile.avgFree)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">{salaryYrs}년 후 예상 가용자금 (기대)</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(salaryResults.finalM)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 대비 가용 자금 배수</div>
                      <div className="font-mono text-sm font-semibold text-[#F0B429]">
                        {profile.avgFree > 0 ? (salaryResults.finalM / profile.avgFree).toFixed(1) : '0.0'}배 증가
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs text-[#8BA3BC]">
                    <div>
                      <span className="font-bold text-[#E8F0F8]">💡 [소득 성장에 따른 부의 축적 조언]: </span>
                      현재 나의 월 생활 소비 지출(<span className="font-semibold text-white">{fmt(profile.avgFixed + profile.avgVar)}</span>) 규격을 앞으로도 확고히 통제한다는 전제 하에, 연봉이 <span className="font-semibold text-white">연 {salaryMid}%</span>씩 꾸준히 인상될 시 <span className="font-semibold text-white">{salaryYrs}년 후</span> 가용 적립 자산은 매월 <span className="font-bold text-green-400 font-mono">{fmt(salaryResults.finalM)}</span>까지 거대해집니다! 연봉 인상으로 더 많이 번다고 해서 소비를 무절제하게 키우지 않고 인상분의 최소 50% 이상을 고스란히 저축/투자 계좌로 자동 전출하여 '자산 컴파운딩(복리) 눈사람'을 불려나가는 전략이 필수적입니다.
                    </div>
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>실제 가계 데이터를 등록하면 더욱 실감나는 미래 자산 속도를 볼 수 있습니다!</b><br />
                    <b>[내역 입력]</b>에서 한 달 치 내역이라도 업로드하여 고정비와 변동비의 평균을 확보하시면, 연봉이 인상될 때 <b>소비 지출 습관이 유지되는 조건 하에 나의 순여유 자금이 연차별로 얼마나 빠르고 단단하게 가중되는지</b> 실제 눈으로 보실 수 있습니다.
                  </div>
                </div>
              )}
            </div>

            {/* 연도별 현황표 */}
            <div className="card">
              <div className="card-title">연도별 세후 월소득 & 가용자금 예측</div>
              <div className="max-h-60 overflow-y-auto">
                <table>
                  <thead>
                    <tr>
                      <th>연도</th>
                      <th style={{ color: '#00D4FF' }}>보수 {salaryLow}%</th>
                      <th style={{ color: '#00C48C' }}>기대 {salaryMid}%</th>
                      <th style={{ color: '#F0B429' }}>목표 {salaryHigh}%</th>
                    </tr>
                  </thead>
                  <tbody>
                    {salaryResults.rows.map((row) => (
                      <tr key={row.year}>
                        <td>{row.year}년 후</td>
                        <td className="td-mono text-[#00D4FF] text-xs">
                          {fmt(row.lowNet)} / <span className={row.lowFree >= 0 ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}>{fmt(row.lowFree)}</span>
                        </td>
                        <td className="td-mono text-[#00C48C] text-xs">
                          {fmt(row.midNet)} / <span className={row.midFree >= 0 ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}>{fmt(row.midFree)}</span>
                        </td>
                        <td className="td-mono text-[#F0B429] text-xs">
                          {fmt(row.highNet)} / <span className={row.highFree >= 0 ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}>{fmt(row.highFree)}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* ──────── 6. 비상금 적립 계획 시뮬레이터 ──────── */}
        {activePage === 'emergency' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Safety Net</div>
              <h1 className="page-title">비상금 적립 계획</h1>
              <p className="page-desc">가계 한달 지출수준에 맞춰 비상 방탱이 조절과 복리 파킹 시너지를 추정합니다</p>
            </div>

            <div className="col2">
              <div className="card">
                <div className="card-title">현재 상황</div>
                <div className="fg">
                  <label>현재 가용 가능한 파킹통장 비상금 잔고 (원)</label>
                  <input 
                    type="number" 
                    value={emgCurrent} 
                    onChange={(e) => setEmgCurrent(parseFloat(e.target.value) || 0)} 
                  />
                </div>
              </div>

              <div className="card">
                <div className="card-title">적립 설정</div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">목표 배수 (월 지출 기준)</span>
                    <span className="slider-value">{emgMult}개월치</span>
                  </div>
                  <input type="range" min={1} max={12} step={1} value={emgMult} onChange={(e) => setEmgMult(parseInt(e.target.value))} />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">월 적립액</span>
                    <span className="slider-value">{fmt(emgSave)}</span>
                  </div>
                  <input type="range" min={100000} max={3000000} step={50000} value={emgSave} onChange={(e) => setEmgSave(parseInt(e.target.value))} />
                </div>

                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">파킹통장 연이율</span>
                    <span className="slider-value">{emgRate}%</span>
                  </div>
                  <input type="range" min={1} max={7} step={0.1} value={emgRate} onChange={(e) => setEmgRate(parseFloat(e.target.value))} />
                </div>
              </div>
            </div>

            {/* 도달 배너 성과 요약 */}
            <div className={`alert alert-${emgResults.achieved ? 'ok' : 'warn'} text-sm font-medium`}>
              권장 비상안 마진: {fmt(emgResults.target)} — {
                emgResults.achieved 
                  ? '✨ 축하합니다! 이미 안전선 이상의 완벽한 생활 안전 방패 자금을 확보하신 상태입니다.' 
                  : `⚠️ 현재 목표액 도달까지 약 ${emgResults.months}개월 간의 꾸준한 자금 이동이 필요합니다.`
              }
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>나의 실제 소비지출액 기반 비상금 적정성 정비</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">실제 월 평균 생활비</div>
                      <div className="font-mono text-sm font-semibold text-[#FF5C5C]">{fmt(profile.avgFixed + profile.avgVar)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">희망 안정지탱 개월수</div>
                      <div className="font-mono text-sm font-semibold text-[#E8F0F8]">{emgMult}개월치</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">소비 정합 비상금 목표</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt((profile.avgFixed + profile.avgVar) * emgMult)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">여유 저축선 내 적립 비중</div>
                      <div className="font-mono text-sm font-semibold text-[#F0B429]">
                        {profile.avgFree > 0 ? Math.round(emgSave / profile.avgFree * 100) : 0}% 점유
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs text-[#8BA3BC]">
                    {emgResults.achieved ? (
                      <div className="text-green-400">
                        <span className="font-bold">✅ [비상 자산 충분성 통과]: </span>
                        현재 갖고 계신 현금 잔고(<span className="font-semibold text-white">{fmt(emgCurrent)}</span>)는 본인의 실제 평균 지출 규모에 기반한 과학적 필수 저지선인 <span className="font-bold text-white">{fmt((profile.avgFixed + profile.avgVar) * emgMult)}</span>을 넉넉하게 충족합니다! 안심하시고 월 가용자금은 파킹통장이 아닌 적립식 투자나 복리 성장형 자산으로 적극 회전시키셔도 좋습니다.
                      </div>
                    ) : (
                      <div>
                        <span className="font-bold text-amber-400">⚠️ [비상 대응 자력 정밀 진단]: </span>
                        실제 소비 성향상 <span className="font-semibold text-white">{emgMult}개월</span> 동안 소득이 끊겨도 생활을 이어가려면 총 <span className="font-semibold text-white">{fmt((profile.avgFixed + profile.avgVar) * emgMult)}</span>의 비상 예비자산이 필요합니다. 현재 매월 적립 가능한 금액(<span className="font-bold text-white">{fmt(emgSave)}</span>) 기준, 완충선을 메우는 데 <span className="font-bold text-white">{emgResults.months}개월</span>이 기동됩니다. {emgResults.months > 12 ? '달성까지 1년 이상의 오랜 시일이 소요되므로 일시적으로 변동비를 추가로 조여 단기 3개월 치 기초 완충금액을 초기에 서둘러 주입(벌크 업)하시기를 제안합니다.' : '이상적이고 신속한 적동 속도로 가계 파수꾼 자산이 모이고 있습니다.'}
                      </div>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>실제 월별 소비 지출 내역을 저장하시면 나만의 지출 맞춤형 안전망이 수립됩니다!</b><br />
                    <b>[내역 입력]</b>에서 자료를 저장하시면, 시스템이 월 최고/평균 지출 수위를 정밀 대조하여 <b>내가 실직하거나 소득이 끊겼을 때 가정이 버틸 수 있는 과학적인 최적 비상자금 목표와 최단 도달 전략</b>을 실시간 가이드해 줍니다.
                  </div>
                </div>
              )}
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
              <div className="metric">
                <div className="metric-label">목표 비상금</div>
                <div className="metric-value text-[#00D4FF]">{fmt(emgResults.target)}</div>
                <div className="metric-sub">지출의 {emgMult}배</div>
              </div>
              <div className="metric">
                <div className="metric-label">현재 잔액</div>
                <div className="metric-value text-[#E8F0F8]">{fmt(emgCurrent)}</div>
                <div className="metric-sub">달성률 {emgResults.ratio}%</div>
              </div>
              <div className="metric text-center relative">
                <div className="metric-label">달성까지</div>
                <div className="metric-value text-[#FF5C5C]">{emgResults.achieved ? '완료' : `${emgResults.months}개월`}</div>
                <div className="metric-sub">매월 {fmt(emgSave)} 적립</div>
              </div>
              <div className="metric">
                <div className="metric-label">파킹 이자</div>
                <div className="metric-value text-[#00C48C]">{fmt(emgResults.interest)}</div>
                <div className="metric-sub">연이율 {emgRate}%</div>
              </div>
            </div>

            <div className="card">
              <div className="card-title">적립 로드맵</div>
              
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-5">
                <div>
                  <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                    <span>달성률 (현재 잔액 대비 목표 비상금)</span>
                    <span className="font-mono text-[#00D4FF] font-semibold">{emgResults.ratio}%</span>
                  </div>
                  <div className="prog-wrap">
                    <div className="prog-bar bg-[#00D4FF]" style={{ width: `${emgResults.ratio}%` }}></div>
                  </div>
                </div>
                <div>
                  <div className="flex justify-between text-xs text-[#8BA3BC] mb-1">
                    <span>월적립 / 소득 비중</span>
                    <span className="font-mono text-[#F0B429] font-semibold">{emgResults.saveRatio}%</span>
                  </div>
                  <div className="prog-wrap">
                    <div className="prog-bar bg-[#F0B429]" style={{ width: `${emgResults.saveRatio}%` }}></div>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-2">
                {emgResults.roadmap.map((pt) => (
                  <div key={pt.mo} className="p-3 bg-[#1E3A5F]/40 border border-[#8BA3BC]/10 rounded-lg text-center">
                    <div className="text-[10px] text-[#8BA3BC] mb-1">{pt.mo}개월 후 잔액</div>
                    <div className="text-xs font-semibold font-mono text-[#E8F0F8]">{fmt(pt.bal)}</div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* ──────── 7. 연금 수령액 예측 시뮬레이터 ──────── */}
        {activePage === 'pension' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Retirement</div>
              <h1 className="page-title">연금 수령액 예측</h1>
              <p className="page-desc">은퇴 목표 나이와 예상 수익률에 따른 미래 은퇴 자산 및 분할 수령액을 동적으로 계산합니다</p>
            </div>

            <div className="col2 mb-3">
              <div className="card space-y-3 p-5 bg-[#0F1F3D]">
                <div className="card-title mb-0">기본 정보</div>
                <div className="grid grid-cols-2 gap-3 mt-3">
                  <div className="fg">
                    <label>내 현재 나이 (세)</label>
                    <input type="number" value={penAge} onChange={(e) => setPenAge(parseInt(e.target.value) || 0)} />
                  </div>
                  <div className="fg">
                    <label>은퇴 목표 시점 (세)</label>
                    <input type="number" value={penRetire} onChange={(e) => setPenRetire(parseInt(e.target.value) || 0)} />
                  </div>
                  <div className="fg">
                    <label>분할 수령 기간 (년)</label>
                    <input type="number" value={penPeriod} onChange={(e) => setPenPeriod(parseInt(e.target.value) || 0)} />
                  </div>
                  <div className="fg">
                    <label>기납 연금 적립액 (원)</label>
                    <input type="number" value={penCurr} onChange={(e) => setPenCurr(parseFloat(e.target.value) || 0)} />
                  </div>
                </div>
              </div>

              <div className="card">
                <div className="card-title">수익률 시나리오</div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">월 납입액</span>
                    <span className="slider-value">{fmt(penMonthly)}</span>
                  </div>
                  <input type="range" min={100000} max={2000000} step={50000} value={penMonthly} onChange={(e) => setPenMonthly(parseInt(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">보수 수익률</span>
                    <span className="slider-value">{penRL}%</span>
                  </div>
                  <input type="range" min={1} max={8} step={0.5} value={penRL} onChange={(e) => setPenRL(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기대 수익률</span>
                    <span className="slider-value">{penRM}%</span>
                  </div>
                  <input type="range" min={1} max={12} step={0.5} value={penRM} onChange={(e) => setPenRM(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">낙관 수익률</span>
                    <span className="slider-value">{penRH}%</span>
                  </div>
                  <input type="range" min={1} max={15} step={0.5} value={penRH} onChange={(e) => setPenRH(parseFloat(e.target.value))} />
                </div>
              </div>
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>현재 나의 소비수준 대비 미래 은퇴소득 충족률</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 월 평균 총지출</div>
                      <div className="font-mono text-sm font-semibold text-[#FF5C5C]">{fmt(profile.avgFixed + profile.avgVar)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">은퇴 목표 필요액 (지출의 70%)</div>
                      <div className="font-mono text-sm font-semibold text-[#E8F0F8]">{fmt(Math.round((profile.avgFixed + profile.avgVar) * 0.7))}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">예상 은퇴 월 연금액 (기대)</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(penResults.dM)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">예상 은퇴 은퇴 자금 갭 (월)</div>
                      <div className={`font-mono text-sm font-semibold ${((profile.avgFixed + profile.avgVar) * 0.7) - penResults.dM < 0 ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}`}>
                        {fmt(Math.max(0, Math.round(((profile.avgFixed + profile.avgVar) * 0.7) - penResults.dM)))}
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs text-[#8BA3BC]">
                    {penResults.dM >= (profile.avgFixed + profile.avgVar) * 0.7 ? (
                      <div className="text-green-400">
                        <span className="font-bold">✅ [은퇴 소득 방어 완선]: </span>
                        기대수익률 기준 은퇴 시 수령액(<span className="font-semibold text-white">{fmt(penResults.dM)}</span>)이 현재 기조의 실제 필요 생활 수준(<span className="font-semibold text-white">{fmt(Math.round((profile.avgFixed + profile.avgVar) * 0.7))}</span>)을 초과하여 은퇴 예산이 100% 이상 완벽하게 구축됩니다! 저축 비율과 연금 관리 고삐를 계속 지탱해 나가시면 평온한 은퇴 지도가 그려집니다.
                      </div>
                    ) : (
                      <div>
                        {Math.round((penResults.dM) / ((profile.avgFixed + profile.avgVar) * 0.7) * 100) >= 50 ? (
                          <div className="text-amber-400">
                            <span className="font-bold">⚠️ [은퇴 소득 일부 부족]: </span>
                            계획한 연금 적립액 가동 시, 은퇴 후 필요 비용의 약 <span className="font-bold text-white font-mono">{Math.round((penResults.dM) / ((profile.avgFixed + profile.avgVar) * 0.7) * 100)}%</span>가 커버됩니다. 예상 은퇴 월 갭 <span className="font-bold font-mono text-white">{fmt(Math.max(0, Math.round(((profile.avgFixed + profile.avgVar) * 0.7) - penResults.dM)))}</span>를 메우려면 국민연금 수령 추계를 더하고, 퇴직연금 IRP 계좌의 예산 공제 한도(연 900만원)를 추가 확보하여 개인연금 복리 스노우볼을 지속 보강해야 합니다.
                          </div>
                        ) : (
                          <div className="text-red-400">
                            <span className="font-bold">🚨 [은퇴 자금 소득 절벽]: </span>
                            현재 생활 지출 성향과 연금 납입률 매칭 결과, 은퇴 소비 충족률이 단 <span className="font-bold text-white font-mono">{Math.round((penResults.dM) / ((profile.avgFixed + profile.avgVar) * 0.7) * 100)}%</span>에 그쳐 은퇴 후 심각한 재무 절벽 우려가 있습니다. 월 납입액(<span className="font-semibold text-white">{fmt(penMonthly)}</span>)을 점증적으로 확대하거나 은퇴 목표 나이를 다소 뒤로 연장하여 복리 윈도우를 더 길게 활용하는 대수술이 장려됩니다.
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>나의 실제 소비/지출 규모를 마운트하여 은퇴 시 소득 대체 비율을 확인해보세요!</b><br />
                    <b>[내역 입력]</b>에서 가계부 내역을 업로드하시면, 은퇴 후 동일 품격의 안온함을 유지하는 데 <b>연금이 내 실제 지출 성향의 몇 %를 대신해 커버해 주는지</b> 과학적 수치로 가시화해 드립니다.
                  </div>
                </div>
              )}
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
              <div className="metric">
                <div className="metric-label">납입 기간</div>
                <div className="metric-value text-[#00D4FF]">{penResults.yrs}년</div>
                <div className="metric-sub">{penAge}세 &rarr; {penRetire}세</div>
              </div>
              <div className="metric good">
                <div className="metric-label">은퇴자산 (기대)</div>
                <div className="metric-value text-[#00C48C]">{fmt(penResults.fM)}</div>
                <div className="metric-sub">연 {penRM}% 운용 복리 기준</div>
              </div>
              <div className="metric text-center border border-[#00D4FF]/40 rounded-xl relative">
                <span className="absolute -top-2 left-1/2 -translate-x-1/2 bg-[#00D4FF] text-[#0A1628] font-bold text-[8px] px-2 py-0.2 rounded">BEST</span>
                <div className="metric-label mt-1">월 수령 (기대)</div>
                <div className="metric-value text-[#00D4FF] text-xl font-bold font-mono">{fmt(penResults.dM)}</div>
                <div className="metric-sub">{penPeriod}년 분할 세전</div>
              </div>
              <div className="metric">
                <div className="metric-label">총 납입원금</div>
                <div className="metric-value text-[#8BA3BC]">{fmt(penResults.totalPaid)}</div>
                <div className="metric-sub">기납입 포함</div>
              </div>
            </div>

            {/* 시나리오 테이블 */}
            <div className="card">
              <div className="card-title">시나리오별 은퇴 자산 및 월 수령액</div>
              <table>
                <thead>
                  <tr>
                    <th>시나리오</th>
                    <th>수익률</th>
                    <th>은퇴자산</th>
                    <th>월 수령액 ({penPeriod}년)</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td className="text-[#00D4FF]">보수</td>
                    <td className="td-mono">{penRL}%</td>
                    <td className="td-mono">{fmt(penResults.fL)}</td>
                    <td className="td-mono text-[#00D4FF] font-semibold">{fmt(penResults.dL)}</td>
                  </tr>
                  <tr>
                    <td className="text-[#00C48C]">기대</td>
                    <td className="td-mono">{penRM}%</td>
                    <td className="td-mono">{fmt(penResults.fM)}</td>
                    <td className="td-mono text-[#00C48C] font-semibold">{fmt(penResults.dM)}</td>
                  </tr>
                  <tr>
                    <td className="text-[#F0B429]">낙관</td>
                    <td className="td-mono">{penRH}%</td>
                    <td className="td-mono">{fmt(penResults.fH)}</td>
                    <td className="td-mono text-[#F0B429] font-semibold">{fmt(penResults.dH)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ──────── 8. 투자 수익률 시뮬레이터 ──────── */}
        {activePage === 'invest' && (
          <div className="page active">
            <div className="page-header">
              <div className="eyebrow">Simulator · Investment</div>
              <h1 className="page-title">투자 복리 수익률</h1>
              <p className="page-desc">가용 자급을 통해 목돈을 굴리거나 추가 매수하여 장기 복리로 불릴 때 자산 규모 예측을 지원합니다</p>
            </div>

            <div className="col2">
              <div className="card space-y-3 p-5 bg-[#0F1F3D]">
                <div className="card-title">투자 설정</div>
                <div className="fg mb-3">
                  <label>초기 투자금 (원)</label>
                  <input type="number" value={invSeed} onChange={(e) => setInvSeed(parseFloat(e.target.value) || 0)} />
                </div>
                <div className="fg mb-3">
                  <label>매월 추가 투자액 (원)</label>
                  <input type="number" value={invMonthly} onChange={(e) => setInvMonthly(parseFloat(e.target.value) || 0)} />
                </div>
                <div className="fg">
                  <label>목표 자산 규모 (원)</label>
                  <input type="number" value={invGoal} onChange={(e) => setInvGoal(parseFloat(e.target.value) || 0)} />
                </div>
              </div>

              <div className="card">
                <div className="card-title">수익률 & 기간</div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">보수 (예금/채권)</span>
                    <span className="slider-value">{invRL}%</span>
                  </div>
                  <input type="range" min={1} max={6} step={0.5} value={invRL} onChange={(e) => setInvRL(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">중립 (혼합형)</span>
                    <span className="slider-value">{invRM}%</span>
                  </div>
                  <input type="range" min={2} max={12} step={0.5} value={invRM} onChange={(e) => setInvRM(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">공격 (주식형)</span>
                    <span className="slider-value">{invRH}%</span>
                  </div>
                  <input type="range" min={3} max={20} step={0.5} value={invRH} onChange={(e) => setInvRH(parseFloat(e.target.value))} />
                </div>
                <div className="slider-group">
                  <div className="slider-header">
                    <span className="slider-label">기간</span>
                    <span className="slider-value">{invYrs}년</span>
                  </div>
                  <input type="range" min={1} max={40} step={1} value={invYrs} onChange={(e) => setInvYrs(parseInt(e.target.value))} />
                </div>
              </div>
            </div>

            {/* 나의 실제 현금흐름 정밀 매칭 분석 */}
            <div className="card mb-4 border border-[#00D4FF]/30 bg-[#0B1E36]/90">
              <div className="card-title flex items-center gap-2">
                <span className="text-[#00D4FF]">📊</span>
                <span>나의 실시간 가용자금 여력 대비 투자 비율 검토</span>
                {profile ? (
                  <span className="text-[10px] text-green-400 bg-green-500/10 border border-green-500/20 px-2 py-0.5 rounded-full font-sans">
                    실제 데이터 연동 완료
                  </span>
                ) : (
                  <span className="text-[10px] text-amber-400 bg-amber-500/10 border border-amber-500/20 px-2 py-0.5 rounded-full font-sans">
                    대조 샘플 데이터 기준 작동 중
                  </span>
                )}
              </div>

              {profile ? (
                <div className="space-y-4">
                  <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-center">
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">월 평균 세후 소득</div>
                      <div className="font-mono text-sm font-semibold text-[#E8F0F8]">{fmt(profile.avgIncome)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">현재 월 평균 가용 여력</div>
                      <div className="font-mono text-sm font-semibold text-[#00D4FF]">{fmt(profile.avgFree)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#00D4FF]/10">
                      <div className="text-[10px] text-[#00D4FF] mb-1">설정한 추가 월 투자액</div>
                      <div className="font-mono text-sm font-semibold text-[#00C48C]">{fmt(invMonthly)}</div>
                    </div>
                    <div className="bg-[#081525] p-2.5 rounded-lg border border-[#8BA3BC]/5">
                      <div className="text-[10px] text-[#8BA3BC] mb-1">가용여력 내 투자 점유율</div>
                      <div className="font-mono text-sm font-semibold text-[#F0B429]">
                        {profile.avgFree > 0 ? Math.round(invMonthly / profile.avgFree * 100) : 0}% 수준
                      </div>
                    </div>
                  </div>

                  <div className="p-3 bg-[#081525]/60 border border-[#8BA3BC]/10 rounded-xl leading-relaxed text-xs text-[#8BA3BC]">
                    {invMonthly > (profile.avgFree || 0) ? (
                      <div className="text-red-400">
                        <span className="font-bold">🚨 [투자 초과 위험 경고]: </span>
                        설정한 추가 월 투자액(<span className="font-semibold text-white">{fmt(invMonthly)}</span>)이 현재 월 평균 실제 가용할 수 있는 잉여여력(<span className="font-semibold text-white">{fmt(profile.avgFree)}</span>)을 상회하고 있습니다. 이 계획은 비상금의 고갈을 일으키거나 고정 지출 연체를 촉발할 수 있으므로, 월 투자 수위를 가용여력 기준 40% ~ 70%선으로 낮춰 시작하길 조언합니다.
                      </div>
                    ) : (
                      <div>
                        {profile.avgFree > 0 && Math.round(invMonthly / profile.avgFree * 100) >= 70 ? (
                          <div className="text-amber-400">
                            <span className="font-bold">⚠️ [적극적 자산 증대 포지션]: </span>
                            가용 자금의 <span className="font-bold text-white font-mono">{Math.round(invMonthly / profile.avgFree * 100)}%</span>를 미래 성장에 주입하는 단단한 최적 적극 모드입니다! 완벽하게 지출을 제어하고 있는 모습이지만, 갑작스러운 변동 지출을 충당할 완충 비상 파크 통장이 사전에 최소 3개월 치 확보되어 있는지 필히 체크하시기 바랍니다.
                          </div>
                        ) : (
                          <div className="text-green-400">
                            <span className="font-bold">✅ [안정 균형 투자 모드]: </span>
                            가용 자금 대비 부담률 <span className="font-bold text-white font-mono">{profile.avgFree > 0 ? Math.round(invMonthly / profile.avgFree * 100) : 0}%</span>의 지극히 건전하고 편안한 장기 동력 투자 포지션입니다. 가계 생활비 예산을 훼손하지 않고 복리 스노우볼을 불릴 수 있는 안전한 마진 상태이며, 숙련도에 따라 지출 절감을 유도해 투자 점유율을 50% 수준까지 가속하셔도 든든합니다.
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-xs text-[#8BA3BC] leading-relaxed p-3 bg-[#081525]/40 rounded-xl flex items-start gap-2">
                  <span>💡</span>
                  <div>
                    <b>실제 가용 자금 규모를 산출하면 한층 정합성 있는 투자 포트폴리오를 구성할 수 있습니다.</b><br />
                    상단 <b>[내역 입력]</b>에서 카드나 소득 내역서를 업로드해 순 가용 자산을 도출하시면, 본 시뮬레이터가 <b>가정의 안전을 훼손하지 않는 최고의 자금 순환 범위</b>를 산식 대조를 통해 동적이고 세련되게 계산해 드립니다.
                  </div>
                </div>
              )}
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
              <div className="metric">
                <div className="metric-label">{invYrs}년 후 (보수)</div>
                <div className="metric-value text-[#00D4FF]">{fmt(invResults.fL)}</div>
                <div className="metric-sub">납입 {fmt(invResults.totalIn)}</div>
              </div>
              <div className="metric good">
                <div className="metric-label">{invYrs}년 후 (중립)</div>
                <div className="metric-value text-[#00C48C]">{fmt(invResults.fM)}</div>
                <div className="metric-sub">수익 {fmt(invResults.fM - invResults.totalIn)}</div>
              </div>
              <div className="metric text-center border border-[#F0B429]/40 bg-[#F0B429]/10 rounded-xl">
                <div className="metric-label">최종 {invYrs}년 후 (공격)</div>
                <div className="metric-value text-[#F0B429]">{fmt(invResults.fH)}</div>
                <div className="metric-sub text-xs">수익 {fmt(invResults.fH - invResults.totalIn)}</div>
              </div>
              <div className="metric">
                <div className="metric-label">총 납입원금</div>
                <div className="metric-value font-mono">{fmt(invResults.totalIn)}</div>
                <div className="metric-sub">납입 원금합</div>
              </div>
            </div>

            {/* 미래 성장표 요약 */}
            <div className="col2">
              <div className="card">
                <div className="card-title">자산 성장 테이블 (5년 단위)</div>
                <table>
                  <thead>
                    <tr>
                      <th>기간</th>
                      <th style={{ color: '#00D4FF' }}>보수 {invRL}%</th>
                      <th style={{ color: '#00C48C' }}>중립 {invRM}%</th>
                      <th style={{ color: '#F0B429' }}>공격 {invRH}%</th>
                    </tr>
                  </thead>
                  <tbody>
                    {invResults.intervals.map((iv) => (
                      <tr key={iv.y}>
                        <td>{iv.y}년</td>
                        <td className="td-mono text-[#00D4FF] text-xs">{fmt(iv.l)}</td>
                        <td className="td-mono text-[#00C48C] text-xs">{fmt(iv.m)}</td>
                        <td className="td-mono text-[#F0B429] text-xs">{fmt(iv.h)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* 목표 도달 분석 */}
              <div className="card bg-[#0F1F3D]/80">
                <div className="card-title">목표 자산 {fmt(invGoal)} 달성 예상</div>
                <div className="flex flex-col gap-2.5 text-xs py-2">
                  <div className="data-row">
                    <span>보수</span>
                    <span className={`font-semibold ${invResults.gLSuccess ? 'text-[#00D4FF]' : 'text-[#FF5C5C]'}`}>
                      {invResults.gLText}
                    </span>
                  </div>
                  <div className="data-row">
                    <span>중립</span>
                    <span className={`font-semibold ${invResults.gMSuccess ? 'text-[#00C48C]' : 'text-[#FF5C5C]'}`}>
                      {invResults.gMText}
                    </span>
                  </div>
                  <div className="data-row">
                    <span>공격</span>
                    <span className={`font-semibold ${invResults.gHSuccess ? 'text-[#F0B429]' : 'text-[#FF5C5C]'}`}>
                      {invResults.gHText}
                    </span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
