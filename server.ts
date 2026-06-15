import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI, Type } from "@google/genai";

// Robust helper to automatically retry Gemini API calls when they encounter transient errors (like 503 high demand or 429 rate limit)
// And automatically fall back to alternative models (e.g. gemini-flash-latest, gemini-3.1-flash-lite) if the primary model fails persistently.
async function generateContentWithFallback(
  ai: GoogleGenAI,
  params: {
    model?: string;
    contents: any;
    config?: any;
  },
  models: string[] = ["gemini-3.5-flash", "gemini-flash-latest", "gemini-3.1-flash-lite"]
): Promise<any> {
  let lastError: any = null;

  for (let mIdx = 0; mIdx < models.length; mIdx++) {
    const currentModel = models[mIdx];
    const modifiedParams = { ...params, model: currentModel };
    
    let retriesLeft = 2;
    let delay = 1500;
    
    while (retriesLeft >= 0) {
      try {
        console.log(`[Gemini] Attempting content generation with model: ${currentModel} (retries left: ${retriesLeft})`);
        const result = await ai.models.generateContent(modifiedParams);
        return result;
      } catch (error: any) {
        lastError = error;
        const errMsg = String(error.message || "");
        const errStatus = error.status;
        const isTransient = errMsg.includes("503") || 
                            errMsg.includes("high demand") || 
                            errMsg.includes("UNAVAILABLE") ||
                            errMsg.includes("Resource exhausted") ||
                            errMsg.includes("rate limit") ||
                            errStatus === 503 ||
                            errStatus === 429 ||
                            error.status === "UNAVAILABLE";
                            
        if (isTransient && retriesLeft > 0) {
          console.warn(`[Gemini] Transient error with model ${currentModel}: ${errMsg || errStatus}. Retrying in ${delay}ms... (attempts left: ${retriesLeft})`);
          await new Promise(resolve => setTimeout(resolve, delay));
          retriesLeft--;
          delay *= 2;
        } else {
          console.warn(`[Gemini] Model ${currentModel} failed or exhausted retries. Moving to next check.`);
          break;
        }
      }
    }
    
    if (mIdx < models.length - 1) {
      console.warn(`[Gemini] Falling back from ${currentModel} to next candidate model: ${models[mIdx + 1]}`);
    }
  }
  
  throw lastError || new Error("All candidate Gemini models failed to process the request.");
}

function cleanJsonString(jsonStr: string): string {
  // First, strip markdown code fences if present
  let cleaned = jsonStr.trim();
  if (cleaned.startsWith("```")) {
    cleaned = cleaned.replace(/^```(json)?\s*/i, "").replace(/\s*```$/, "");
  }
  
  // Remove trailing commas in objects or arrays
  cleaned = cleaned.replace(/,(\s*[\]}])/g, "$1");
  
  // Escape literal newlines, carriage returns, and tabs inside string literals
  let result = "";
  let inString = false;
  let escapeNext = false;
  
  for (let i = 0; i < cleaned.length; i++) {
    const char = cleaned[i];
    
    if (escapeNext) {
      result += char;
      escapeNext = false;
      continue;
    }
    
    if (char === '\\') {
      result += char;
      escapeNext = true;
      continue;
    }
    
    if (char === '"') {
      inString = !inString;
      result += char;
      continue;
    }
    
    if (inString) {
      if (char === '\n') {
        result += "\\n";
      } else if (char === '\r') {
        result += "\\r";
      } else if (char === '\t') {
        result += "\\t";
      } else {
        result += char;
      }
    } else {
      result += char;
    }
  }
  
  return result;
}

function parseSingleTransactionRobust(objText: string): any {
  try {
    return JSON.parse(objText);
  } catch (e) {
    const dateMatch = objText.match(/"date"\s*:\s*"([^"]*)"/);
    const descMatch = objText.match(/"desc"\s*:\s*"(.+?)"\s*(?:,\s*"\w+"\s*:|\s*})/);
    const debitMatch = objText.match(/"debit"\s*:\s*(\d+(?:\.\d+)?)/);
    const creditMatch = objText.match(/"credit"\s*:\s*(\d+(?:\.\d+)?)/);
    const sourceMatch = objText.match(/"source"\s*:\s*"([^"]*)"/);
    const cardMatch = objText.match(/"cardCompany"\s*:\s*"([^"]*)"/);

    if (dateMatch || descMatch) {
      const date = dateMatch ? dateMatch[1] : "";
      let desc = descMatch ? descMatch[1] : "";
      // Clean up any double backslashes or escaped quotes inside desc to make it clean plain text
      desc = desc.replace(/\\"/g, '"').replace(/\\/g, ''); 
      
      const debit = debitMatch ? parseFloat(debitMatch[1]) : 0;
      const credit = creditMatch ? parseFloat(creditMatch[1]) : 0;
      const source = sourceMatch ? sourceMatch[1] : "bank";
      const cardCompany = cardMatch ? cardMatch[1] : "";

      return {
        date,
        desc,
        debit,
        credit,
        source,
        cardCompany
      };
    }
    return null;
  }
}

function robustParseTransactions(rawText: string): any {
  // First, try a standard JSON parse with basic cleaning
  const cleaned = cleanJsonString(rawText);
  try {
    return JSON.parse(cleaned);
  } catch (err: any) {
    console.warn("[Gemini] Standard JSON parsing failed, attempting robust parsing recovery. Original error:", err.message);
  }

  // Robust recovery process
  let month = "";
  const monthMatch = rawText.match(/"month"\s*:\s*"([^"]+)"/);
  if (monthMatch) {
    month = monthMatch[1];
  } else {
    const d = new Date();
    month = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  }

  const transactions: any[] = [];
  
  // Find where the transactions array starts
  const arrayStartIdx = rawText.indexOf('"transactions"');
  if (arrayStartIdx !== -1) {
    const searchPart = rawText.substring(arrayStartIdx);
    
    // We will scan for curly brace objects {...} inside the search part
    let index = 0;
    while (index < searchPart.length) {
      const startBrace = searchPart.indexOf("{", index);
      if (startBrace === -1) break;
      
      // Try to find the matching closing brace for this object
      let braceCount = 0;
      let inStr = false;
      let escape = false;
      let matchingEndBrace = -1;
      
      for (let i = startBrace; i < searchPart.length; i++) {
        const c = searchPart[i];
        
        if (escape) {
          escape = false;
          continue;
        }
        if (c === "\\") {
          escape = true;
          continue;
        }
        if (c === '"') {
          inStr = !inStr;
          continue;
        }
        
        if (!inStr) {
          if (c === "{") {
            braceCount++;
          } else if (c === "}") {
            braceCount--;
            if (braceCount === 0) {
              matchingEndBrace = i;
              break;
            }
          }
        }
      }
      
      if (matchingEndBrace !== -1) {
        const objText = searchPart.substring(startBrace, matchingEndBrace + 1);
        const parsedObj = parseSingleTransactionRobust(objText);
        if (parsedObj) {
          transactions.push(parsedObj);
        }
        index = matchingEndBrace + 1;
      } else {
        // No matching end brace found, which means this and all subsequent text is incomplete/truncated
        // Try to parse the partial transaction object with our robust regex-based parser
        const remainingText = searchPart.substring(startBrace);
        const parsedObj = parseSingleTransactionRobust(remainingText);
        if (parsedObj && (parsedObj.date || parsedObj.desc)) {
          transactions.push(parsedObj);
        }
        break;
      }
    }
  }

  return {
    month,
    transactions
  };
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: "15mb" }));

  // API Route for AI analysis
  app.post("/api/analyze", async (req, res) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        return res.status(500).json({
          error: "GEMINI_API_KEY environment variable is not configured. Please set it in Settings > Secrets."
        });
      }

      const {
        month,
        income,
        fixedExpenses,
        variableExpenses,
        byCategory,
        byCard,
        simulators
      } = req.body;

      // Initialize GoogleGenAI SDK
      const ai = new GoogleGenAI({
        apiKey: apiKey,
        httpOptions: {
          headers: {
            'User-Agent': 'aistudio-build',
          }
        }
      });

      // Construct detailed analytical prompt as instructed
      const prompt = `
당신은 초개인화된 자산 관리 컨설턴트이자 대한민국 가계 재무 흐름 전문가입니다.
제공된 가계 데이터 및 시뮬레이션 데이터를 바탕으로, 재무 정밀 진단을 제공해 주세요.

## 1. 분석 대상 데이터 (${month || '현재'} 월 기준)
- 세후 월 수입: ${income ? income.toLocaleString() : '0'} 원
- 고정 지출 내역 합계: ${fixedExpenses?.total ? fixedExpenses.total.toLocaleString() : '0'} 원
  * 대출 원리금 (자산 형성형 고정비): ${fixedExpenses?.loan ? fixedExpenses.loan.toLocaleString() : '0'} 원
  * 연금저축/IRP (자산 형성형 고정비): ${fixedExpenses?.pension ? fixedExpenses.pension.toLocaleString() : '0'} 원
  * 보험료 (비용성 고정비): ${fixedExpenses?.insurance ? fixedExpenses.insurance.toLocaleString() : '0'} 원
  * 공과금/통신비 (비용성 고정비): ${fixedExpenses?.utilities ? fixedExpenses.utilities.toLocaleString() : '0'} 원
- 변동 지출 (카드 소비 등) 합계: ${variableExpenses ? variableExpenses.toLocaleString() : '0'} 원

## 2. 세부 카테고리별 소비 현황
${byCategory ? Object.entries(byCategory).map(([cat, val]) => `- ${cat}: ${(val as number).toLocaleString()} 원`).join('\n') : "데이터 없음"}

## 3. 카드사별 월 결제 금액
${byCard ? Object.entries(byCard).map(([co, val]) => `- ${co}: ${(val as number).toLocaleString()} 원`).join('\n') : "데이터 없음"}

## 4. 관심 시뮬레이터 설정 조건
- 차량 리스 조건: 월 리스료 ${simulators?.lease?.monthly?.toLocaleString() || "800,000"}원 (기름값 회사카드 지원 ${simulators?.lease?.fuel?.toLocaleString() || "150,000"}원 반영), 계약기간 ${simulators?.lease?.term || "36"}개월, 차량 가격 ${simulators?.lease?.price?.toLocaleString() || "45,000,000"}원
- 비상금 상황: 현재 비상금 ${simulators?.emergency?.current?.toLocaleString() || "5,000,000"}원, 목표 ${simulators?.emergency?.target?.toLocaleString() || "0"}원 (월 적립액 ${simulators?.emergency?.saveAmt?.toLocaleString() || "500,000"}원)
- 연금 자산: 현재 적립 ${simulators?.pension?.current?.toLocaleString() || "20,000,000"}원, 은퇴 후 월 희망/예측 수령액 ${simulators?.pension?.wishAmt?.toLocaleString() || "0"}원

──────────────────────────────────────────

[AI 분석 시스템 지침 및 보고서 서식 가이드]
이 지침들을 100% 반영하여 전문가 시선에서 정밀하고 격조 높은 한국어 리포트를 작성해 주세요. (가독성 높은 Markdown 포맷 이용)

1. **[수입 대비 지출 비중 분석 및 ‘진짜 자유 가용 자금’ 산출]**
   - 수입(100%) 대비 고정비와 변동비의 정확한 비중(%)을 도출해 주세요.
   - 자금을 증식·투자·상환하는 '자산 형성형 고정비(대출 원리금, 연금 저축 등)'와 사라지는 지출인 '비용성 고정비(보험료, 통신비, 공과금 등)'를 깔끔하게 분류하여 설명해 주세요.
   - 모든 고정비 성격을 공제한 조건에서 순수하게 쓸 수 있는 '진짜 자유 가용 자금'(자유 저축 체력 및 일상 여력)이 세부적으로 얼마인지 계산하고 이에 대해 격려와 조력을 제공해 주세요.

2. **[집중 다이어트가 필요한 카드사 및 카테고리 추적]**
   - 카테고리별 소비 중 지출이 지나치게 높거나 절감 잠재력이 비상한 곳을 정확하게 분석해 주세요.
   - 이번 달 집중 지출 다이어트의 타깃이 되어야 할 특정 카드사(또는 최대 카드사)와 문제 영역을 위트 있고 심도 있게 지적해 주세요.
   - 소비 다이어트를 위한 직관적이고 현실적인 가이드와 카테고리별 실질적인 목표 절감 비용 수준을 지정해 주세요.

3. **[차량 리스료 감당을 위한 재무 로드맵 단계별 요약]**
   - 현재 시뮬레이션 중인 차량 리스 조건(월 리스료, 기름값 지원 혜택 등)을 가계의 실질적 저축 및 가용자금 체력과 비교하여 적정 여부를 명료히 판치고, 무리한 소비가 되지 않도록 제언해 주세요.
   - 이를 원활히 운영하면서 가계를 성장시키기 위한 실질 재무 로드맵을 3단계(단기/중기/장기) 요약 형태로 명확하게 도출해 주시기 바랍니다.

격식 있고 세련되며 격조 있는 전문가 톤앤매너로, 데이터의 수치들을 정교하게 계산에 접목하여 실무 컨설턴트가 쓴 보고서처럼 마크다운으로 자세하게 작성해 주시기 바랍니다.
`;

      const response = await generateContentWithFallback(ai, {
        contents: prompt,
        config: {
          temperature: 0.7,
        }
      });

      const analysis = response.text || "진단 결과를 가져오지 못했습니다.";
      return res.json({ analysis });

    } catch (error: any) {
      console.error("Gemini API Error:", error);
      let errMsg = error?.message || String(error);
      if (errMsg.includes("Quota") || errMsg.includes("limit") || errMsg.includes("exhausted") || errMsg.includes("429") || errMsg.includes("UNAVAILABLE")) {
        errMsg = "현재 AI 서비스의 무료 일일 한도(Quota)가 초과되었거나 일시적으로 신호가 지연되었습니다. 잠시 후 새로고침하여 다시 시도해 주시거나, 화면 우측 상단의 [Settings] -> [Secrets] 메뉴에 본인의 GEMINI_API_KEY를 등록하시면 한도 제약 없이 무제한으로 사용하실 수 있습니다.";
      }
      return res.status(500).json({ error: errMsg || "정밀 진단 중 에러가 발생했습니다." });
    }
  });

  // API Route for PDF extraction using Gemini
  app.post("/api/parse-pdf", async (req, res) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        return res.status(500).json({
          error: "GEMINI_API_KEY environment variable is not configured. Please set it in Settings > Secrets."
        });
      }

      const { pdfBase64 } = req.body;
      if (!pdfBase64) {
        return res.status(400).json({ error: "PDF 파일 데이터가 누락되었습니다." });
      }

      // Initialize GoogleGenAI SDK
      const ai = new GoogleGenAI({
        apiKey: apiKey,
        httpOptions: {
          headers: {
            'User-Agent': 'aistudio-build',
          }
        }
      });

      const response = await generateContentWithFallback(ai, {
        contents: [
          {
            inlineData: {
              mimeType: "application/pdf",
              data: pdfBase64
            }
          },
          {
            text: `당신은 은행 통장/거래 거래내역서 또는 신용/체크카드 승인 명세서(PDF 파일)에서 거래 내역을 정밀하게 추출하는 전문 AI 어시스턴트입니다.
제공된 PDF 문서를 끝까지 철저히 읽고, 날짜순으로 나타난 모든 거래내역을 단 하나도 누락하지 말고 완벽하게 추출하여 지정된 JSON 구조로 반환해 주세요.

[유의사항]
1. 여러 쪽에 걸친 긴 데이터도 절대 요약하거나 중략('...')하지 말고 모든 항목을 100% 온전하게 추출하세요.
2. 각 행의 거래일자(date)는 가능하면 "YYYY-MM-DD" 혹은 "YYYY-MM-DD HH:MM:SS" 형식으로 통일하세요. 만약 연도가 누락되어 "06/10" 등으로 표시된 경우에는 문서 상단이나 다른 단서에서 연도를 찾아내거나, 찾기 어려울 경우 올해나 최근 연도(예: 2026)를 유추하여 보완해 입력하세요.
3. desc는 적요, 가맹점명 혹은 거래 대상자명입니다. 특히 메트라이프, METLIFE, 예금보험, 또는 생명/손해보험 기관 등에서 출금 또는 입금될 때, 수납/기관명(예: 'METLIFE')과 수납대상/의뢰인 인명(예: '이우식')이 서로 가로로 나뉘어 다른 가로 열에 분할 기재되어 있더라도 어느 한쪽만 임의로 취사선택하여 생략하지 마십시오. 두 텍스트 중 중요한 주체(예: 'METLIFE')와 수납인명(예: '이우식')을 반드시 결합하여 "METLIFE(이우식)" 혹은 "메트라이프(이우식)"와 같이 양쪽 정보를 온전히 담은 문구로 desc를 채우세요. 예시의 4월에 메트라이프가 잘 들어온 양식을 따라서 5월의 메트라이프도 올바르게 출금명과 예금주명이 보존되어야 합니다. 또한 적요에 의뢰인명(이우식)만 남고 수납처가 누락되는 일이 절대 없도록 꼼꼼하게 결합해 주십시오.
4. debit은 통장에서 출금된 금액(출금액/승인금액)으로 원 단위 정수입니다. 없을 경우 0으로 하세요.
5. credit은 통장에 입금된 금액(입금액/환급금/이자 등)으로 원 단위 정수입니다. 없을 경우 0으로 하세요.
6. source는 해당 거래가 통장 입출금 내역(은행 통장 거래내역서 상의 모든 거래, 특히 카드 청구대금 출금/결제 포함)이면 "bank", 신용카드/체크카드 명세서 상의 개별 가맹점 사용 내역이면 "card"로 입력하세요. 통장 거래내역에 나타나는 카드대금 출금 건(예: '현대카드결제', '우리카드대금' 등)은 절대로 "card"가 아닌 "bank"여야 합니다.
7. cardCompany는 신용카드 사용 내역(source가 "card"인 경우)일 때 카드 브랜드명(예: '우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드' 등)을 입력하세요. 통장(은행) 내역 중 카드대금 출금 건이거나 일반 통장 거래(source가 "bank"인 경우)에는 비어있는 문자열("")을 채우십시오.
8. month는 문서에서 주가 되는 거래 연월을 "YYYY-MM" 형식으로 대표 연월 하나만 추출해 지정하세요 (예: "2026-06").
9. 정산용 합계 행이나 소계 항목, 메모 항목은 무시하고 "개별 입출금 및 카드 소비 상세 거래 건수"에 집중해서 빠짐없이 채워야 합니다.`
          }
        ],
        config: {
          temperature: 0.1,
          maxOutputTokens: 8192,
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              month: {
                type: Type.STRING,
                description: "The primary representative year and month of the transactions in 'YYYY-MM' format."
              },
              transactions: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    date: { type: Type.STRING, description: "Transaction date in 'YYYY-MM-DD' format." },
                    desc: { type: Type.STRING, description: "Transaction description or merchant/recipient name." },
                    debit: { type: Type.NUMBER, description: "Withdrawal, payment or spend amount (outflow). 0 if none." },
                    credit: { type: Type.NUMBER, description: "Deposit or income amount (inflow). 0 if none." },
                    source: { type: Type.STRING, description: "Type of transaction. Either 'bank' or 'card'." },
                    cardCompany: { type: Type.STRING, description: "Card brand name if source is 'card' (e.g. '우리카드', '하나카드', '신한카드', '삼성카드', '현대카드', '롯데카드', '국민카드'), otherwise an empty string." }
                  },
                  required: ["date", "desc", "debit", "credit", "source"]
                }
              }
            },
            required: ["month", "transactions"]
          }
        }
      });

      const resultText = response.text;
      if (!resultText) {
        throw new Error("AI가 빈 응답을 반환했습니다.");
      }

      console.log("[Gemini] Original resultText length:", resultText.length);
      const parsedResult = robustParseTransactions(resultText);
      return res.json(parsedResult);

    } catch (error: any) {
      console.error("PDF Parsing Error:", error);
      let errMsg = error?.message || String(error);
      if (errMsg.includes("Quota") || errMsg.includes("limit") || errMsg.includes("exhausted") || errMsg.includes("429") || errMsg.includes("UNAVAILABLE")) {
        errMsg = "현재 AI 서비스의 무료 일일 한도(Quota)가 초과되었거나 일시적으로 신호가 지연되었습니다. 잠시 후 새로고침하여 다시 시도해 주시거나, 화면 우측 상단의 [Settings] -> [Secrets] 메뉴에 본인의 GEMINI_API_KEY를 등록하시면 한도 제약 없이 무제한으로 사용하실 수 있습니다.";
      }
      return res.status(500).json({ error: errMsg || "PDF 파일을 분석하는 중 오류가 발생했습니다." });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on port ${PORT}`);
  });
}

startServer();
