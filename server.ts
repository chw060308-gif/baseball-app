import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import { GoogleGenAI } from '@google/genai';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const isProd = process.env.NODE_ENV === 'production';

app.use(express.json({ limit: '10mb' }));

// Enable CORS for external static frontend hosts (e.g., GitHub Pages)
app.use('/api', (req, res, next) => {
  const allowedOrigin = process.env.CORS_ORIGIN || '*';
  res.header('Access-Control-Allow-Origin', allowedOrigin);
  res.header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.header('Access-Control-Allow-Headers', 'Content-Type, Authorization');
  if (req.method === 'OPTIONS') {
    return res.sendStatus(204);
  }
  next();
});

// Serve downloadable PowerPoint presentation with proper MIME type
app.get('/ai-baseball-presentation.pptx', (_req, res) => {
  const pptxPath = path.resolve(__dirname, 'public', 'ai-baseball-presentation.pptx');
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  );
  res.setHeader(
    'Content-Disposition',
    "attachment; filename=\"ai-baseball-presentation.pptx\"; filename*=UTF-8''AI_%EC%95%BC%EA%B5%AC_%EB%8F%99%EC%9E%91%EB%B6%84%EC%84%9D_%EC%95%B1_%EC%86%8C%EA%B0%9C.pptx"
  );
  res.sendFile(pptxPath);
});

// Initialize GoogleGenAI client if API key is present
const getGenAIClient = () => {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) return null;
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
};

// API: AI Baseball Motion & Biomechanics Coach
app.post('/api/ai/coach', async (req, res) => {
  try {
    const {
      exercise,
      baseballCategory,
      reps,
      targetReps,
      avgScore,
      kneeAngleAccuracy,
      spineSymmetry,
      userProfile,
      historySummary,
    } = req.body;

    const categoryLabelMap: Record<string, string> = {
      batting: '타격 (스윙 궤적 · 배트 속도 · 하체 회전)',
      pitching: '투구 (릴리스 포인트 · 팔 각도 · 체중 이동)',
      common: '공통 점검 (관절 가동 범위 · 좌우 균형 · 부상 위험)',
      fielding: '수비 (송구 동작 · 스타트 반응 자세)',
      baserunning: '주루 (도루 스타트 자세 · 슬라이딩 자세)',
    };

    const categoryDesc = categoryLabelMap[baseballCategory] || exercise || '타격/투구 동작 분석';

    const ai = getGenAIClient();
    if (!ai) {
      const feedback = generateLocalBaseballCoachingAdvice(
        baseballCategory || 'batting',
        categoryDesc,
        avgScore,
        kneeAngleAccuracy,
        spineSymmetry,
        userProfile
      );
      return res.json({ success: true, feedback, isFallback: true });
    }

    const prompt = `
당신은 프로야구 1군 트레이닝 코치 겸 스포츠 생체역학 데이터 분석가입니다.
스마트폰 카메라 영상 분석으로 추출된 선수의 실제 동작 데이터를 바탕으로, 문제점, 장점, 고칠점을 동시에 명확하고 직관적으로 알려주세요.

[선수 프로필]
- 이름: ${userProfile?.name || '선수'}
- 선수 구분: ${userProfile?.playerTier === 'pro' ? '프로 선수/팀' : userProfile?.playerTier === 'youth' ? '유소년 선수' : '아마추어 선수'}
- 주 포지션: ${userProfile?.position || '야수'} (${userProfile?.throwsBats || '우투우타'})
- 신체 정보: 키 ${userProfile?.height || 178}cm, 체중 ${userProfile?.weight || 76}kg

[분석 세션 데이터]
- 분석 항목: ${categoryDesc}
- 측정 동작/세트: ${reps || 5}회 스윙/투구 분석 (목표 ${targetReps || 10}회)
- 종합 동작 점수: ${avgScore || 85}점 / 100점
- 관절 가동범위(ROM) 점수: ${kneeAngleAccuracy || 88}점
- 좌우 신체 균형 및 대칭도: ${spineSymmetry || 86}%
- 상세 생체역학 지표: ${historySummary || '관절 각도, 각속도, COM 체중 이동 데이터 측정'}

아래 4가지 항목 순서대로 한국어 리포트를 작성해주세요 (각 항목은 간결하고 명확한 근거 수치와 실천 팁 포함):
1. 장점 (현재 동작에서 잘 유지되고 있는 생체역학적 강점)
2. 문제점 및 부상 위험 신호 (좌우 비대칭, 팔·어깨 각도, 체중 이동 손실 등 개선이 필요한 요소)
3. 고칠점 (다음 훈련에서 바로 적용할 수 있는 구체적 자세 교정 포인트)
4. 포지션 맞춤 추천 드릴 (감에 의존하지 않고 수치로 교정하기 위한 2가지 훈련)
`;

    const response = await ai.models.generateContent({
      model: 'gemini-4-hydrogen',
      contents: prompt,
      config: {
        systemInstruction:
          '당신은 야구 생체역학 데이터 기반 코치입니다. 모호한 감각적 표현 대신 각도, 속도, 체중 이동, 좌우 대칭 수치를 근거로 장점, 문제점, 고칠점을 명확하게 제시하세요.',
      },
    });

    const coachingText = response.text || '동작 분석이 완료되었습니다! 데이터를 바탕으로 다음 훈련을 진행해보세요.';
    return res.json({ success: true, feedback: coachingText });
  } catch (error: any) {
    console.error('Gemini Baseball Coaching Error:', error);
    const fallbackAdvice = generateLocalBaseballCoachingAdvice(
      req.body?.baseballCategory || 'batting',
      req.body?.exercise || '타격 분석',
      req.body?.avgScore,
      req.body?.kneeAngleAccuracy,
      req.body?.spineSymmetry,
      req.body?.userProfile
    );
    return res.json({
      success: true,
      feedback: fallbackAdvice,
      errorNotice: error.message || 'AI 서버 통신 지연으로 기본 야구 코칭 분석이 적용되었습니다.',
    });
  }
});

// Helper for local baseball coaching fallback
function generateLocalBaseballCoachingAdvice(
  category = 'batting',
  categoryDesc = '타격 동작',
  avgScore = 88,
  romScore = 88,
  symmetry = 86,
  profile: any = {}
) {
  const playerName = profile?.name || '선수';
  const position = profile?.position || '야수';

  const specificAdvice: Record<string, { strength: string; issue: string; fix: string; drill: string }> = {
    batting: {
      strength: '하체 지면 지지력이 안정적이며 임팩트 구간으로 진입하는 골반 이동 템포가 양호합니다.',
      issue: '상·하체 분리(Hip-Shoulder Separation) 구간에서 앞발 착지 시 상체가 다소 빨리 열리는 경향이 있습니다.',
      fix: '스트라이드 착지 순간 뒷무릎이 안쪽으로 회전하며 골반이 먼저 돌고, 배트 헤드는 마지막에 따라 나오도록 타이밍을 유지하세요.',
      drill: '1) 메디신볼 하체 회전 스로우 (3세트 x 10회)\n2) 탑핸드/바텀핸드 원핸드 티배팅 (각 15구)',
    },
    pitching: {
      strength: '스트라이드 구간에서의 중심 이동(COM) 전진 속도와 투구 폼 일관성이 우수합니다.',
      issue: '릴리스 포인트 직전 팔꿈치 외전 각도가 흔들리면 어깨 전방과 팔꿈치 내측에 불필요한 부하가 누적될 수 있습니다.',
      fix: '앞발 착지 시 글러브 쪽 어깨를 닫아두고, 귀 높이 이상으로 팔꿈치가 자연스럽게 올라온 뒤 릴리스 포인트에서 손목을 채주세요.',
      drill: '1) 타월 릴리스 포인트 쉐도우 피칭 (15회 x 3세트)\n2) 튜빙 밴드 외회전 어깨 안정화 훈련',
    },
    common: {
      strength: '전반적인 상·하체 관절 가동범위(ROM)가 야구 동작 수행에 적합한 수준을 유지하고 있습니다.',
      issue: `좌우 대칭도(${symmetry}%)에 미세한 편차가 있어 시즌 누적 시 비대칭 피로 및 부상 위험을 사전에 관리해야 합니다.`,
      fix: '비주동측 흉추 회전 스트레칭과 편측 하체(불가리안 스플릿 스쿼트) 보강으로 좌우 밸런스를 90% 이상으로 끌어올리세요.',
      drill: '1) 90/90 고관절 가동성 전환 운동\n2) 폼롤러 흉추 회전 스트레칭 (좌우 각 10회)',
    },
    fielding: {
      strength: '포구 준비 자세의 낮은 무게중심(COM) 유지와 스텝 전환 반응이 안정적입니다.',
      issue: '포구 직후 송구 동작으로 이어질 때 상체 중심이 순간적으로 들리면서 송구 릴리스 일관성이 저하될 수 있습니다.',
      fix: '글러브에서 공을 빼는 순간 골반 높이를 낮게 유지한 채 목표 방향으로 앞발 스텝을 일직선으로 밟아 송구하세요.',
      drill: '1) 좌우 셔플 스텝 후 퀵 송구 풋워크 (10회 x 3세트)\n2) 낮은 자세 숏바운드 핸들링 드릴',
    },
    baserunning: {
      strength: '도루 스타트 준비 시 무릎 굴곡각과 전방 체중 실림이 폭발적인 첫 발 반응에 유리합니다.',
      issue: '가속 구간에서 상체가 너무 일찍 서거나 슬라이딩 진입 시 중심이 흔들리면 주루 효율이 떨어집니다.',
      fix: '첫 3걸음은 시선과 상체 전경각(약 45°)을 유지한 채 지면을 강하게 뒤로 밀어내며 가속하세요.',
      drill: '1) 크로스오버 스타트 반응 스프린트 (15m x 6회)\n2) 매트 기반 L자 안전 슬라이딩 자세 반복',
    },
  };

  const info = specificAdvice[category] || specificAdvice.batting;

  return `### ⚾ [${categoryDesc}] AI 야구 생체역학 코칭 (${playerName} · ${position})

**종합 평가: ${avgScore}점 (가동범위 ${romScore}점 · 좌우 균형 ${symmetry}%)**

#### 1. 장점 (Strengths)
- ${info.strength}

#### 2. 문제점 및 부상 위험 신호 (Issues & Risks)
- ${info.issue}

#### 3. 고칠점 (Actionable Fixes)
- ${info.fix}

#### 4. 추천 맞춤 훈련 드릴
${info.drill}`;
}

// Health check endpoint
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

async function startServer() {
  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.resolve(__dirname, 'dist')));
    app.get('*', (req, res) => {
      res.sendFile(path.resolve(__dirname, 'dist', 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running at http://localhost:${PORT}`);
  });
}

startServer();
