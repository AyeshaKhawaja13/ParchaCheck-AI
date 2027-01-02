import dotenv from 'dotenv';
import express from 'express';
import multer from 'multer';
import mammoth from 'mammoth';
import { GoogleGenAI, Type } from '@google/genai';

dotenv.config({ override: true });

const app = express();
const PORT = process.env.PORT || 3001;

app.disable('x-powered-by');
app.use(express.json({ limit: '512kb' }));

// Security headers middleware
app.use((_req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'DENY');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  res.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=()');
  next();
});

// Simple in-memory rate limiter (30 requests per minute per IP)
const rateLimitMap = new Map();
app.use('/api', (req, res, next) => {
  const ip = req.ip || req.socket?.remoteAddress || 'unknown';
  const now = Date.now();
  const entry = rateLimitMap.get(ip);
  if (!entry || now > entry.resetAt) {
    rateLimitMap.set(ip, { count: 1, resetAt: now + 60_000 });
    return next();
  }
  if (entry.count >= 30) {
    return res.status(429).json({ error: 'Too many requests. Please wait a minute and try again.' });
  }
  entry.count += 1;
  return next();
});

function hasValidMagicBytes(buffer, mimetype, originalname = '') {
  if (!buffer || buffer.length < 4) return false;
  const isDocx =
    mimetype === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
    originalname.toLowerCase().endsWith('.docx');
  if (mimetype === 'image/jpeg') {
    return buffer[0] === 0xff && buffer[1] === 0xd8 && buffer[2] === 0xff;
  }
  if (mimetype === 'image/png') {
    return buffer[0] === 0x89 && buffer[1] === 0x50 && buffer[2] === 0x4e && buffer[3] === 0x47;
  }
  if (mimetype === 'application/pdf') {
    return buffer.subarray(0, 4).toString('ascii') === '%PDF';
  }
  if (isDocx) {
    return buffer[0] === 0x50 && buffer[1] === 0x4b && buffer[2] === 0x03 && buffer[3] === 0x04;
  }
  return false;
}

const MAX_FILE_SIZE_BYTES = 10 * 1024 * 1024;
const ALLOWED_MIME_TYPES = new Set([
  'image/jpeg',
  'image/png',
  'application/pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
]);

const MAX_IMAGES = 10;

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_FILE_SIZE_BYTES, files: MAX_IMAGES + 1, fields: 10 },
  fileFilter: (_req, file, cb) => {
    const isDocxExt = file.originalname?.toLowerCase().endsWith('.docx');
    if (ALLOWED_MIME_TYPES.has(file.mimetype) || isDocxExt) {
      cb(null, true);
    } else {
      cb(new Error('Unsupported file type. Only JPG, PNG, PDF, and DOCX are allowed.'));
    }
  },
});

const ANALYSIS_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    hasAnswerKey: { type: Type.BOOLEAN },
    questions: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          questionNumber: { type: Type.STRING },
          extractedQuestion: { type: Type.STRING },
          studentAnswer: { type: Type.STRING },
          status: {
            type: Type.STRING,
            enum: [
              'Correct',
              'Partially Correct',
              'Incorrect',
              'Needs Teacher Review',
            ],
          },
          needsTeacherReview: { type: Type.BOOLEAN },
          concept: { type: Type.STRING },
          marksAwarded: { type: Type.NUMBER, nullable: true },
          maxMarks: { type: Type.NUMBER, nullable: true },
          explanation: { type: Type.STRING },
          correctAnswer: { type: Type.STRING },
          explanationRoman: { type: Type.STRING },
          page: { type: Type.INTEGER },
          answerX: { type: Type.INTEGER },
          answerY: { type: Type.INTEGER },
        },
        required: [
          'questionNumber',
          'extractedQuestion',
          'studentAnswer',
          'status',
          'needsTeacherReview',
          'concept',
          'marksAwarded',
          'maxMarks',
          'explanation',
          'explanationRoman',
          'correctAnswer',
          'page',
          'answerX',
          'answerY',
        ],
      },
    },
    teacherCommentsRoman: { type: Type.ARRAY, items: { type: Type.STRING } },
    strugglingConcepts: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
    },
    sectionBreakdown: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          section: { type: Type.STRING },
          marksAwarded: { type: Type.NUMBER, nullable: true },
          maxMarks: { type: Type.NUMBER, nullable: true },
        },
        required: ['section', 'marksAwarded', 'maxMarks'],
      },
    },
    wrongMcqs: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          questionNumber: { type: Type.STRING },
          studentAnswer: { type: Type.STRING },
          correctAnswer: { type: Type.STRING },
          topic: { type: Type.STRING },
        },
        required: ['questionNumber', 'studentAnswer', 'correctAnswer', 'topic'],
      },
    },
    teacherComments: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
    },
    performanceReport: {
      type: Type.OBJECT,
      properties: {
        totalMarksAwarded: { type: Type.NUMBER, nullable: true },
        totalMarksPossible: { type: Type.NUMBER, nullable: true },
        percentage: { type: Type.NUMBER, nullable: true },
        summary: { type: Type.STRING },
        strengths: {
          type: Type.ARRAY,
          items: { type: Type.STRING },
        },
        areasForImprovement: {
          type: Type.ARRAY,
          items: { type: Type.STRING },
        },
      },
      required: [
        'totalMarksAwarded',
        'totalMarksPossible',
        'percentage',
        'summary',
        'strengths',
        'areasForImprovement',
      ],
    },
  },
  required: [
    'hasAnswerKey',
    'questions',
    'strugglingConcepts',
    'performanceReport',
  ],
};

function buildAnalysisPrompt({ studentName, studentClass, subject, totalMarks, answerKey }) {
  const hasKey = Boolean(answerKey && answerKey.trim().length > 0);

  return `You are an expert school/college teacher grading a handwritten exam paper for Parcha Check AI.
Perform thorough, step-by-step marking just like an experienced human examiner and return ONLY valid JSON matching the required structure.

Paper Metadata:
- Student Name: ${studentName}
- Class: ${studentClass}
- Subject: ${subject}
- Stated Total Marks: ${totalMarks}
- Teacher Answer Key Provided: ${hasKey ? 'YES' : 'NO'}
${hasKey ? `\nTeacher Answer Key / Marking Scheme:\n"""\n${answerKey.trim()}\n"""\n` : ''}

Strict Marking Instructions:
0. First decide if the upload is an exam or answer paper. If it is not (photo of a person, object, scenery, etc.), set "isExamPaper": false and "questions": []. Otherwise "isExamPaper": true. For every question also give "correctAnswer" (the answer key). Where marks are lost, "explanation" must say which step lost them and why.
1. Check every section on the paper (e.g., MCQs, Short Questions, Long Questions).
2. Step-by-Step Checking & Partial Credit:
   - For each question, inspect the student's steps. If the final answer is wrong or incomplete due to one specific mistake (e.g., sign error, wrong step, missing final step), mark it "Partially Correct" and state the EXACT wrong step and the EXACT correction in "explanation".
   - If handwriting is unclear or illegible, DO NOT guess—mark "Needs Teacher Review" and set needsTeacherReview = true.
3. Marks Rule:
   - ${
     hasKey
       ? `Evaluate strictly against the Teacher Answer Key. Award partial marks (including .5 halves like 1.5, 2.5, 4.5) where steps are partially right. Fill "sectionBreakdown" (e.g., MCQs, Short Questions, Long Questions) and "performanceReport.totalMarksAwarded".`
       : `NO Teacher Answer Key was provided. NEVER invent or guess marks. You MUST set marksAwarded = null and maxMarks = null for EVERY question and sectionBreakdown item, and set totalMarksAwarded = null, totalMarksPossible = null, and percentage = null in performanceReport.`
   }
4. If the paper has MCQs, list any wrong MCQs in "wrongMcqs" (questionNumber, studentAnswer, correctAnswer, topic). Otherwise return [].
5. In "teacherComments", write 3 to 6 numbered, actionable weak points to revise with exact corrected formulas/steps, plus 1 encouraging remark on what was done well.
6. List every question and every MCQ separately. "correctAnswer" must be a complete model answer: show clear numbered working for multi-step maths, science, and programming questions (including formulas, substitutions, units, and a final answer); give a concise model response for theory questions. For short and long questions, "explanation" must be 3-5 sentences explaining what was asked, what the student did, the exact correction, and why marks were earned or lost. Follow marking points in the supplied answer key; do not invent step marks or marking criteria that are not provided. For MCQs one sentence is enough. Give "explanationRoman" with the same feedback in Roman Urdu (Urdu written in English letters), and "teacherCommentsRoman" in Roman Urdu. Also give "page" (1-based image number) and "answerX","answerY": the centre of the answer on that image, scaled 0-1000 from the top-left.

Return JSON with exact keys:
{
  "isExamPaper": boolean,
  "hasAnswerKey": boolean,
  "questions": [
    {
      "questionNumber": "Q1",
      "extractedQuestion": "...",
      "studentAnswer": "...",
      "status": "Correct" | "Partially Correct" | "Incorrect" | "Needs Teacher Review",
      "needsTeacherReview": boolean,
      "concept": "...",
      "marksAwarded": number | null,
      "maxMarks": number | null,
      "correctAnswer": "...",
      "explanation": "...",
      "explanationRoman": "..."
    }
  ],
  "sectionBreakdown": [
    { "section": "Short Questions", "marksAwarded": number | null, "maxMarks": number | null }
  ],
  "wrongMcqs": [
    { "questionNumber": "Q3", "studentAnswer": "A", "correctAnswer": "C", "topic": "..." }
  ],
  "strugglingConcepts": ["..."],
  "teacherComments": ["1. ...", "2. ..."],
  "teacherCommentsRoman": ["1. ...", "2. ..."],
  "performanceReport": {
    "totalMarksAwarded": number | null,
    "totalMarksPossible": number | null,
    "percentage": number | null,
    "summary": "...",
    "strengths": ["..."],
    "areasForImprovement": ["..."]
  }
}`;
}

async function readTeacherPaper(f, config) {
  const ask = "Copy every question with its marks from this teacher's paper. Give the correct answer for each; if it is not printed, solve it.";
  if (/\.docx$/i.test(f.originalname)) return (await mammoth.extractRawText({ buffer: f.buffer })).value;
  const data = f.buffer.toString('base64');
  if (config.provider === 'gemini') {
    const ai = new GoogleGenAI({ apiKey: config.apiKey });
    const r = await ai.models.generateContent({ model: 'gemini-2.5-flash', contents: [{ role: 'user', parts: [{ text: ask }, { inlineData: { mimeType: f.mimetype, data } }] }] });
    return r.text || '';
  }
  if (f.mimetype === 'application/pdf') throw Object.assign(new Error('Please upload the teacher paper as a JPG, PNG or Word file.'), { status: 400 });
  const r = await callGroqVisionWithRetry({ apiKey: config.apiKey, payload: { model: 'qwen/qwen3.8-27b', max_tokens: 1200, messages: [{ role: 'user', content: [{ type: 'text', text: ask }, { type: 'image_url', image_url: { url: `data:${f.mimetype};base64,${data}` } }] }] } });
  const out = r?.choices?.[0]?.message?.content ?? (typeof r === 'string' ? r : '');
  if (!out) throw new Error('The teacher paper could not be read. Please upload a clearer file.');
  return out;
}

function getConfiguredProvider() {
  dotenv.config({ override: true });
  const groqKey = (process.env.GROQ_API_KEY || '').trim();
  const geminiKey = (process.env.GEMINI_API_KEY || '').trim();

  if (groqKey && groqKey !== 'your_groq_api_key_here') {
    return { provider: 'groq', apiKey: groqKey };
  }
  if (geminiKey && geminiKey !== 'your_gemini_api_key_here') {
    return { provider: 'gemini', apiKey: geminiKey };
  }
  return null;
}

async function callGroqVisionWithRetry({ apiKey, payload, maxRetries = 2 }) {
  for (let attempt = 0; attempt <= maxRetries; attempt += 1) {
    const res = await fetch('https://api.groq.com/openai/v1/chat/completions', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${apiKey}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(payload),
    });

    const data = await res.json();
    if (res.ok) {
      return data;
    }

    const msg = data?.error?.message || `Groq Vision error (${res.status})`;
    if (res.status === 429 && attempt < maxRetries) {
      const match = msg.match(/try again in\s+([\d.]+)s/i);
      const waitSec = match ? Math.min(Math.ceil(parseFloat(match[1])) + 1, 25) : 12;
      await new Promise((r) => setTimeout(r, waitSec * 1000));
      continue;
    }

    throw new Error(msg);
  }
  throw new Error('Groq Vision rate limit exceeded. Please wait a few seconds and try again.');
}

async function callGroqJson({ apiKey, model, messages, useJsonFormat = false, maxTokens = 900 }) {
  const body = {
    model,
    messages,
    temperature: 0.1,
    max_tokens: maxTokens,
  };
  if (useJsonFormat) {
    body.response_format = { type: 'json_object' };
  }

  const response = await fetch('https://api.groq.com/openai/v1/chat/completions', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${apiKey}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify(body),
  });

  const data = await response.json();
  if (!response.ok) {
    throw new Error(data?.error?.message || `Groq API error (${response.status})`);
  }

  if (data?.choices?.[0]?.finish_reason === 'length') {
    throw new Error('The result was too long to finish. Please check fewer pages at a time.');
  }

  let text = data?.choices?.[0]?.message?.content;
  if (!text) {
    throw new Error('Groq returned an empty response.');
  }

  // Strip <think>...</think> blocks or markdown code fences if present
  text = text.replace(/<think>[\s\S]*?<\/think>/gi, '').trim();
  const fenceMatch = text.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fenceMatch) {
    text = fenceMatch[1].trim();
  }
  const firstBrace = text.indexOf('{');
  const lastBrace = text.lastIndexOf('}');
  if (firstBrace !== -1 && lastBrace !== -1) {
    text = text.slice(firstBrace, lastBrace + 1);
  }

  return JSON.parse(text);
}

app.post('/api/analyze-paper', upload.fields([{ name: 'papers', maxCount: MAX_IMAGES }, { name: 'teacherPaper', maxCount: 1 }]), async (req, res) => {
  try {
    const config = getConfiguredProvider();
    if (!config) {
      return res.status(500).json({
        error:
          'No AI API key configured. Add GROQ_API_KEY (or GEMINI_API_KEY) to your .env file and save it.',
      });
    }

    const files = req.files?.papers || [];
    const teacherFile = req.files?.teacherPaper?.[0];
    if (files.length === 0) {
      return res.status(400).json({ error: 'No exam paper file was uploaded.' });
    }
    if (files.length > MAX_IMAGES) {
      return res.status(400).json({ error: `You can upload a maximum of ${MAX_IMAGES} images at a time.` });
    }

    for (const f of [...files, ...(teacherFile ? [teacherFile] : [])]) {
      if (!hasValidMagicBytes(f.buffer, f.mimetype, f.originalname)) {
        return res.status(400).json({
          error: `File "${f.originalname}" failed security verification. Please upload a valid JPG, PNG, PDF, or DOCX file.`,
        });
      }
    }

    const primaryFile = files[0];
    const studentName = String(req.body?.studentName || 'Student').slice(0, 100);
    const studentClass = String(req.body?.studentClass || '').slice(0, 50);
    const subject = String(req.body?.subject || '').slice(0, 80);
    const totalMarks = String(req.body?.totalMarks || '').slice(0, 20);
    let answerKey = String(req.body?.answerKey || '').slice(0, 8000);
    if (teacherFile) {
      const text = await readTeacherPaper(teacherFile, config);
      answerKey = `${answerKey}\nTeacher paper:\n${text}`.slice(0, 12000);
    }

    const prompt = buildAnalysisPrompt({
      studentName: studentName.trim() || 'Student',
      studentClass,
      subject,
      totalMarks,
      answerKey,
    });

    let parsed;
    const isDocx =
      primaryFile.mimetype ===
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
      primaryFile.originalname?.toLowerCase().endsWith('.docx');

    if (files.length > 1 && (isDocx || files.some((f) => f.mimetype === 'application/pdf' || f.originalname?.toLowerCase().endsWith('.docx')))) {
      return res.status(400).json({
        error: `Please upload either 1 PDF/Word document or up to ${MAX_IMAGES} images (JPG/PNG).`,
      });
    }

    if (isDocx) {
      const extracted = await mammoth.extractRawText({ buffer: primaryFile.buffer });
      const docText = (extracted?.value || '').trim();
      if (!docText) {
        return res.status(400).json({
          error: 'The uploaded Word document appears to be empty.',
        });
      }

      if (config.provider === 'groq') {
        parsed = await callGroqJson({
          apiKey: config.apiKey,
          model: 'openai/gpt-oss-120b',
          useJsonFormat: true,
          maxTokens: 5000,
          messages: [
            {
              role: 'user',
              content: `${prompt}\n\nWord Document Exam Content:\n"""\n${docText}\n"""`,
            },
          ],
        });
      } else {
        const ai = new GoogleGenAI({ apiKey: config.apiKey });
        const response = await ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: [
            {
              role: 'user',
              parts: [{ text: `${prompt}\n\nWord Document Exam Content:\n"""\n${docText}\n"""` }],
            },
          ],
          config: {
            responseMimeType: 'application/json',
            responseSchema: ANALYSIS_SCHEMA,
            temperature: 0.1,
          },
        });
        parsed = JSON.parse(response.text || '{}');
      }
    } else if (config.provider === 'groq') {
      if (files.some((f) => f.mimetype === 'application/pdf')) {
        return res.status(400).json({
          error:
            'Groq Vision supports JPG and PNG images. Please upload photos/screenshots of the paper (JPG or PNG).',
        });
      }

      // Step 1: Transcribe each uploaded page image (up to 10) concisely with Vision model + 429 retry
      const perPageMaxTokens = files.length > 1 ? 800 : 1500;
      const transcriptions = [];
      for (let i = 0; i < files.length; i += 1) {
        const f = files[i];
        const b64 = f.buffer.toString('base64');
        const visionData = await callGroqVisionWithRetry({
          apiKey: config.apiKey,
          maxRetries: 4,
          payload: {
            model: 'qwen/qwen3.8-27b',
            temperature: 0.1,
            max_tokens: perPageMaxTokens,
            messages: [
              {
                role: 'user',
                content: [
                  {
                    type: 'text',
                    text: `Transcribe every handwritten question and student answer from Page ${i + 1} concisely (no extra commentary). List as Q1, Q2, etc. If unclear, write [UNCLEAR HANDWRITING].`,
                  },
                  {
                    type: 'image_url',
                    image_url: {
                      url: `data:${f.mimetype};base64,${b64}`,
                    },
                  },
                ],
              },
            ],
          },
        });

        const pageText = visionData?.choices?.[0]?.message?.content?.trim();
        if (pageText) {
          transcriptions.push(`--- Page ${i + 1} (${f.originalname}) ---\n${pageText}`);
        }
      }

      const combinedTranscription = transcriptions.join('\n\n');
      if (!combinedTranscription) {
        throw new Error('Could not read text from the uploaded image(s).');
      }

      // Step 2: Evaluate combined transcription & produce strict JSON using openai/gpt-oss-120b
      parsed = await callGroqJson({
        apiKey: config.apiKey,
        model: 'openai/gpt-oss-120b',
        useJsonFormat: true,
        maxTokens: 5000,
        messages: [
          {
            role: 'user',
            content: `${prompt}\n\nTranscribed Handwritten Exam Paper (${files.length} page${files.length > 1 ? 's' : ''}):\n"""\n${combinedTranscription}\n"""`,
          },
        ],
      });
    } else {
      const ai = new GoogleGenAI({ apiKey: config.apiKey });
      const parts = [
        { text: prompt },
        ...files.map((f) => ({
          inlineData: {
            mimeType: f.mimetype,
            data: f.buffer.toString('base64'),
          },
        })),
      ];
      const response = await ai.models.generateContent({
        model: 'gemini-2.5-flash',
        contents: [{ role: 'user', parts }],
        config: {
          responseMimeType: 'application/json',
          responseSchema: ANALYSIS_SCHEMA,
          temperature: 0.1,
        },
      });

      if (!response.text) {
        return res.status(502).json({
          error: 'Gemini returned an empty response. Please try again.',
        });
      }
      parsed = JSON.parse(response.text);
    }

    if (parsed.isExamPaper === false) {
      return res.status(400).json({ error: 'This is not an exam paper. Please upload a clear photo or file of the student answer sheet.' });
    }

    // Enforce no-invented-marks safeguard server-side if no answer key was provided
    const hasKey = Boolean(answerKey && answerKey.trim().length > 0);
    if (!hasKey) {
      parsed.hasAnswerKey = false;
      parsed.questions = (parsed.questions || []).map((q) => ({
        ...q,
        marksAwarded: null,
        maxMarks: null,
      }));
      parsed.sectionBreakdown = (parsed.sectionBreakdown || []).map((s) => ({
        ...s,
        marksAwarded: null,
        maxMarks: null,
      }));
      if (parsed.performanceReport) {
        parsed.performanceReport.totalMarksAwarded = null;
        parsed.performanceReport.totalMarksPossible = null;
        parsed.performanceReport.percentage = null;
      }
    }

    return res.json({
      metadata: {
        studentName: studentName.trim() || 'Student',
        studentClass,
        subject,
        totalMarks,
        fileName:
          files.length > 1
            ? `${primaryFile.originalname} (+${files.length - 1} more)`
            : primaryFile.originalname,
        mimeType: primaryFile.mimetype,
        pageCount: files.length,
      },
      analysis: parsed,
    });
  } catch (err) {
    console.error('Paper analysis error:', err);
    const status = err.status || 500;
    return res.status(status).json({
      error: err.message || 'Failed to analyze paper.',
    });
  }
});

const LESSON_LANGUAGE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    title: { type: Type.STRING },
    simpleExplanation: { type: Type.STRING },
    steps: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
    },
    examples: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          problem: { type: Type.STRING },
          solution: { type: Type.STRING },
        },
        required: ['problem', 'solution'],
      },
    },
    practiceQuestions: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          question: { type: Type.STRING },
          options: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
          },
          correctIndex: { type: Type.INTEGER },
          explanation: { type: Type.STRING },
        },
        required: ['question', 'options', 'correctIndex', 'explanation'],
      },
    },
  },
  required: ['title', 'simpleExplanation', 'steps', 'examples', 'practiceQuestions'],
};

const LESSON_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    english: LESSON_LANGUAGE_SCHEMA,
    urdu: LESSON_LANGUAGE_SCHEMA,
  },
  required: ['english', 'urdu'],
};

app.post('/api/generate-lesson', async (req, res) => {
  try {
    const config = getConfiguredProvider();
    if (!config) {
      return res.status(500).json({
        error:
          'No AI API key configured. Add GROQ_API_KEY (or GEMINI_API_KEY) to your .env file and save it.',
      });
    }

    const rawConcept = String(req.body?.concept || '').trim().slice(0, 200);
    const studentName = String(req.body?.studentName || 'Student').slice(0, 100);
    const studentClass = String(req.body?.studentClass || '').slice(0, 50);
    const subject = String(req.body?.subject || '').slice(0, 80);
    const mistakeContext = Array.isArray(req.body?.mistakeContext)
      ? req.body.mistakeContext.slice(0, 10).map((m) => String(m).slice(0, 500))
      : [];
    const concept = rawConcept;

    if (!concept) {
      return res.status(400).json({ error: 'A weak concept is required to generate a lesson.' });
    }

    const contextLines =
      Array.isArray(mistakeContext) && mistakeContext.length > 0
        ? mistakeContext.map((m, i) => `${i + 1}. ${m}`).join('\n')
        : 'Student struggled with this concept on their recent exam paper.';

    const prompt = `You are a friendly, patient tutor for Parcha Check AI.
Create a short, student-friendly personalized lesson in BOTH English and Roman Urdu (the "urdu" key holds Roman Urdu) for a student who struggled with the following concept on their handwritten exam paper. Return ONLY valid JSON.

Student Details:
- Name: ${studentName}
- Class: ${studentClass}
- Subject: ${subject}
- Weak Concept: ${concept}

Observed Mistakes / Gaps from Student's Paper:
${contextLines}

JSON Structure:
{
  "english": {
    "title": "...",
    "simpleExplanation": "2-3 encouraging sentences",
    "steps": ["step 1", "step 2", "step 3"],
    "examples": [{ "problem": "...", "solution": "..." }],
    "practiceQuestions": [
      {
        "question": "...",
        "options": ["A", "B", "C"],
        "correctIndex": 0,
        "correctAnswer": "...",
      "explanation": "...",
      "explanationRoman": "..."
      }
    ]
  },
  "urdu": {
    "title": "... (in Roman Urdu, English letters only)",
    "simpleExplanation": "... (in Roman Urdu, English letters only)",
    "steps": ["... (in Roman Urdu, English letters only)"],
    "examples": [{ "problem": "...", "solution": "..." }],
    "practiceQuestions": [
      {
        "question": "... (in Roman Urdu, English letters only)",
        "options": ["..."],
        "correctIndex": 0,
        "explanation": "... (in Roman Urdu, English letters only)"
      }
    ]
  }
}

Provide 3 to 4 practiceQuestions in both languages.`;

    let lesson;
    if (config.provider === 'groq') {
      lesson = await callGroqJson({
        apiKey: config.apiKey,
        model: 'openai/gpt-oss-120b',
        useJsonFormat: true,
        maxTokens: 5000,
        messages: [{ role: 'user', content: prompt }],
      });
    } else {
      const ai = new GoogleGenAI({ apiKey: config.apiKey });
      const response = await ai.models.generateContent({
        model: 'gemini-2.5-flash',
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        config: {
          responseMimeType: 'application/json',
          responseSchema: LESSON_SCHEMA,
          temperature: 0.3,
        },
      });

      if (!response.text) {
        return res.status(502).json({
          error: 'Gemini returned an empty lesson response. Please try again.',
        });
      }
      lesson = JSON.parse(response.text);
    }

    if (!lesson?.english && !lesson?.urdu) {
      return res.status(502).json({ error: 'The lesson came back incomplete. Please try again.' });
    }

    return res.json({ concept, lesson });
  } catch (err) {
    console.error('Lesson generation error:', err);
    return res.status(err.status || 500).json({
      error: err.message || 'Failed to generate personalized lesson.',
    });
  }
});

app.post('/api/chat-followup', async (req, res) => {
  try {
    const config = getConfiguredProvider();
    if (!config) {
      return res.status(500).json({
        error:
          'No AI API key configured. Add GROQ_API_KEY (or GEMINI_API_KEY) to your .env file and save it.',
      });
    }

    const message = String(req.body?.message || '').trim().slice(0, 2000);
    const paperContext = req.body?.paperContext || {};
    const chatHistory = Array.isArray(req.body?.chatHistory) ? req.body.chatHistory.slice(-8) : [];
    if (!message) {
      return res.status(400).json({ error: 'Please enter a message.' });
    }

    const wantsPdf = /\b(pdf|word|docx|doc|notes|note|handwritten|computerized|guide|revision|worksheet|summary|bna|banado|banao|download)\b/i.test(
      message
    );
    const wantsComputerized = /\b(computerized|typed|digital|printed|neat|word|docx)\b/i.test(
      message
    );
    const requestedNoteStyle = wantsComputerized ? 'computerized' : 'handwritten';

    const systemContext = wantsPdf
      ? `You are Parcha Check AI, a warm, patient tutor creating study notes for a school/college student.
The user is asking you to create a tailored study document based on their checked exam paper.
Requested Style: ${requestedNoteStyle.toUpperCase()} (${
          requestedNoteStyle === 'handwritten'
            ? 'format like neat, clear handwritten notebook study notes with simple explanations, key formulas, and solved examples'
            : 'format like clean computerized academic notes with simple explanations, structured tables, and solved examples'
        }).

Paper Context:
- File: ${paperContext.fileName || 'Exam Paper'}
- Summary: ${paperContext.summary || 'N/A'}
- Questions & Evaluation: ${JSON.stringify(paperContext.questions || [])}
- Weak Concepts: ${(paperContext.strugglingConcepts || []).join(', ') || 'None'}

Writing Style Rules (CRITICAL):
- Write in SIMPLE, EVERYDAY, EASY-TO-UNDERSTAND language—explain as if teaching a student one-on-one.
- Be THOROUGHLY EXPLANATORY: never skip steps; explain *why* each step works and *what* mistake to avoid.
- Include at least 1 clear, step-by-step worked example in every concept section.

Return ONLY valid JSON with this exact structure:
{
  "reply": "A short 2-3 line ChatGPT-style message confirming whether **Handwritten** or **Computerized** PDF notes are ready to download.",
  "pdfDocument": {
    "fileName": "short-kebab-case-name.pdf",
    "noteStyle": "${requestedNoteStyle}",
    "title": "Clear Document Title",
    "subtitle": "Simple & Easy-to-Understand Preparation Notes",
    "language": "en" or "ur",
    "infoTable": [
      { "label": "Paper", "value": "${paperContext.fileName || 'Exam Paper'}" },
      { "label": "Focus Areas", "value": "Key topics covered" }
    ],
    "sections": [
      {
        "heading": "Part 1: Simple Topic Heading",
        "body": "Clear, easy-to-understand 4-6 sentence explanation in simple words explaining the core idea and why mistakes happen.",
        "bullets": ["Simple step or rule 1 (explained clearly)", "Simple step or rule 2 (explained clearly)"],
        "table": {
          "headers": ["Column 1", "Column 2"],
          "rows": [["Val 1", "Val 2"]]
        },
        "examples": ["Worked Example: Question -> Step 1 -> Step 2 -> Final Answer (with simple reason)"],
        "codeBlock": ""
      }
    ],
    "conclusion": "A warm, simple concluding summary and quick revision tip for the next exam."
  }
}
If the user asked in Urdu, write the PDF content in simple, natural Urdu script and set "language": "ur".`
      : `You are Parcha Check AI, a helpful and encouraging study tutor.
The user is asking a follow-up question about their checked exam paper.

Paper Context:
- File: ${paperContext.fileName || 'Exam Paper'}
- Summary: ${paperContext.summary || 'N/A'}
- Questions & Evaluation: ${JSON.stringify(paperContext.questions || [])}
- Weak Concepts: ${(paperContext.strugglingConcepts || []).join(', ') || 'None'}

Instructions:
When the user asks for the answer or explanation to any question, format your response using this exact clean structure:

### **Question: [Write the question clearly]**

**Solution:**

**Step 1: [Short step title]**
[Clear explanation + math using \\[ ... \\] for display equations or \\( ... \\) for inline math]

**Step 2: [Short step title]**
[Clear explanation + math]

**Step 3: [Short step title]**
[Continue steps as needed]

**Final Answer:**
\\[ \\boxed{\\text{Answer} = ...} \\]

**Simple Explanation:**
[4 to 6 clear lines explaining why this works and a quick example/tip so the student understands completely.]

**Therefore, [concise concluding statement].**

If the user asks in Urdu or Roman Urdu, keep the headings clear and write the explanation naturally in that language/style.`;

    let reply = '';
    let pdfDocument = null;

    if (wantsPdf) {
      let parsedPdfResponse;
      if (config.provider === 'groq') {
        parsedPdfResponse = await callGroqJson({
          apiKey: config.apiKey,
          model: 'openai/gpt-oss-120b',
          useJsonFormat: true,
          maxTokens: 3000,
          messages: [
            { role: 'system', content: systemContext },
            ...chatHistory.slice(-6).map((m) => ({
              role: m.role === 'user' ? 'user' : 'assistant',
              content: m.text,
            })),
            { role: 'user', content: message.trim() },
          ],
        });
      } else {
        const ai = new GoogleGenAI({ apiKey: config.apiKey });
        const response = await ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: [{ role: 'user', parts: [{ text: `${systemContext}\n\nUser Request: ${message.trim()}` }] }],
          config: { responseMimeType: 'application/json', temperature: 0.3 },
        });
        parsedPdfResponse = JSON.parse(response.text || '{}');
      }

      reply =
        parsedPdfResponse?.reply ||
        'Here are your tailored preparation notes in PDF format. Click below to download.';
      pdfDocument = parsedPdfResponse?.pdfDocument || null;
    } else if (config.provider === 'groq') {
      const messages = [
        { role: 'system', content: systemContext },
        ...chatHistory.slice(-8).map((m) => ({
          role: m.role === 'user' ? 'user' : 'assistant',
          content: m.text,
        })),
        { role: 'user', content: message.trim() },
      ];

      const response = await fetch('https://api.groq.com/openai/v1/chat/completions', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${config.apiKey}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          model: 'openai/gpt-oss-120b',
          messages,
          temperature: 0.4,
        }),
      });
      const data = await response.json();
      if (!response.ok) {
        throw new Error(data?.error?.message || `Groq API error (${response.status})`);
      }
      reply = data?.choices?.[0]?.message?.content || '';
    } else {
      const ai = new GoogleGenAI({ apiKey: config.apiKey });
      const historyText = chatHistory
        .slice(-8)
        .map((m) => `${m.role === 'user' ? 'User' : 'Assistant'}: ${m.text}`)
        .join('\n');

      const response = await ai.models.generateContent({
        model: 'gemini-2.5-flash',
        contents: [
          {
            role: 'user',
            parts: [
              {
                text: `${systemContext}\n\nRecent Conversation:\n${historyText}\n\nUser: ${message.trim()}`,
              },
            ],
          },
        ],
        config: { temperature: 0.4 },
      });
      reply = response.text || '';
    }

    if (!reply) {
      return res.status(502).json({ error: 'AI returned an empty reply.' });
    }

    return res.json({ reply, pdfDocument });
  } catch (err) {
    console.error('Chat follow-up error:', err);
    return res.status(err.status || 500).json({
      error: err.message || 'Failed to get AI response.',
    });
  }
});

app.get('/api/health', (_req, res) => {
  res.json({ ok: true, aiConfigured: Boolean(getConfiguredProvider()) });
});

app.use((err, _req, res, _next) => {
  if (err instanceof multer.MulterError && err.code === 'LIMIT_FILE_SIZE') {
    return res.status(400).json({ error: 'File exceeds the 10 MB maximum size limit.' });
  }
  if (err instanceof multer.MulterError && err.code === 'LIMIT_UNEXPECTED_FILE') {
    return res.status(400).json({ error: 'You can upload a maximum of 10 images at a time.' });
  }
  return res.status(400).json({ error: err.message || 'Invalid upload request.' });
});

export default app;

if (process.env.VERCEL !== '1') {
  app.listen(PORT, () => {
    console.log(`Parcha Check AI server listening on http://localhost:${PORT}`);
  });
}
