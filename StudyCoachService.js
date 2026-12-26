/**
 * StudyCoachService.gs
 * Generates a 3-question interactive revision flash-quiz grounded in a student's
 * specific subject, unit/topic, and class level. Uses Gemini API if GEMINI_API_KEY
 * is stored in Script Properties, with a built-in structured study fallback.
 */

function generateUnitFlashQuiz(subject, unitName, currentScore, scale) {
  const email = Session.getActiveUser().getEmail();
  const student = lookupStudentByEmail_(email);
  if (!student) {
    throw new Error('Unauthorized student account.');
  }

  const cleanSubj = String(subject || '').trim();
  const cleanUnit = String(unitName || '').trim();
  if (!cleanSubj || !cleanUnit) {
    throw new Error('Subject and unit are required.');
  }

  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (apiKey) {
    try {
      const aiQuestions = callGeminiForStudyQuiz_(apiKey, student.className, cleanSubj, cleanUnit, currentScore, scale);
      if (aiQuestions && aiQuestions.length === 3) {
        return {
          source: 'ai',
          subject: cleanSubj,
          unit: cleanUnit,
          questions: aiQuestions
        };
      }
    } catch (e) {
      // Fall through cleanly to structured coach questions if API quota/network fails
    }
  }

  return {
    source: 'coach',
    subject: cleanSubj,
    unit: cleanUnit,
    questions: buildStructuredFallbackQuiz_(student.className, cleanSubj, cleanUnit)
  };
}

function callGeminiForStudyQuiz_(apiKey, className, subject, unitName, currentScore, scale) {
  const prompt =
    'You are an encouraging Cambridge International school Study Coach at Black Rhino Academy.\n' +
    'Create exactly 3 multiple-choice revision questions for a student in ' + className + '.\n' +
    'Subject: ' + subject + '\n' +
    'Topic / Unit: ' + unitName + '\n' +
    (currentScore !== null && currentScore !== '' ? ('Student current unit score: ' + currentScore + ' out of ' + scale + '\n') : '') +
    'Return ONLY valid JSON as an array of 3 objects with these exact keys:\n' +
    '[{"q":"question text","options":["A","B","C","D"],"answerIndex":0,"explanation":"short helpful explanation"}]';

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=' + encodeURIComponent(apiKey);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.4,
      responseMimeType: 'application/json'
    }
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) return null;
  const parsed = JSON.parse(res.getContentText());
  const rawText = parsed && parsed.candidates && parsed.candidates[0] &&
    parsed.candidates[0].content && parsed.candidates[0].content.parts &&
    parsed.candidates[0].content.parts[0] && parsed.candidates[0].content.parts[0].text;

  if (!rawText) return null;
  const list = JSON.parse(rawText);
  if (!Array.isArray(list) || list.length < 3) return null;

  return list.slice(0, 3).map(function (item) {
    return {
      q: String(item.q || '').trim(),
      options: Array.isArray(item.options) ? item.options.slice(0, 4).map(String) : ['Option A', 'Option B', 'Option C', 'Option D'],
      answerIndex: Math.max(0, Math.min(3, Number(item.answerIndex) || 0)),
      explanation: String(item.explanation || '').trim()
    };
  });
}

function buildStructuredFallbackQuiz_(className, subject, unitName) {
  return [
    {
      q: '1. Core Concept Check (' + subject + ' — ' + unitName + '): What is the best first step when revising this topic for an assessment?',
      options: [
        'Define key vocabulary and review worked examples from class notes',
        'Memorize only the final answers without checking the method',
        'Skip foundational definitions and jump straight to timed past papers',
        'Avoid reviewing mistakes made in earlier class exercises'
      ],
      answerIndex: 0,
      explanation: 'Mastering key terms and worked examples builds the foundation needed for multi-step Cambridge questions.'
    },
    {
      q: '2. Exam Technique (' + subject + '): When a question in "' + unitName + '" asks you to "Explain" or "Justify" (2–3 marks), what should your answer include?',
      options: [
        'A single-word label with no reasoning',
        'A clear statement supported by a specific reason, evidence, or step-by-step working',
        'Repeating the exact wording of the question',
        'Only a rough guess without units or terminology'
      ],
      answerIndex: 1,
      explanation: 'In Cambridge mark schemes, "Explain" and "Justify" award separate marks for the point AND the scientific/analytical reason.'
    },
    {
      q: '3. Active Recall Strategy: Which 15-minute routine boosts retention most before your next ' + subject + ' check-in?',
      options: [
        'Re-reading the textbook passively three times',
        'Closing your notebook, writing everything you remember about "' + unitName + '", then checking gaps',
        'Highlighting every sentence on the page in bright colors',
        'Waiting until the morning of the test to look at the topic'
      ],
      answerIndex: 1,
      explanation: 'Active recall (testing yourself from memory before checking notes) is proven to double long-term retention.'
    }
  ];
}