const SPREADSHEET_URL = "https://docs.google.com/spreadsheets/d/1hN5FvH3v5tqR_SSeDrMMhfUesGOQGtWHMAqRb4YVelE/edit";

const SHEET_NAMES = {
  questions: "Questions",
  participants: "Participants",
  answers: "Answers",
};

const QUESTION_COUNT = 30;
const DEFAULT_TIME_LIMIT_SECONDS = 10;
const ALLOWED_CHOICES = ["yes", "no", "unsure"];
const YOB_LIMIT = 2000;

function doGet() {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Maturitní práce - čtenářské porozumění")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/** Includes an HTML file, used to keep the CSS in a separate editable file. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function db_() {
  return SpreadsheetApp.openByUrl(SPREADSHEET_URL);
}

function rowsAsObjects_(sheet) {
  if (!sheet) throw new Error("Databáze nebyla nalezena.");

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(value => String(value).trim());
  return values.slice(1)
    .filter(row => row.some(value => value !== ""))
    .map(row => {
      const item = {};
      headers.forEach((header, index) => {
        if (header) item[header] = row[index];
      });
      return item;
    });
}

function getQuestionRows_() {
  return rowsAsObjects_(db_().getSheetByName(SHEET_NAMES.questions));
}

function getParticipantRows_() {
  return rowsAsObjects_(db_().getSheetByName(SHEET_NAMES.participants));
}

function findParticipant_(participantId) {
  return getParticipantRows_().find(row =>
    String(row.participant_id) === String(participantId));
}

/**
 * Returns the participant's 30 questions based on their assigned form.
 * Form A: a_o_1..10 + a_p_1..10 + f_1..10.
 * Form B: b_o_1..10 + b_p_1..10 + f_1..10.
 */
function getParticipantQuestions_(participantId, formVersion) {
  if (formVersion !== "A" && formVersion !== "B") {
    throw new Error("Není validní verze dotazníku.");
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = "questionSet_" + String(participantId);
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (error) {
      cache.remove(cacheKey);
    }
  }

  const prefix = formVersion.toLowerCase();
  const requiredIds = [];
  ["o", "p", "f"].forEach(group => {
    for (let number = 1; number <= 10; number++) {
      requiredIds.push(group === "f"
        ? `f_${number}`
        : `${prefix}_${group}_${number}`);
    }
  });

  const questionById = new Map();
  getQuestionRows_().forEach(row => {
    const id = String(row.question_id || "").trim();
    if (!id) return;
    if (questionById.has(id)) {
      throw new Error(`Duplikátní question_id v Questions tabulce: ${id}`);
    }
    questionById.set(id, row);
  });

  const questions = requiredIds.map(id => {
    const row = questionById.get(id);
    if (!row) throw new Error(`Chybějící otázka v Questions tabulce: ${id}`);

    const text = String(row.question || "").trim();
    if (!text) throw new Error(`Otázka ${id} nemá žádný text.`);

    return {
      id: id,
      text: text,
      timeLimitSeconds: DEFAULT_TIME_LIMIT_SECONDS,
    };
  });

  const shuffledQuestions = seededShuffle_(questions, String(participantId))
    .slice(0, QUESTION_COUNT);

  try {
    const serialized = JSON.stringify(shuffledQuestions);
    if (serialized.length < 90000) cache.put(cacheKey, serialized, 21600);
  } catch (error) {
    // Cache is an optimization only.
  }

  return shuffledQuestions;
}

/** Deterministic Fisher–Yates shuffle seeded by participant ID. */
function seededShuffle_(items, seedText) {
  const result = items.slice();
  let seed = 2166136261;

  for (let i = 0; i < seedText.length; i++) {
    seed ^= seedText.charCodeAt(i);
    seed = Math.imul(seed, 16777619);
  }

  function random() {
    seed += 0x6D2B79F5;
    let value = seed;
    value = Math.imul(value ^ (value >>> 15), value | 1);
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61);
    return ((value ^ (value >>> 14)) >>> 0) / 4294967296;
  }

  for (let i = result.length - 1; i > 0; i--) {
    const j = Math.floor(random() * (i + 1));
    [result[i], result[j]] = [result[j], result[i]];
  }

  return result;
}

/** Assigns the less-used form within the participant's age group. */
function chooseFormVersion_(birthYear, participantRows) {
  const generation = birthYear < YOB_LIMIT ? "old" : "young";
  let countA = 0;
  let countB = 0;

  participantRows.forEach(row => {
    const existingBirthYear = Number(row.birth_year);
    const existingGeneration = existingBirthYear < YOB_LIMIT ? "old" : "young";
    if (existingGeneration !== generation) return;

    const form = String(row.form_version || "").toUpperCase();
    if (form === "A") countA++;
    if (form === "B") countB++;
  });

  return countA <= countB ? "A" : "B";
}

/** Returns current A/B allocation counts for display when the welcome page opens. */
function getFormCounts() {
  const counts = {
    old: { A: 0, B: 0 },
    young: { A: 0, B: 0 },
  };

  getParticipantRows_().forEach(row => {
    const birthYear = Number(row.birth_year);
    const generation = birthYear < YOB_LIMIT ? "old" : "young";
    const form = String(row.form_version || "").toUpperCase();
    if (counts[generation] && (form === "A" || form === "B")) {
      counts[generation][form]++;
    }
  });

  return counts;
}

/** Appends values by header name, independent of sheet column order. */
function appendObjectRow_(sheet, valuesByHeader) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) {
    throw new Error(`${sheet.getName()} tabulka nemá řádek s hlavičkou.`);
  }

  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
    .map(value => String(value).trim());
  const missingHeaders = Object.keys(valuesByHeader)
    .filter(header => headers.indexOf(header) === -1);
  if (missingHeaders.length) {
    throw new Error(`Chybějící sloupce v ${sheet.getName()}: ${missingHeaders.join(", ")}`);
  }

  sheet.appendRow(headers.map(header =>
    Object.prototype.hasOwnProperty.call(valuesByHeader, header)
      ? valuesByHeader[header]
      : ""));
}

function getSessionStartMs_(participant) {
  const value = participant.created_at;
  const timestamp = value instanceof Date ? value.getTime() : new Date(value).getTime();
  if (!Number.isFinite(timestamp)) {
    throw new Error("Účastník nemá platný čas zahájení session.");
  }
  return timestamp;
}

/** Calculates a question's timing from the one session start timestamp. */
function getQuestionTiming_(sessionStartMs, questionIndex) {
  const durationMs = DEFAULT_TIME_LIMIT_SECONDS * 1000;
  const startedAtMs = sessionStartMs + questionIndex * durationMs;
  const deadlineMs = startedAtMs + durationMs;
  return {
    questionIndex: questionIndex,
    startedAt: new Date(startedAtMs).toISOString(),
    deadline: new Date(deadlineMs).toISOString(),
    timeLimitSeconds: DEFAULT_TIME_LIMIT_SECONDS,
  };
}

function getAllQuestionTimings_(sessionStartMs, questions) {
  return questions.map((question, index) => {
    const timing = getQuestionTiming_(sessionStartMs, index);
    return {
      questionId: question.id,
      startedAt: timing.startedAt,
      deadline: timing.deadline,
      status: index === 0 ? "started" : "scheduled",
    };
  });
}

function getAnsweredQuestionIds_(participantId, answers) {
  return new Set(answers
    .filter(row => String(row.participant_id) === String(participantId))
    .map(row => String(row.question_id)));
}

/** Creates a participant and returns all 30 questions in one request. */
function createParticipant(metadata) {
  if (!metadata) throw new Error("Chybí údaje účastníka.");

  const nativeLanguage = String(metadata.native_language || "").trim();
  const birthYear = Number(metadata.birth_year);
  const educationLevel = String(metadata.education_level || "").trim();
  const currentYear = new Date().getFullYear();

  if (!nativeLanguage) throw new Error("Prosím uveďte Váš rodný jazyk.");
  if (!Number.isInteger(birthYear) || birthYear < 1900 || birthYear > currentYear) {
    throw new Error("Prosím uveďte Váš rok narození.");
  }
  if (!educationLevel) throw new Error("Prosím uveďte nejvyšší dosažené vzdělání.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const db = db_();
    const participantsSheet = db.getSheetByName(SHEET_NAMES.participants);
    if (!participantsSheet) throw new Error("Chybí list Participants.");

    const participantId = Utilities.getUuid();
    const participantRows = rowsAsObjects_(participantsSheet);
    const formVersion = chooseFormVersion_(birthYear, participantRows);
    const questions = getParticipantQuestions_(participantId, formVersion);
    const sessionStartedAt = new Date();

    appendObjectRow_(participantsSheet, {
      participant_id: participantId,
      native_language: nativeLanguage,
      birth_year: birthYear,
      education_level: educationLevel,
      created_at: sessionStartedAt,
      form_version: formVersion,
    });

    const sessions = getAllQuestionTimings_(sessionStartedAt.getTime(), questions);

    return {
      participantId: participantId,
      formVersion: formVersion,
      questions: questions,
      questionIndex: 0,
      sessionStartedAt: sessionStartedAt.toISOString(),
      session: sessions[0],
      // Computed in memory; these are not written to any sheet.
      sessions: sessions,
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Restores progress after a refresh. The next unanswered question keeps its
 * original position in the fixed timeline; refreshing never resets its timer.
 */
function getParticipantProgress(participantId) {
  if (!participantId) throw new Error("Chybí participant_id.");

  const participant = findParticipant_(participantId);
  if (!participant) throw new Error("Tato session nenalezena.");

  const questions = getParticipantQuestions_(
    String(participantId),
    String(participant.form_version).toUpperCase()
  );
  const db = db_();
  const answers = rowsAsObjects_(db.getSheetByName(SHEET_NAMES.answers));
  const answeredIds = getAnsweredQuestionIds_(participantId, answers);
  const questionIndex = questions.findIndex(question => !answeredIds.has(question.id));
  const sessionStartMs = getSessionStartMs_(participant);
  const sessions = getAllQuestionTimings_(sessionStartMs, questions);

  if (questionIndex === -1) {
    return {
      completed: true,
      total: questions.length,
      questions: questions,
      sessions: sessions,
      sessionStartedAt: new Date(sessionStartMs).toISOString(),
    };
  }

  return {
    completed: false,
    questions: questions,
    question: questions[questionIndex],
    questionIndex: questionIndex,
    total: questions.length,
    session: sessions[questionIndex],
    sessions: sessions,
    sessionStartedAt: new Date(sessionStartMs).toISOString(),
  };
}

/**
 * Compatibility endpoint for the existing frontend. It does not write a row:
 * the question's start and deadline are derived from Participants.created_at.
 */
function startQuestion(participantId, questionId) {
  if (!participantId || !questionId) {
    throw new Error("Chybějící participant_id nebo question_id.");
  }

  const participant = findParticipant_(participantId);
  if (!participant) throw new Error("Neznámý účastník.");

  const questions = getParticipantQuestions_(
    String(participantId),
    String(participant.form_version).toUpperCase()
  );
  const questionIndex = questions.findIndex(item => item.id === String(questionId));
  if (questionIndex === -1) throw new Error("Neznámá otázka pro tohoto účastníka.");

  const timing = getQuestionTiming_(getSessionStartMs_(participant), questionIndex);
  return {
    questionId: String(questionId),
    questionIndex: questionIndex,
    startedAt: timing.startedAt,
    deadline: timing.deadline,
    timeLimitSeconds: timing.timeLimitSeconds,
  };
}

/**
 * Saves an answer. Safe to call asynchronously after the browser has already
 * advanced to the next question. The client should pass answeredAt (ISO string
 * or epoch milliseconds) captured at the instant the question ended, so RPC
 * latency does not incorrectly turn an on-time answer into a timeout.
 */
function submitAnswer(payload) {
  if (!payload || !payload.participantId || !payload.questionId) {
    throw new Error("Chybějící participant_id nebo question_id.");
  }

  const participantId = String(payload.participantId);
  const questionId = String(payload.questionId);
  const response = payload.answer || {};
  const choice = response.choice == null || response.choice === ""
    ? null
    : String(response.choice);
  const correction = String(response.correction || "").trim();

  if (choice !== null && ALLOWED_CHOICES.indexOf(choice) === -1) {
    throw new Error("Nepřípustná odpověď.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const db = db_();
    const participant = rowsAsObjects_(db.getSheetByName(SHEET_NAMES.participants)).find(row =>
      String(row.participant_id) === participantId);
    if (!participant) throw new Error("Neznámý účastník.");

    const questions = getParticipantQuestions_(
      participantId,
      String(participant.form_version).toUpperCase()
    );
    const questionIndex = questions.findIndex(item => item.id === questionId);
    if (questionIndex === -1) throw new Error("Neznámá otázka.");

    const answersSheet = db.getSheetByName(SHEET_NAMES.answers);
    if (!answersSheet) throw new Error("Chybí list Answers.");
    const answers = rowsAsObjects_(answersSheet);
    const duplicate = answers.find(row =>
      String(row.participant_id) === participantId &&
      String(row.question_id) === questionId);

    if (duplicate) {
      return {
        alreadySubmitted: true,
        // The original timeout result is not persisted, so it is unknown here.
        timedOut: null,
        completed: questions.every(question => answers.some(row =>
          String(row.participant_id) === participantId &&
          String(row.question_id) === question.id)),
        nextQuestionIndex: null,
      };
    }

    const sessionStartMs = getSessionStartMs_(participant);
    const timing = getQuestionTiming_(sessionStartMs, questionIndex);
    const nowMs = Date.now();
    const startMs = new Date(timing.startedAt).getTime();
    const deadlineMs = new Date(timing.deadline).getTime();

    // answeredAt is captured by the browser at the transition. It prevents a
    // delayed background RPC from being classified as late merely due to
    // network/server latency. If omitted, server receipt time is used.
    let answeredAtMs = nowMs;
    if (payload.answeredAt !== undefined && payload.answeredAt !== null && payload.answeredAt !== "") {
      answeredAtMs = typeof payload.answeredAt === "number"
        ? payload.answeredAt
        : new Date(payload.answeredAt).getTime();
      if (!Number.isFinite(answeredAtMs)) throw new Error("Neplatný čas odeslání odpovědi.");
    }

    // A small clock-skew allowance is used only for the start boundary.
    if (answeredAtMs < startMs - 1500) {
      throw new Error("Tato otázka ještě nezačala.");
    }
    if (answeredAtMs > nowMs + 15000) {
      throw new Error("Čas odeslání odpovědi je v budoucnosti.");
    }

    const timedOut = answeredAtMs >= deadlineMs;
    const savedAt = new Date();
    // Store the selected option and correction in separate spreadsheet columns.
    // The correction is relevant only when the participant selects "no".
    appendObjectRow_(answersSheet, {
      participant_id: participantId,
      question_id: questionId,
      answer: choice,
      correction: choice === "no" ? correction : "",
      submitted_at: savedAt,
    });

    const updatedAnswers = answers.concat([{
      participant_id: participantId,
      question_id: questionId,
    }]);
    const answeredIds = getAnsweredQuestionIds_(participantId, updatedAnswers);
    const nextIndex = questions.findIndex(question => !answeredIds.has(question.id));

    return {
      alreadySubmitted: false,
      timedOut: timedOut,
      completed: nextIndex === -1,
      nextQuestionIndex: nextIndex === -1 ? null : nextIndex,
    };
  } finally {
    lock.releaseLock();
  }
}
