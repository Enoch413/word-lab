"use strict";

const WORD_LAB_EXAMS = "wordLabExams";
const WORD_LAB_SCORES = "wordLabScores";
const WORKBOOK_PASS_PERCENT = 90;
const WORKBOOK_ATTEMPTS = ["first", "second", "third", "fourth", "fifth"];
const attemptNumber = (attempt) => WORKBOOK_ATTEMPTS.indexOf(attempt) + 1;

function needsDuplexBlankPage(pageCount, completed, totalCopies) {
  return totalCopies > 1 && completed < totalCopies && pageCount % 2 === 1;
}

function activeWorkbookRevision(exam, studentId) {
  return Number(exam.studentVersions?.[studentId] || exam.baseVersionId || exam.revision);
}

function formatCompactDays(days) {
  const unique = Array.from(new Set(days.map(Number).filter((day) => Number.isInteger(day) && day > 0))).sort((a, b) => a - b);
  const ranges = [];
  for (let index = 0; index < unique.length; index++) {
    const start = unique[index];
    let end = start;
    while (unique[index + 1] === end + 1) {
      end = unique[++index];
    }
    const pad = (day) => String(day).padStart(2, "0");
    ranges.push(start === end ? pad(start) : `${pad(start)}~${pad(end)}`);
  }
  return ranges.join(", ");
}

function formatCompactVocabularyRange(selections) {
  if (!selections?.length) return "";
  const byLevel = new Map();
  for (const item of selections) {
    if (!item?.level || !item?.day) continue;
    if (!byLevel.has(item.level)) byLevel.set(item.level, []);
    byLevel.get(item.level).push(item.day);
  }
  return Array.from(byLevel.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([level, days]) => `Lv.${String(level).padStart(2, "0")} DAY ${formatCompactDays(days)}`)
    .join(", ");
}

function compactWorkbookScopeLabel(label) {
  const text = String(label || "").trim();
  if (!text) return "";
  return text.split(" · ").map((segment) => {
    try {
      const days = parseWorkbookDays(segment);
      return days.length ? formatCompactVocabularyRange(days) : segment;
    } catch {
      return segment;
    }
  }).join(" · ");
}

function workbookScopeLabel(scope, rawText) {
  return [scope ? formatCompactVocabularyRange(parseWorkbookDays(scope)) : "", rawText.trim() ? "붙여넣기 단어" : ""].filter(Boolean).join(" · ").slice(0, 180);
}

function workbookStudentScope(exam, studentId) {
  const revision = activeWorkbookRevision(exam, studentId);
  return compactWorkbookScopeLabel(exam.scopeLabels?.[String(revision)] || exam.scopeLabel || "");
}

function workbookDayButtons(days, maxDay, displayedMax = maxDay) {
  return Array.from({ length: displayedMax }, (_, index) => {
    const day = index + 1;
    const chosen = days.includes(day);
    return `<button type="button" class="vocabulary-day-btn" data-student-day="${day}" aria-pressed="${chosen}" ${day > maxDay && !chosen ? "disabled" : ""}>DAY ${String(day).padStart(2, "0")}</button>`;
  }).join("");
}
const CODE_LAB_CLASS_NAMES = new Map([
  ["class-m1-a", "중1A"], ["class-m1-b", "중1B"], ["class-m2-a", "중2A"], ["class-m2-b", "중2B"],
  ["class-m3-a", "중3A"], ["class-m3-b", "중3B"], ["class-1-gangseo-a", "1강서A"], ["class-1-gangseo-b", "1강서B"],
  ["class-2-gangseo-a", "2강서A"], ["class-2-gangseo-b", "2강서B"], ["class-3-gangseo", "3강서"],
  ["class-3-gangseo-a", "3강서A"], ["class-3-gangseo-b", "3강서B"],
  ["class-1-seonbu", "1선부"], ["class-2-seonbu", "2선부"], ["class-3-seonbu", "3선부"],
  ["class-1-danwon", "1단원"], ["class-2-danwon", "2단원"], ["class-3-danwon", "3단원"],
  ["class-grammar-only", "초중등"],
]);

function parseWorkbookDays(value) {
  const days = new Map();
  let level;
  for (const part of value.split(/[,;\n]+/).map((item) => item.trim()).filter(Boolean)) {
    const header = part.match(/^(?:lv\.?\s*|레벨\s*)(\d{1,2})\s+(?:day\s*)?(.+)$/i);
    if (header) level = Number(header[1]);
    const range = (header?.[2] || part).match(/^(?:day\s*)?(\d{1,2})(?:\s*[-~–]\s*(\d{1,2}))?$/i);
    const start = Number(range?.[1]);
    const end = Number(range?.[2] ?? start);
    if (!isVocabularyLevel(level) || !range || start < 1 || end < start || end > getVocabularyDayCount(level)) {
      throw new Error(`보카코드 범위를 확인해 주세요. ${part}`);
    }
    for (let day = start; day <= end; day++) {
      days.set(`${level}:${day}`, { level, day, limit: false });
    }
  }
  return Array.from(days.values());
}

function buildWorkbookVersion(scope, rawText, exam) {
  const selections = parseWorkbookDays(scope);
  const [model] = buildClassModels({
    className: exam.className,
    quizMode: exam.quizMode,
    rawText,
    vocabulary: selections[0],
    additionalVocabulary: selections.slice(1),
    includePasted: Boolean(selections.length && rawText.trim()),
  }, 0);
  const { entries, invalidLines, vocabularyUnavailable } = model.parsed;
  if (vocabularyUnavailable) throw new Error("보카코드 단어장을 불러오지 못했습니다.");
  if (invalidLines.length) throw new Error(`붙여넣기 ${invalidLines[0].lineNumber}번째 줄의 단어와 뜻을 확인해 주세요.`);
  if (entries.length < exam.questionCount) {
    throw new Error(`출제 범위에 단어가 ${entries.length}개 있습니다. ${exam.questionCount}문항을 만들 수 있도록 범위를 늘려 주세요.`);
  }
  if (exam.meaningMode === "all-pos" && exam.quizMode !== "meaning-to-word") {
    const missing = entries.find((entry) => splitMeaningByPartOfSpeech(entry.meaning).some((group) => !group.meaning));
    if (missing) throw new Error(`${missing.word}의 품사별 뜻을 확인해 주세요.`);
  }
  const { sessions } = buildSessionBundles(entries, WORKBOOK_ATTEMPTS.length, exam.questionCount);
  const positions = new Map(entries.map((entry, index) => [entry.id, index]));
  const attempts = {};
  sessions.forEach((session, index) => {
    const order = session.map((entry) => positions.get(entry.id));
    const previous = attempts[WORKBOOK_ATTEMPTS[index - 1]];
    if (previous?.every((position, offset) => position === order[offset])) order.push(order.shift());
    attempts[WORKBOOK_ATTEMPTS[index]] = order;
  });
  const version = {
    scope, rawText, words: entries.map(({ word, meaning }) => ({ word, meaning })), ...attempts,
  };
  if (new TextEncoder().encode(JSON.stringify(version)).length > 650_000) {
    throw new Error("출제 범위가 너무 큽니다. 학생에게 배정할 범위를 나누어 등록해 주세요.");
  }
  return version;
}

function workbookGrade(value, requested, exam) {
  const score = value.trim() === "" ? null : Number(value);
  if (score !== null && (!Number.isInteger(score) || score < 0 || score > exam.questionCount)) {
    throw new Error(`점수는 0~${exam.questionCount} 사이 정답 개수로 입력해 주세요.`);
  }
  if (requested === "pass" || requested === "retest") return { score, status: requested, manual: true };
  if (score === null) return null;
  return { score, status: score * 100 >= exam.passPercent * exam.questionCount ? "pass" : "retest", manual: false };
}

function workbookNeedsRetest(record) {
  return Boolean(nextWorkbookRetest(record));
}

function nextWorkbookRetest(record) {
  for (let index = 0; index < WORKBOOK_ATTEMPTS.length - 1; index++) {
    if (record?.[WORKBOOK_ATTEMPTS[index]]?.status !== "retest") return null;
    const next = WORKBOOK_ATTEMPTS[index + 1];
    if (!record[next]) return next;
  }
  return null;
}

function workbookAttemptOpen(record, attempt) {
  const index = WORKBOOK_ATTEMPTS.indexOf(attempt);
  return index >= 0 && WORKBOOK_ATTEMPTS.slice(0, index).every((key) => record?.[key]?.status === "retest");
}

function workbookQuestionOrder(version, attempt) {
  if (version[attempt]) return version[attempt];
  // Earlier drafts saved two forms. Later attempts reuse their range with a stable rotation.
  const offset = (attemptNumber(attempt) - 2) % version.words.length;
  return version.second.map((position) => (position + offset) % version.words.length);
}

function createWorkbookStore(api, user, profile) {
  const root = api.db;
  const canPublish = profile.role === "admin";
  const fullAccess = canPublish ? profile.adminScope === "all" : profile.wordLabAccess === "all";
  const scope = Array.from(new Set((profile.classIds || []).filter((id) => typeof id === "string")));
  const doc = (...path) => api.doc(root, ...path);
  const rows = async (collection, filters = []) => {
    const ref = api.collection(root, collection);
    const request = filters.length ? api.query(ref, ...filters.map((filter) => api.where(...filter))) : ref;
    const snapshot = await api.getDocsFromServer(request);
    return snapshot.docs.map((item) => ({ ...item.data(), id: item.id }));
  };
  const staffStamp = () => ({ updatedAt: api.serverTimestamp(), updatedBy: user.uid });
  const examVersion = (id, revision) => doc(WORD_LAB_EXAMS, id, "versions", String(revision));
  const scoreRef = (exam, student) => doc(WORD_LAB_SCORES, `${exam.id}~${activeWorkbookRevision(exam, student.id)}~${student.id}`);
  const scoreData = (exam, student, current) => ({
    examId: exam.id, revision: activeWorkbookRevision(exam, student.id), classId: exam.classId, date: exam.date,
    studentId: student.id, title: exam.title, maxScore: exam.questionCount,
    first: current?.first ?? null, second: current?.second ?? null,
    ...Object.fromEntries(WORKBOOK_ATTEMPTS.slice(2).filter((attempt) => current && Object.hasOwn(current, attempt))
      .map((attempt) => [attempt, current[attempt]])),
    ...(current?.firstPrintedAt ? { firstPrintedAt: current.firstPrintedAt, firstPrintedBy: current.firstPrintedBy } : {}),
    ...staffStamp(),
  });

  return {
    uid: user.uid,
    canPublish,
    async roster() {
      const users = new Map();
      if (canPublish && fullAccess) {
        for (const row of await rows("users")) users.set(row.id, row);
      } else if (canPublish) {
        for (let start = 0; start < scope.length; start += 30) {
          const filters = [["classIds", "array-contains-any", scope.slice(start, start + 30)]];
          for (const row of await rows("users", filters)) users.set(row.id, row);
        }
      }
      const names = new Map(CODE_LAB_CLASS_NAMES);
      if (canPublish && fullAccess) {
        const catalog = await api.getDocFromServer(doc("portalContent", "prep-classes"));
        for (const item of catalog.data()?.payload?.classes || []) {
          if (item?.id && item.name) names.set(item.id, item.name);
        }
      }
      const students = Array.from(users.values())
        .filter((row) => row.role === "student" && !row.loginDisabled)
        .map((row) => ({
          id: row.id,
          name: String(row.name || row.loginId || row.studentId || row.id),
          classIds: (row.classIds || []).filter((id) => typeof id === "string" && (fullAccess || scope.includes(id))),
        }))
        .sort((a, b) => a.name.localeCompare(b.name, "ko"));
      const classIds = fullAccess
        ? new Set([...names.keys(), ...students.flatMap((student) => student.classIds)])
        : new Set(scope);
      const teachers = new Map(Array.from(users.values()).filter((row) => row.role === "admin")
        .map((row) => [row.id, String(row.name || row.loginId || "").trim()]));
      return { students, classes: Array.from(classIds, (id) => ({ id, name: names.get(id) || id })), teachers };
    },
    async day(date, classId, classes) {
      const filters = [["date", "==", date]];
      const queries = classId || fullAccess
        ? [classId ? [...filters, ["classId", "==", classId]] : filters]
        : classes.map((item) => [...filters, ["classId", "==", item.id]]);
      const [exams, scores] = await Promise.all([WORD_LAB_EXAMS, WORD_LAB_SCORES].map(async (collection) =>
        (await Promise.all(queries.map((filters) => rows(collection, filters)))).flat()
      ));
      exams.sort((a, b) => a.className.localeCompare(b.className, "ko") || a.title.localeCompare(b.title, "ko"));
      return { exams, scores };
    },
    async getVersion(exam, revision = exam.revision) {
      const snapshot = await api.getDocFromServer(examVersion(exam.id, revision));
      const version = snapshot.data();
      if (!version) throw new Error("저장된 시험 범위를 찾지 못했습니다.");
      return version;
    },
    async saveExam(exam, version, registrationId) {
      const requestedId = exam.id || registrationId;
      const reference = requestedId ? doc(WORD_LAB_EXAMS, requestedId) : api.doc(api.collection(root, WORD_LAB_EXAMS));
      if (registrationId && !exam.id) {
        try {
          const previous = (await api.getDocFromServer(reference)).data();
          if (previous?.createdBy === user.uid && previous.classId === exam.classId && previous.date === exam.date) {
            return reference.id;
          }
        } catch (error) {
          if (error.code !== "permission-denied") throw error;
        }
      }
      await api.runTransaction(root, async (transaction) => {
        const scopeLabel = workbookScopeLabel(version.scope, version.rawText);
        let revision = 1;
        if (exam.id) {
          const current = (await transaction.get(reference)).data();
          if (current?.revision !== exam.revision) throw new Error("다른 창에서 시험이 바뀌었습니다. 다시 열어 주세요.");
          revision = current.revision + 1;
          transaction.update(reference, { revision, versionId: String(revision), scopeLabel, ...staffStamp() });
        } else {
          const teacherName = String(profile.name || profile.loginId || "담당 강사").trim().slice(0, 100) || "담당 강사";
          transaction.set(reference, { ...exam, studentIds: exam.students.map((student) => student.id), teacherName, scopeLabel, revision, versionId: String(revision), createdBy: user.uid, ...staffStamp() });
        }
        transaction.set(examVersion(reference.id, revision), { ...version, ...staffStamp() });
      });
      return reference.id;
    },
    async reviseStudents(exam, revisions) {
      const reference = doc(WORD_LAB_EXAMS, exam.id);
      await api.runTransaction(root, async (transaction) => {
        const current = (await transaction.get(reference)).data();
        if (current?.revision !== exam.revision) throw new Error("다른 창에서 시험이 바뀌었습니다. 범위 수정을 다시 열어 주세요.");
        const studentVersions = { ...current.studentVersions };
        const baseVersionId = current.baseVersionId || current.versionId;
        const scopeLabels = { [baseVersionId]: current.scopeLabel, ...current.scopeLabels };
        let revision = current.revision;
        for (const { studentIds, version } of revisions) {
          revision++;
          const versionId = String(revision);
          for (const uid of studentIds) studentVersions[uid] = versionId;
          scopeLabels[versionId] = workbookScopeLabel(version.scope, version.rawText);
          transaction.set(examVersion(exam.id, revision), { ...version, ...staffStamp() });
        }
        const activeVersions = new Set([baseVersionId, ...Object.values(studentVersions)]);
        for (const id of Object.keys(scopeLabels)) {
          if (!activeVersions.has(id)) delete scopeLabels[id];
        }
        transaction.update(reference, {
          revision, versionId: String(revision), baseVersionId, studentVersions, scopeLabels, ...staffStamp(),
        });
      });
    },
    async saveGrade(exam, student, grade, attempt, original) {
      const reference = scoreRef(exam, student);
      await api.runTransaction(root, async (transaction) => {
        const current = (await transaction.get(doc(WORD_LAB_EXAMS, exam.id))).data();
        const score = (await transaction.get(reference)).data();
        if (!current || activeWorkbookRevision(current, student.id) !== activeWorkbookRevision(exam, student.id)) {
          throw new Error("시험 범위가 바뀌었습니다. 새 버전에서 점수를 기록해 주세요.");
        }
        const previous = score?.[attempt];
        if (previous?.score !== original?.score || previous?.status !== original?.status || previous?.manual !== original?.manual) {
          throw new Error("다른 창에서 이 점수를 수정했습니다. 보관함을 다시 열어 주세요.");
        }
        const index = WORKBOOK_ATTEMPTS.indexOf(attempt);
        if (index < 0) throw new Error("시험 차수를 확인해 주세요.");
        if (!workbookAttemptOpen(score, attempt)) {
          throw new Error(`${index}차 결과를 포함한 앞선 차수가 모두 재시험이어야 합니다.`);
        }
        const nextScore = { ...scoreData(exam, student, score), [attempt]: grade };
        if (grade?.status === "pass") {
          for (const later of WORKBOOK_ATTEMPTS.slice(index + 1)) nextScore[later] = null;
        }
        transaction.set(reference, nextScore);
      });
    },
    async markFirstPrinted(exam, student) {
      const reference = scoreRef(exam, student);
      await api.runTransaction(root, async (transaction) => {
        const current = (await transaction.get(reference)).data();
        if (current?.firstPrintedAt) return;
        transaction.set(reference, {
          ...scoreData(exam, student, current), firstPrintedAt: api.serverTimestamp(), firstPrintedBy: user.uid,
        });
      });
    },
    history(studentId, classes) {
      const filters = [["studentId", "==", studentId]];
      return fullAccess ? rows(WORD_LAB_SCORES, filters) : Promise.all(classes.map((item) =>
        rows(WORD_LAB_SCORES, [...filters, ["classId", "==", item.id]])
      )).then((records) => records.flat());
    },
    async deleteExam(exam) {
      const examRef = doc(WORD_LAB_EXAMS, exam.id);
      const snapshot = await api.getDocFromServer(examRef);
      const current = snapshot.data();
      if (!current) return;
      const scoreRows = await rows(WORD_LAB_SCORES, [["examId", "==", exam.id], ["classId", "==", current.classId]]);
      const childRefs = [
        ...Array.from({ length: Number(current.revision) || 1 }, (_, index) => examVersion(exam.id, index + 1)),
        ...scoreRows.map((row) => doc(WORD_LAB_SCORES, row.id)),
      ];
      for (let start = 0; start < childRefs.length; start += 400) {
        const batchRefs = childRefs.slice(start, start + 400);
        await api.runTransaction(root, async (transaction) => {
          for (const ref of batchRefs) transaction.delete(ref);
        });
      }
      await api.runTransaction(root, async (transaction) => {
        transaction.delete(examRef);
      });
    },
    async removeStudentsFromExam(exam, studentIds) {
      const removeSet = new Set((studentIds || []).filter((id) => typeof id === "string" && id));
      if (!removeSet.size) return;
      const examRef = doc(WORD_LAB_EXAMS, exam.id);
      const snapshot = await api.getDocFromServer(examRef);
      const current = snapshot.data();
      if (!current) return;
      const remaining = (current.students || []).filter((student) => !removeSet.has(student.id));
      if (!remaining.length) {
        await this.deleteExam(exam);
        return;
      }
      if (remaining.length === (current.students || []).length) return;
      const scoreRows = (await rows(WORD_LAB_SCORES, [["examId", "==", exam.id], ["classId", "==", current.classId]]))
        .filter((row) => removeSet.has(row.studentId));
      const scoreRefs = scoreRows.map((row) => doc(WORD_LAB_SCORES, row.id));
      for (let start = 0; start < scoreRefs.length; start += 400) {
        const batchRefs = scoreRefs.slice(start, start + 400);
        await api.runTransaction(root, async (transaction) => {
          for (const ref of batchRefs) transaction.delete(ref);
        });
      }
      let deleteWholeExam = false;
      await api.runTransaction(root, async (transaction) => {
        const latest = (await transaction.get(examRef)).data();
        if (!latest) return;
        const nextStudents = (latest.students || []).filter((student) => !removeSet.has(student.id));
        if (!nextStudents.length) {
          deleteWholeExam = true;
          return;
        }
        if (nextStudents.length === (latest.students || []).length) return;
        const nextStudentIds = nextStudents.map((student) => student.id);
        const patch = {
          students: nextStudents,
          studentIds: nextStudentIds,
          ...staffStamp(),
        };
        if (latest.studentVersions && typeof latest.studentVersions === "object") {
          const nextVersions = Object.fromEntries(
            Object.entries(latest.studentVersions).filter(([uid]) => !removeSet.has(uid))
          );
          patch.studentVersions = nextVersions;
          if (latest.scopeLabels && typeof latest.scopeLabels === "object") {
            const keepLabels = new Set([latest.baseVersionId, latest.versionId, ...Object.values(nextVersions)].filter(Boolean));
            patch.scopeLabels = Object.fromEntries(
              Object.entries(latest.scopeLabels).filter(([versionId]) => keepLabels.has(versionId))
            );
          }
        }
        transaction.update(examRef, patch);
      });
      if (deleteWholeExam) {
        await this.deleteExam(exam);
      }
    },
  };
}

function groupStudentExams(classData, roster, settings, date) {
  const models = buildOutputClassModels(classData, 0, roster);
  const blocker = validateClassModels(models, { ...settings, sessionCount: 2 }).find((message) => message.type === "error");
  if (blocker) throw new Error(blocker.text);
  if (!isValidDateFolderName(date)) throw new Error("시험 날짜를 확인해 주세요.");

  const groups = new Map();
  for (const model of models) {
    const questionCount = getEffectiveQuestionCount(model, settings);
    if (questionCount < 5) throw new Error(`${model.student.name} 학생의 출제 단어가 5개 미만입니다. 범위를 늘려 주세요.`);
    const days = model.vocabularySelections.slice().sort((a, b) => a.level - b.level || a.day - b.day);
    const scope = formatCompactVocabularyRange(days);
    const key = JSON.stringify([scope, questionCount]);
    if (!groups.has(key)) {
      groups.set(key, {
        scope,
        exam: {
          classId: classData.studentPlan.classId, className: model.className, date,
          students: [], questionCount, passPercent: WORKBOOK_PASS_PERCENT, quizMode: model.quizMode, meaningMode: settings.meaningMode,
          title: scope ? `단어 시험 · ${scope}`.slice(0, 80) : "단어 시험 · 공통 단어",
        },
      });
    }
    groups.get(key).exam.students.push({ id: model.student.id, name: model.student.name });
  }
  return Array.from(groups.values());
}

function mountClassStudentRanges(card, savedPlan, onChange) {
  const find = (selector) => card.querySelector(selector);
  const linkButton = find(".student-link-btn");
  const panel = find(".student-link-panel");
  const status = find(".student-link-status");
  const classPicker = find(".student-link-class");
  const shareButton = find(".student-share-day");
  const groupButton = find(".student-group-day");
  const cancelGroup = find(".student-cancel-group");
  const unlink = find(".student-unlink-btn");
  const shared = find(".student-shared-days");
  const groupPanel = find(".student-day-groups");
  const rows = find(".student-range-rows");
  const archiveActions = find(".student-archive-actions");
  const register = find(".student-register-btn");
  let connection, busy = false, grouping = false, batch;
  const pickedForGroup = new Set();
  const e = escapeHtml;

  if (savedPlan) {
    card._studentPlan = {
      ...savedPlan,
      sharedDays: [...savedPlan.sharedDays],
      students: savedPlan.students.map((student) => ({ ...student, days: [...student.days] })),
      groups: (savedPlan.groups || []).map((group) => ({
        ...group, days: [...group.days], members: [...group.members],
      })),
    };
  }

  function openPanel(open) {
    panel.hidden = !open;
    linkButton.setAttribute("aria-expanded", String(open));
  }

  function selectedLabel(days) {
    return days.length ? formatCompactDays(days) : "DAY 선택";
  }

  function refreshDayButtons(container, days, maxDay, displayedMax = maxDay) {
    container.innerHTML = workbookDayButtons(days, maxDay, displayedMax);
    enforceInputReadOnly();
  }

  function sharedLimit(plan, members) {
    return Math.min(60, ...plan.students
      .filter((student) => student.include && student.level && (!members || members.includes(student.id)))
      .map((student) => getVocabularyDayCount(student.level)));
  }

  function renderShared() {
    const plan = card._studentPlan;
    const details = shared.querySelector("details");
    if (!details) return;
    details.querySelector("summary").textContent = `공통 DAY · ${selectedLabel(plan.sharedDays)}`;
    if (details.open) {
      const limit = sharedLimit(plan);
      refreshDayButtons(details.querySelector(".vocabulary-days"), plan.sharedDays, limit, Math.max(limit, ...plan.sharedDays));
    }
  }

  function renderRows() {
    const plan = card._studentPlan;
    const students = getLinkedClassStudents(card);
    shareButton.hidden = archiveActions.hidden = !plan || !students?.length;
    unlink.hidden = !plan;
    groupButton.hidden = !plan || !students?.length || plan.sameDay;
    groupButton.textContent = grouping ? "선택 학생 묶기" : "DAY 묶음";
    cancelGroup.hidden = groupButton.hidden || !grouping;
    shareButton.setAttribute("aria-pressed", String(Boolean(plan?.sameDay)));
    shared.hidden = !plan?.sameDay || !students?.length;
    groupPanel.hidden = !plan || plan.sameDay || !students?.length || !plan.groups.length;
    if (!plan || !students?.length) {
      rows.replaceChildren();
      shared.replaceChildren();
      groupPanel.replaceChildren();
      return;
    }
    const expanded = new Set(Array.from(rows.querySelectorAll("details[open]"), (detail) => detail.closest("[data-pupil]").dataset.pupil));
    const sharedOpen = shared.querySelector("details")?.open;
    const openGroups = new Set(Array.from(groupPanel.querySelectorAll("details[open]"), (detail) => detail.closest("[data-day-group]").dataset.dayGroup));
    shared.innerHTML = plan.sameDay
      ? `<details ${sharedOpen ? "open" : ""}><summary class="vocabulary-summary"></summary><div class="vocabulary-days" role="group" aria-label="공통 DAY 선택"></div></details>`
      : "";
    const choices = new Map(plan.students.map((student) => [student.id, student]));
    const groupByStudent = new Map(plan.groups.flatMap((group, index) => group.members.map((id) => [id, { ...group, index }])));
    groupPanel.innerHTML = !plan.sameDay ? plan.groups.map((group, index) => `
      <section class="student-day-group" data-day-group="${e(group.id)}">
        <header>
          <strong>DAY 묶음 ${index + 1} · ${e(students.filter((student) => group.members.includes(student.id)).map((student) => student.name).join(", "))}</strong>
          <button class="btn btn-ghost" type="button" data-remove-group aria-label="DAY 묶음 ${index + 1} 해제">묶음 해제</button>
        </header>
        <details ${openGroups.has(group.id) ? "open" : ""}>
          <summary class="vocabulary-summary">묶음 DAY · ${selectedLabel(group.days)}</summary>
          <div class="vocabulary-days" role="group" aria-label="DAY 묶음 ${index + 1} 선택"></div>
        </details>
      </section>`).join("") : "";
    rows.innerHTML = students.map((student) => {
      const choice = choices.get(student.id);
      const group = groupByStudent.get(student.id);
      const levelOptions = Array.from({ length: 6 }, (_, index) => {
        const level = index + 1;
        return `<option value="${level}" ${choice.level === level ? "selected" : ""}>Lv.${String(level).padStart(2, "0")}</option>`;
      }).join("");
      return `<div class="student-range-row" data-pupil="${e(student.id)}">
        <label><input type="checkbox" data-pupil-include ${choice.include ? "checked" : ""}> ${e(student.name)}</label>
        <select class="text-input" data-pupil-level aria-label="${e(student.name)} 보카코드 레벨" ${choice.include ? "" : "disabled"}>
          <option value="0">보카코드 없음</option>${levelOptions}
        </select>
        <details ${expanded.has(student.id) ? "open" : ""} ${plan.sameDay || group || !choice.include || !choice.level ? "hidden" : ""}>
          <summary class="vocabulary-summary">${selectedLabel(choice.days)}</summary>
          <div class="vocabulary-days" role="group" aria-label="${e(student.name)} DAY 선택"></div>
        </details>
        ${plan.sameDay && choice.include && choice.level ? `<span data-shared-label>공통 DAY · ${selectedLabel(plan.sharedDays)}</span>` : ""}
        ${!plan.sameDay && group && choice.level ? `<span data-group-label="${e(group.id)}">묶음 ${group.index + 1} · ${selectedLabel(group.days)}</span>` : ""}
        ${!plan.sameDay && grouping ? `<label data-group-member><input type="checkbox" data-pupil-group aria-label="${e(student.name)} DAY 묶기에 선택" ${pickedForGroup.has(student.id) ? "checked" : ""} ${choice.include ? "" : "disabled"}> 묶기</label>` : ""}
      </div>`;
    }).join("");
    renderShared();
    for (const detail of groupPanel.querySelectorAll("details[open]")) {
      const group = plan.groups.find((item) => item.id === detail.closest("[data-day-group]").dataset.dayGroup);
      const limit = sharedLimit(plan, group.members);
      refreshDayButtons(detail.querySelector(".vocabulary-days"), group.days, limit, Math.max(limit, ...group.days));
    }
    for (const detail of rows.querySelectorAll("details[open]:not([hidden])")) {
      const choice = choices.get(detail.closest("[data-pupil]").dataset.pupil);
      refreshDayButtons(detail.querySelector(".vocabulary-days"), choice.days, getVocabularyDayCount(choice.level));
    }
    enforceInputReadOnly();
  }

  function activateClass(classId) {
    const previous = card._studentPlan;
    const classInfo = connection.roster.classes.find((item) => item.id === classId);
    if (!classInfo) return;
    const students = connection.roster.students.filter((student) => student.classIds.includes(classId));
    if (students.length > 300) throw new Error("한 반에 연결할 수 있는 학생은 최대 300명입니다.");
    const saved = new Map((previous?.classId === classId ? previous.students : []).map((student) => [student.id, student]));
    const ids = new Set(students.map((student) => student.id));
    if (previous?.classId !== classId) {
      grouping = false;
      pickedForGroup.clear();
    }
    card._studentPlan = {
      classId,
      sameDay: previous?.classId === classId && previous.sameDay,
      sharedDays: previous?.classId === classId ? [...previous.sharedDays] : [],
      students: students.map((student) => saved.get(student.id) || { id: student.id, include: true, level: 0, days: [] }),
      groups: previous?.classId === classId
        ? previous.groups.map((group) => ({ ...group, members: group.members.filter((id) => ids.has(id)) })).filter((group) => group.members.length >= 2)
        : [],
    };
    card._studentLinkContext = { ...connection, students, classInfo };
    card.dataset.classId = classId;
    find(".class-name-input").value = classInfo.name;
    status.textContent = `${classInfo.name} · 학생 ${students.length}명. 이름 옆 체크로 응시 학생을 고를 수 있습니다.`;
    renderRows();
    onChange();
  }

  async function connect() {
    if (busy) return;
    busy = true;
    status.textContent = "CODE LAB 반과 학생을 불러오는 중";
    linkButton.disabled = true;
    try {
      const api = await loadFirebaseServices();
      const auth = api?.auth;
      const user = auth?.currentUser || (auth ? await waitForAuthUser((next, error) => api.onAuthStateChanged(auth, next, error)) : null);
      if (!user) throw new Error("CODE LAB에 로그인한 뒤 다시 연결해 주세요. 로컬 테스트에서는 테스트 강사 계정을 사용하세요.");
      const profile = (await api.getDocFromServer(api.doc(api.db, "users", user.uid))).data();
      if (profile?.role !== "admin" || profile.loginDisabled || profile.passwordResetRequired) {
        throw new Error("CODE LAB 강사 또는 전체 관리자 계정에서 시험 범위를 지정할 수 있습니다.");
      }
      const store = createWorkbookStore(api, user, profile);
      const roster = await store.roster();
      if (!card.isConnected || auth.currentUser?.uid !== user.uid) return;
      connection = { auth, store, roster };
      classPicker.replaceChildren(new Option("반을 선택해 주세요", ""), ...roster.classes.map((item) => new Option(item.name, item.id)));
      const match = roster.classes.find((item) => item.id === (card._studentPlan?.classId || card.dataset.classId) ||
        item.name === find(".class-name-input").value.trim());
      const preferred = match || (roster.classes.length === 1 && !card._studentPlan ? roster.classes[0] : null);
      if (preferred) {
        classPicker.value = preferred.id;
        activateClass(preferred.id);
      } else {
        status.textContent = roster.classes.length ? "담당 반을 선택해 주세요." : "CODE LAB 계정에 배정된 반이 없습니다.";
      }
    } catch (error) {
      if (!card.isConnected) return;
      status.textContent = error?.code === "permission-denied" ? "CODE LAB 반 명단을 읽을 권한을 확인해 주세요." : error.message;
      renderRows();
    } finally {
      busy = false;
      linkButton.disabled = false;
      enforceInputReadOnly();
    }
  }

  linkButton.addEventListener("click", () => {
    if (state.isGenerating || busy) return;
    if (panel.hidden) {
      openPanel(true);
      void connect();
    } else if (!connection) {
      void connect();
    } else {
      openPanel(false);
    }
  });
  classPicker.addEventListener("change", () => {
    try {
      if (classPicker.value) activateClass(classPicker.value);
      else classPicker.value = card._studentPlan?.classId || "";
    } catch (error) {
      status.textContent = error.message;
    }
  });
  unlink.addEventListener("click", () => {
    card._studentPlan = null;
    card._studentLinkContext = null;
    card.dataset.classId = "";
    classPicker.value = "";
    status.textContent = "반 연동을 해제했습니다.";
    renderRows();
    onChange();
    openPanel(false);
  });
  shareButton.addEventListener("click", () => {
    const plan = card._studentPlan;
    plan.sameDay = !plan.sameDay;
    grouping = false;
    pickedForGroup.clear();
    renderRows();
    onChange();
  });
  groupButton.addEventListener("click", () => {
    const plan = card._studentPlan;
    if (!grouping) {
      grouping = true;
      renderRows();
      status.textContent = "같은 DAY를 사용할 학생을 고른 뒤 선택 학생 묶기를 누르세요.";
      return;
    }
    const selected = plan.students.filter((student) => student.include && pickedForGroup.has(student.id));
    if (selected.length < 2) {
      status.textContent = "이름 옆의 묶기를 두 명 이상 체크한 뒤 DAY 묶음을 눌러 주세요.";
      return;
    }
    const members = selected.map((student) => student.id);
    const days = getGroupedStudentDays(plan, selected[0]);
    const sameSelection = selected.every((student) => getGroupedStudentDays(plan, student).join(",") === days.join(","));
    const group = { id: crypto.randomUUID(), members, days: sameSelection ? [...days] : [] };
    plan.groups = plan.groups
      .map((existing) => ({ ...existing, members: existing.members.filter((id) => !pickedForGroup.has(id)) }))
      .filter((existing) => existing.members.length >= 2);
    plan.groups.push(group);
    grouping = false;
    pickedForGroup.clear();
    renderRows();
    const details = groupPanel.lastElementChild.querySelector("details");
    details.open = true;
    details.querySelector("summary").focus();
    status.textContent = `${members.length}명을 묶었습니다. 묶음에서 공통 DAY 번호를 고르세요.`;
    onChange();
  });
  cancelGroup.addEventListener("click", () => {
    grouping = false;
    pickedForGroup.clear();
    renderRows();
    groupButton.focus();
  });
  panel.addEventListener("change", (event) => {
    const row = event.target.closest("[data-pupil]");
    if (!row) return;
    const plan = card._studentPlan.students.find((student) => student.id === row.dataset.pupil);
    if (event.target.matches("[data-pupil-group]")) {
      if (event.target.checked) pickedForGroup.add(plan.id);
      else pickedForGroup.delete(plan.id);
      return;
    }
    const levelChanged = event.target.matches("[data-pupil-level]");
    if (levelChanged) {
      plan.level = Number(event.target.value);
      plan.days = plan.days.filter((day) => day <= getVocabularyDayCount(plan.level));
    } else {
      plan.include = event.target.checked;
      if (!plan.include) pickedForGroup.delete(plan.id);
    }
    renderRows();
    const replaced = Array.from(rows.querySelectorAll("[data-pupil]")).find((item) => item.dataset.pupil === row.dataset.pupil);
    replaced?.querySelector(levelChanged ? "[data-pupil-level]" : "[data-pupil-include]").focus();
    onChange();
  });
  panel.addEventListener("toggle", (event) => {
    const details = event.target;
    if (!(details instanceof HTMLDetailsElement) || !details.open || details.hidden) return;
    const row = details.closest("[data-pupil]");
    const groupElement = details.closest("[data-day-group]");
    if (groupElement) {
      const plan = card._studentPlan;
      const group = plan.groups.find((item) => item.id === groupElement.dataset.dayGroup);
      const limit = sharedLimit(plan, group.members);
      refreshDayButtons(details.querySelector(".vocabulary-days"), group.days, limit, Math.max(limit, ...group.days));
    } else if (!row) {
      renderShared();
    } else {
      const plan = card._studentPlan.students.find((student) => student.id === row.dataset.pupil);
      refreshDayButtons(details.querySelector(".vocabulary-days"), plan.days, getVocabularyDayCount(plan.level));
    }
  }, true);
  panel.addEventListener("click", (event) => {
    const remove = event.target.closest("[data-remove-group]");
    if (remove) {
      const plan = card._studentPlan;
      const id = remove.closest("[data-day-group]").dataset.dayGroup;
      plan.groups = plan.groups.filter((group) => group.id !== id);
      renderRows();
      groupButton.focus();
      status.textContent = "묶음을 해제했습니다. 학생별 DAY 선택이 다시 적용됩니다.";
      onChange();
      return;
    }
    const button = event.target.closest("[data-student-day]");
    if (!button || state.isGenerating || !state.inputEditable) return;
    const day = Number(button.dataset.studentDay);
    const row = button.closest("[data-pupil]");
    const linkPlan = card._studentPlan;
    const groupElement = button.closest("[data-day-group]");
    const group = groupElement && linkPlan.groups.find((item) => item.id === groupElement.dataset.dayGroup);
    const days = row ? linkPlan.students.find((student) => student.id === row.dataset.pupil).days : group ? group.days : linkPlan.sharedDays;
    const existing = days.indexOf(day);
    if (existing >= 0) days.splice(existing, 1);
    else days.push(day);
    days.sort((a, b) => a - b);
    button.setAttribute("aria-pressed", String(existing < 0));
    button.closest("details").querySelector("summary").textContent = `${row ? "" : group ? "묶음 DAY · " : "공통 DAY · "}${selectedLabel(days)}`;
    if (group) {
      if (day > sharedLimit(linkPlan, group.members)) button.disabled = true;
      const labelNumber = linkPlan.groups.indexOf(group) + 1;
      for (const label of rows.querySelectorAll("[data-group-label]")) {
        if (label.dataset.groupLabel === group.id) label.textContent = `묶음 ${labelNumber} · ${selectedLabel(days)}`;
      }
    } else if (!row) {
      if (day > sharedLimit(linkPlan)) button.disabled = true;
      for (const label of rows.querySelectorAll("[data-shared-label]")) label.textContent = `공통 DAY · ${selectedLabel(days)}`;
    }
    onChange();
  });

  register.addEventListener("click", async () => {
    if (busy || state.isGenerating) return;
    const context = card._studentLinkContext;
    const students = getLinkedClassStudents(card);
    if (!students) { status.textContent = "CODE LAB 반을 다시 연결해 주세요."; return; }
    const classData = {
      className: context.classInfo.name, quizMode: getClassCardQuizMode(card),
      rawText: find(".paste-area").value, studentPlan: card._studentPlan,
    };
    const settings = getSettings();
    const date = getSelectedOutputDateFolderName();
    if (getQuestionCountError()) {
      status.textContent = "문항 수를 확인해 주세요.";
      return;
    }
    busy = true;
    setGenerating(true);
    try {
      const updated = await context.store.roster();
      const liveIds = new Set(updated.students.filter((student) => student.classIds.includes(classData.studentPlan.classId)).map((student) => student.id));
      if (!students.every((student) => liveIds.has(student.id)) || !getLinkedClassStudents(card)) {
        throw new Error("CODE LAB 반 명단이 바뀌었습니다. 반을 다시 연결해 주세요.");
      }
      const groups = groupStudentExams(classData, students, settings, date);
      const signature = JSON.stringify([groups, classData.rawText]);
      if (batch?.signature !== signature) {
        batch = {
          signature,
          jobs: groups.map(({ exam, scope }) => ({
            exam, version: buildWorkbookVersion(scope, classData.rawText, exam), id: crypto.randomUUID(), saved: false,
          })),
        };
      }
      for (const task of batch.jobs) {
        if (task.saved) continue;
        status.textContent = `학생별 시험 등록 중 · ${batch.jobs.filter((job) => job.saved).length}/${batch.jobs.length}개 완료`;
        await context.store.saveExam(task.exam, task.version, task.id);
        task.saved = true;
      }
      const count = groups.reduce((sum, group) => sum + group.exam.students.length, 0);
      status.textContent = `${date} 시험지 보관함에 학생 ${count}명의 시험 ${groups.length}개를 등록했습니다.`;
    } catch (error) {
      const saved = batch?.jobs.filter((job) => job.saved).length || 0;
      status.textContent = (saved ? `${saved}개 시험은 이미 보관함에 있습니다. ` : "") + (error.code === "permission-denied"
        ? "시험지 보관함에 등록할 권한이 없습니다." : error.message);
    } finally {
      setGenerating(false);
      busy = false;
    }
  });
  renderRows();
  if (savedPlan) {
    openPanel(true);
    void connect();
  }
}

function initializeWorkbook() {
  const get = (name) => document.getElementById(`workbook-${name}`);
  const panel = document.getElementById("workbook");
  const generator = document.querySelector(".page-shell");
  const status = get("status");
  const controls = get("controls");
  const list = get("list");
  const editor = get("editor");
  const form = get("form");
  const editorStatus = get("editor-status");
  const history = get("history");
  const date = get("date");
  const classPicker = get("class");
  const rangeEditor = get("range-editor");
  const rangeForm = get("range-form");
  const deleteDialog = get("delete-dialog");
  const deleteForm = get("delete-form");
  const tabs = [get("print-tab"), get("grade-tab")];
  let store, authListener, currentUid, drafts, roster, exams, scores;
  let rangeRows = [];
  let deleteCandidates = [];
  const gradeDrafts = new Map();
  const expandedClasses = new Set();
  let busy = false;
  let activeTab = 0;
  let archiveOnly = false;
  const applyArchiveOnlyMode = (locked) => {
    archiveOnly = Boolean(locked);
    const closeBtn = get("close");
    const openBtn = get("open");
    if (closeBtn) closeBtn.hidden = archiveOnly;
    if (openBtn) openBtn.hidden = archiveOnly;
    if (archiveOnly) {
      panel.hidden = false;
      generator.hidden = true;
    }
  };
  const e = escapeHtml;
  const button = (action, text, attr = "") =>
    `<button type="button" class="btn btn-ghost" data-action="${action}" ${attr}>${text}</button>`;
  const publishStatus = (message) => { status.textContent = message; };
  const labels = { pass: "통과", retest: "재시험" };
  const gradeLabel = (grade) => grade ? labels[grade.status] : "미응시";
  const recordFor = (exam, student) => scores.find((score) =>
    score.examId === exam.id && score.revision === activeWorkbookRevision(exam, student.id) && score.studentId === student.id
  );
  const draftKey = (exam, student, attempt) => JSON.stringify([exam.id, activeWorkbookRevision(exam, student.id), student.id, attempt]);
  const today = () => new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Seoul", year: "numeric", month: "2-digit", day: "2-digit" }).format();

  const setBusy = (value) => {
    busy = value;
    controls.disabled = value;
    get("close").disabled = value;
    get("save").disabled = value;
    for (const field of rangeForm.elements) field.disabled = value;
    for (const field of deleteForm.elements) field.disabled = value;
  };
  const run = async (task, message, target = status) => {
    if (busy) return;
    setBusy(true);
    target.textContent = message;
    try {
      await task();
    } catch (error) {
      console.error(error);
      target.textContent = error?.code === "permission-denied"
        ? "시험지 보관함 권한을 확인해 주세요. 연결된 관리자 계정과 배포된 보관함 규칙이 필요합니다."
        : error.message || "작업을 마치지 못했습니다. 다시 시도해 주세요.";
    } finally {
      setBusy(false);
    }
  };
  const reset = () => {
    store = currentUid = drafts = roster = exams = scores = undefined;
    list.replaceChildren();
    get("chart").replaceChildren();
    get("roster").replaceChildren();
    get("daily").replaceChildren();
    classPicker.replaceChildren();
    form.reset();
    gradeDrafts.clear();
    expandedClasses.clear();
    rangeEditor.close();
    rangeRows = [];
    deleteDialog.close();
    deleteCandidates = [];
    editor.close();
    history.close();
    controls.hidden = true;
    showTab(0);
  };
  const assertSession = () => {
    if (!store || currentUid !== store.uid || panel.hidden) throw new Error("CODE LAB 로그인 상태를 다시 확인해 주세요.");
  };
  const renderAttempt = (exam, student, record, attempt) => {
    const grade = record?.[attempt];
    const draft = gradeDrafts.get(draftKey(exam, student, attempt));
    const choice = draft?.choice ?? (grade?.manual ? grade.status : "");
    const index = attemptNumber(attempt) - 1;
    const label = `${index + 1}차`;
    return `<div class="workbook-grade" data-attempt="${attempt}">
      <label>${label} 정답 수 <input aria-label="${e(student.name)} ${label} 정답 수" type="number" min="0" max="${exam.questionCount}" value="${e(draft?.value ?? String(grade?.score ?? ""))}"></label>
      <label>결과 <select aria-label="${e(student.name)} ${label} 결과">
        <option value="">자동 판정</option>
        <option value="pass" ${choice === "pass" ? "selected" : ""}>통과</option>
        <option value="retest" ${choice === "retest" ? "selected" : ""}>재시험</option>
      </select></label>
      ${button("grade", "저장")}
      <span class="workbook-result" data-status="${grade?.status || ""}">${gradeLabel(grade)}</span>
    </div>`;
  };
  const visibleExams = () => exams.filter((exam) => !classPicker.value || exam.classId === classPicker.value);
  const classGroups = () => {
    const teachers = new Map();
    for (const exam of visibleExams()) {
      const owner = exam.createdBy || "";
      if (!teachers.has(owner)) teachers.set(owner, {
        name: exam.teacherName || roster.teachers.get(owner) || "강사 미기록",
        classes: new Map(),
      });
      const teacher = teachers.get(owner);
      if (exam.teacherName) teacher.name = exam.teacherName;
      if (!teacher.classes.has(exam.classId)) teacher.classes.set(exam.classId, {
        key: JSON.stringify([owner, exam.classId]), name: exam.className, exams: [],
      });
      teacher.classes.get(exam.classId).exams.push(exam);
    }
    return [...teachers.values()].sort((a, b) => a.name.localeCompare(b.name, "ko"));
  };
  const studentName = (exam, student) => `<div class="workbook-student-name">${e(student.name)}<span>${e(workbookStudentScope(exam, student.id) || "저장된 범위 확인")}</span></div>`;
  const renderPrintGroup = (group) => `
    <div class="workbook-table"><table>
      <thead><tr><th scope="col">학생 · 시험 범위</th><th scope="col">1차 출력 상태</th><th scope="col">학생별 자료</th></tr></thead>
      ${group.exams.map((exam) => `<tbody data-exam="${e(exam.id)}">${exam.students.map((student) => {
        const record = recordFor(exam, student);
        const next = nextWorkbookRetest(record);
        const retests = WORKBOOK_ATTEMPTS.slice(1).filter((attempt) => next === attempt || (record?.[attempt] && workbookAttemptOpen(record, attempt)));
        const printDate = record?.firstPrintedAt?.toDate?.();
        const printTime = printDate ? new Intl.DateTimeFormat("ko-KR", {
          timeZone: "Asia/Seoul", month: "numeric", day: "numeric", hour: "numeric", minute: "2-digit",
        }).format(printDate) : "";
        return `<tr data-student="${e(student.id)}">
          <th scope="row">${studentName(exam, student)}</th>
          <td>${printDate ? `<time datetime="${printDate.toISOString()}">출력 요청 · ${e(printTime)}</time>` : "출력 기록 없음"}</td>
          <td><details class="workbook-student-files">
            <summary>학생별 자료</summary>
            <div class="workbook-toolbar">
              ${button("print-one", "1차 인쇄", 'data-round="first"')}
              ${button("download-one", "1차 PDF", 'data-round="first"')}
              ${button("key-one", "1차 답지 PDF", 'data-round="first"')}
              ${store.canPublish ? button("delete-one", "이 시험 삭제") : ""}
            </div>
            ${retests.map((attempt) => `<div class="workbook-toolbar">
              ${button("print-one", `${attemptNumber(attempt)}차 인쇄`, `data-round="${attempt}"`)}
              ${button("download-one", `${attemptNumber(attempt)}차 PDF`, `data-round="${attempt}"`)}
              ${button("key-one", `${attemptNumber(attempt)}차 답지 PDF`, `data-round="${attempt}"`)}
            </div>`).join("")}
          </details></td>
        </tr>`;
      }).join("")}</tbody>`).join("")}
    </table></div>`;
  const renderGradeExam = (exam) => `
    <div class="workbook-table"><table>
      <caption>통과 기준 ${exam.passPercent}% · 점수는 맞힌 문항 수로 입력</caption>
      <thead><tr><th scope="col">학생</th><th scope="col">차수별 점수 및 결과</th><th scope="col">이력</th></tr></thead>
      <tbody>${exam.students.map((student) => {
        const record = recordFor(exam, student);
        const attempts = WORKBOOK_ATTEMPTS.filter((attempt) => workbookAttemptOpen(record, attempt));
        return `<tr data-student="${e(student.id)}">
          <th scope="row">${studentName(exam, student)}</th>
          <td>${attempts.map((attempt) => renderAttempt(exam, student, record, attempt)).join("")}</td>
          <td>${button("history", "점수 이력")}</td>
        </tr>`;
      }).join("")}</tbody>
    </table></div>`;
  const renderRows = () => {
    const printing = activeTab === 0;
    get("registration-options").hidden = !printing || !store.canPublish;
    const retestCount = exams.reduce((count, exam) => count + exam.students.filter((student) => nextWorkbookRetest(recordFor(exam, student))).length, 0);
    get("daily").innerHTML = printing && exams.length ? [
      button("daily-first", "선택 날짜 1차 전체 인쇄"),
      button("daily-retest", `선택 날짜 재시험 전체 인쇄 (${retestCount}명)`, retestCount ? "" : "disabled"),
      "<span class=\"field-help\">전체 인쇄는 선택 날짜에 볼 수 있는 모든 반을 포함합니다.</span>",
    ].join("") : "";
    const activeClass = document.activeElement?.closest("[data-print-class]");
    const focusClassKey = activeClass?.dataset.printClass;
    list.innerHTML = (printing ? classGroups().map((teacher) => `<section class="workbook-teacher">
      <h3>${e(teacher.name)}</h3>
      ${Array.from(teacher.classes.values(), (group) => {
        const classRetestCount = group.exams.reduce(
          (count, exam) => count + exam.students.filter((student) => nextWorkbookRetest(recordFor(exam, student))).length,
          0
        );
        return `<details class="workbook-exam" data-print-class="${e(group.key)}" ${expandedClasses.has(group.key) ? "open" : ""}>
        <summary><strong>${e(group.name)}</strong> <span>${new Set(group.exams.flatMap((exam) => exam.students.map((student) => student.id))).size}명</span></summary>
        <div class="workbook-toolbar">
          ${button("print-class-first", "이 반 1차 전체 인쇄")}
          ${button("print-class-retest", `이 반 재시험 전체 인쇄 (${classRetestCount}명)`, classRetestCount ? "" : "disabled")}
          ${store.canPublish ? `${button("revise-class", "범위 수정")}${button("delete-class", "시험 삭제")}` : ""}
        </div>
        ${renderPrintGroup(group)}
      </details>`;
      }).join("")}
    </section>`).join("") : visibleExams().map((exam) => `<details class="workbook-exam" data-exam="${e(exam.id)}" open>
      <summary><strong>${e(exam.className)} · ${e(compactWorkbookScopeLabel(exam.title))}</strong><span>${exam.students.length}명 · ${exam.questionCount}문항</span></summary>
      ${renderGradeExam(exam)}
    </details>`).join("")) || "<p>이 날짜에 등록된 시험이 없습니다.</p>";
    if (focusClassKey) [...list.querySelectorAll("[data-print-class]")].find((item) => item.dataset.printClass === focusClassKey)?.querySelector("summary").focus();
  };
  function showTab(index, focus = false) {
    activeTab = index;
    tabs.forEach((tab, position) => {
      tab.setAttribute("aria-selected", String(index === position));
      tab.tabIndex = index === position ? 0 : -1;
    });
    get("view").setAttribute("aria-labelledby", tabs[index].id);
    if (exams) renderRows();
    if (focus) tabs[index].focus();
  }
  tabs.forEach((tab, index) => {
    tab.addEventListener("click", () => showTab(index));
    tab.addEventListener("keydown", (event) => {
      const targets = { ArrowLeft: 1 - index, ArrowRight: 1 - index, Home: 0, End: 1 };
      if (!Object.hasOwn(targets, event.key)) return;
      event.preventDefault();
      showTab(targets[event.key], true);
    });
  });
  const loadDay = async () => {
    assertSession();
    if (!isValidDateFolderName(date.value)) throw new Error("시험 날짜를 선택해 주세요.");
    const loaded = await store.day(date.value, "", roster.classes);
    assertSession();
    ({ exams, scores } = loaded);
    renderRows();
    publishStatus(`${date.value} · 시험 ${exams.length}개`);
  };
  const opening = async () => {
    panel.hidden = false;
    generator.hidden = true;
    get("open").setAttribute("aria-expanded", "true");
    get("heading").focus();
    await run(async () => {
      const api = await loadFirebaseServices();
      const user = api?.auth.currentUser || (api ? await waitForAuthUser((next, error) => api.onAuthStateChanged(api.auth, next, error)) : null);
      if (!user) {
        get("login").hidden = false;
        publishStatus("CODE LAB 관리자 계정으로 로그인해 주세요.");
        return;
      }
      get("login").hidden = true;
      if (!api.getDocFromServer || !api.getDocsFromServer || !api.runTransaction) {
        throw new Error("현재 연결에서는 시험지 보관함을 사용할 수 없습니다.");
      }
      const profile = (await api.getDocFromServer(api.doc(api.db, "users", user.uid))).data();
      const authorized = profile?.role === "admin" || ["all", "assigned"].includes(profile?.wordLabAccess);
      if (!authorized || profile.loginDisabled || profile.passwordResetRequired) {
        throw new Error("활성 CODE LAB 관리자 또는 WORD LAB 조교 계정이 필요합니다.");
      }
      currentUid = user.uid;
      store = createWorkbookStore(api, user, profile);
      applyArchiveOnlyMode(!store.canPublish);
      authListener?.();
      authListener = api.onAuthStateChanged(api.auth, (session) => {
        if (session?.uid === currentUid) return;
        reset();
        applyArchiveOnlyMode(false);
        get("login").hidden = false;
        publishStatus("CODE LAB 계정이 바뀌었습니다. 보관함을 다시 열어 주세요.");
      });
      roster = await store.roster();
      assertSession();
      classPicker.replaceChildren(new Option("전체 반", ""), ...roster.classes.map((item) => new Option(item.name, item.id)));
      date.value ||= today();
      controls.hidden = false;
      await loadDay();
    }, "CODE LAB 반과 학생을 불러오는 중");
  };

  get("open").onclick = () => {
    if (state.isGenerating || busy || archiveOnly) return;
    if (panel.hidden) void opening();
    else get("close").click();
  };
  get("close").onclick = () => {
    if (archiveOnly) return;
    reset();
    authListener?.();
    authListener = null;
    panel.hidden = true;
    generator.hidden = false;
    get("open").setAttribute("aria-expanded", "false");
    get("open").focus();
  };
  classPicker.onchange = renderRows;
  date.onchange = () => run(async () => {
    expandedClasses.clear();
    exams = [];
    scores = [];
    renderRows();
    await loadDay();
  }, "시험 목록을 불러오는 중");
  get("refresh").onclick = () => run(loadDay, "시험 목록을 불러오는 중");

  const edit = () => {
    const classInfo = roster.classes.find((item) => item.id === classPicker.value);
    if (!classInfo) throw new Error("시험을 등록할 반을 먼저 선택해 주세요.");
    form.reset();
    editorStatus.textContent = "";
    get("editor-scope").textContent = `${classInfo.name} · ${date.value}`;
    captureActivePresetClassesFromDom();
    drafts = getActivePresetState().classes || [];
    get("draft").replaceChildren(new Option("직접 입력", ""), ...drafts.map((item, index) =>
      new Option(item.className || `반 카드 ${index+1}`, String(index))
    ));
    get("roster").innerHTML = roster.students.filter((student) => student.classIds.includes(classInfo.id))
      .map((student) => `<label><input type="checkbox" name="student" value="${e(student.id)}" checked> ${e(student.name)}</label>`).join("");
    get("select-all").textContent = "전원 해제";
    get("count").value = getSettings().questionCount;
    editor.showModal();
  };
  get("new").onclick = () => run(() => edit(), "");
  get("cancel").onclick = () => { if (!busy) editor.close(); };
  editor.addEventListener("cancel", (event) => { if (busy) event.preventDefault(); });
  get("select-all").onclick = () => {
    const boxes = Array.from(form.querySelectorAll('[name="student"]'));
    const next = !boxes.every((box) => box.checked);
    boxes.forEach((box) => { box.checked = next; });
    get("select-all").textContent = next ? "전원 해제" : "전원 선택";
  };
  get("draft").onchange = () => {
    if (!get("draft").value) return;
    const item = drafts[Number(get("draft").value)];
    const selected = item.vocabulary ? [item.vocabulary, ...(item.additionalVocabulary || [])] : [];
    get("range").value = formatCompactVocabularyRange(selected);
    get("pasted").value = !selected.length || item.includePasted ? item.rawText : "";
    get("direction").value = item.quizMode;
    get("meaning").value = getSettings().meaningMode;
  };
  form.onsubmit = (event) => {
    event.preventDefault();
    void run(async () => {
      assertSession();
      if (!isValidDateFolderName(date.value)) throw new Error("시험 날짜를 선택해 주세요.");
      const title = get("title").value.trim();
      const classInfo = roster.classes.find((item) => item.id === classPicker.value);
      const selected = new Set(new FormData(form).getAll("student"));
      const students = classInfo ? roster.students.filter((student) =>
        selected.has(student.id) && student.classIds.includes(classInfo.id)
      ).map(({ id, name }) => ({ id, name })) : [];
      const exam = {
        title, classId: classInfo?.id, className: classInfo?.name, date: date.value, students,
        questionCount: Number(get("count").value), passPercent: WORKBOOK_PASS_PERCENT,
        quizMode: get("direction").value, meaningMode: get("meaning").value,
      };
      if (!exam.title || !exam.students.length) throw new Error("시험 이름과 응시 학생을 입력해 주세요.");
      if (!Number.isInteger(exam.questionCount) || exam.questionCount < 5 || exam.questionCount > 100) {
        throw new Error("문항 수를 확인해 주세요.");
      }
      const version = buildWorkbookVersion(get("range").value.trim(), get("pasted").value, exam);
      await store.saveExam(exam, version);
      assertSession();
      editor.close();
      await loadDay();
    }, "시험 범위를 저장하는 중", editorStatus);
  };

  function rangeGroupMaxDay(group) {
    if (group.level === "keep") {
      return Math.min(60, ...group.members.map((member) => getVocabularyDayCount(Number(member.originalLevel))));
    }
    const level = Number(group.level);
    return level ? getVocabularyDayCount(level) : 0;
  }

  function renderRangeDays(node, group) {
    const maxDay = rangeGroupMaxDay(group);
    const picker = node.querySelector("details");
    picker.hidden = !maxDay;
    picker.querySelector("summary").textContent = group.days.length
      ? `출제 DAY · ${formatCompactDays(group.days)}`
      : "출제 DAY 선택";
    const days = picker.querySelector(".vocabulary-days");
    if (picker.open && maxDay) {
      days.innerHTML = workbookDayButtons(group.days, maxDay, Math.max(maxDay, ...group.days));
    }
  }

  function renderRangeEditorRows() {
    const container = get("range-students");
    container.innerHTML = rangeRows.map((group, index) => {
      const names = group.members.map((member) => member.student.name).join(", ");
      const countText = group.members.length > 1 ? ` (${group.members.length}명)` : "";
      const summaryScope = group.members.length === 1
        ? workbookStudentScope(group.members[0].exam, group.members[0].student.id) || "저장된 범위 확인"
        : group.mixedLevels
          ? `${group.days.length ? `공통 DAY ${formatCompactDays(group.days)} · ` : ""}${group.members.map((member) => `${member.student.name} Lv.${String(member.originalLevel).padStart(2, "0")}`).join(", ")}`
          : workbookStudentScope(group.members[0].exam, group.members[0].student.id) || "저장된 범위 확인";
      const labelSubject = group.members.length === 1 ? group.members[0].student.name : `${names} 묶음`;
      const keepLevelsLabel = group.mixedLevels
        ? `학생별 레벨 유지 (${Array.from(new Set(group.members.map((member) => `Lv.${String(member.originalLevel).padStart(2, "0")}`))).sort().join(", ")})`
        : "";
      return `
      <div class="workbook-range-row" data-range-student="${index}">
        <div class="workbook-range-head">
          <div class="workbook-student-name">${e(names)}${e(countText)}<span>${e(summaryScope)}</span></div>
          ${group.members.length > 1 ? `<button type="button" class="btn btn-ghost workbook-range-split" data-range-split="${index}">개별 수정</button>` : ""}
        </div>
        <label class="field-block">보카코드 레벨 <select class="text-input" aria-label="${e(labelSubject)} 보카코드 레벨">
          ${group.mixedLevels ? `<option value="keep" ${group.level === "keep" ? "selected" : ""}>${e(keepLevelsLabel)}</option>` : ""}
          ${group.hasExisting ? `<option value="existing" ${group.level === "existing" ? "selected" : ""}>기존 복합 범위 유지</option>` : ""}
          <option value="0" ${group.level === "0" ? "selected" : ""}>보카코드 없이 출제</option>
          ${Array.from({ length: 6 }, (_, i) => `<option value="${i + 1}" ${group.level === String(i + 1) ? "selected" : ""}>보카코드II Lv.0${i + 1}</option>`).join("")}
        </select></label>
        <details><summary>출제 DAY 선택</summary><div class="vocabulary-days"></div></details>
      </div>`;
    }).join("");
    for (const node of container.children) renderRangeDays(node, rangeRows[Number(node.dataset.rangeStudent)]);
  }

  function buildRangeGroups(memberRows) {
    const groups = new Map();
    for (const member of memberRows) {
      let key;
      if (member.originalLevel === "existing") {
        const sortedScope = parseWorkbookDays(member.version.scope)
          .map(({ level, day }) => `${level}:${day}`).sort().join(",");
        key = JSON.stringify(["existing", sortedScope, member.version.rawText.trim()]);
      } else if (member.originalLevel === "0") {
        key = JSON.stringify(["none", member.version.rawText.trim()]);
      } else {
        key = JSON.stringify(["days", member.originalDays.join(","), member.version.rawText.trim()]);
      }
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(member);
    }
    return Array.from(groups.values()).map((members) => {
      const levels = new Set(members.map((member) => member.originalLevel));
      const mixedLevels = levels.size > 1;
      const hasExisting = members[0].originalLevel === "existing";
      return {
        members,
        mixedLevels,
        hasExisting,
        level: mixedLevels ? "keep" : members[0].originalLevel,
        days: [...members[0].originalDays],
        changed: false,
      };
    });
  }

  async function editClass(group) {
    const versions = new Map();
    const rows = await Promise.all(group.exams.flatMap((exam) => exam.students.map(async (student) => {
      const revision = activeWorkbookRevision(exam, student.id);
      const key = JSON.stringify([exam.id, revision]);
      if (!versions.has(key)) versions.set(key, store.getVersion(exam, revision));
      const version = await versions.get(key);
      const selected = parseWorkbookDays(version.scope);
      const levels = new Set(selected.map((item) => item.level));
      const originalLevel = levels.size > 1 ? "existing" : String(selected[0]?.level || 0);
      const originalDays = levels.size === 1 ? selected.map((item) => item.day).sort((a, b) => a - b) : [];
      return { exam, student, version, originalLevel, originalDays };
    })));
    assertSession();
    rows.sort((a, b) => a.student.name.localeCompare(b.student.name, "ko"));
    rangeRows = buildRangeGroups(rows);
    rangeForm.reset();
    get("range-class").textContent = `${group.name} · ${date.value}`;
    get("range-status").textContent = "";
    get("range-common-label").hidden = true;
    renderRangeEditorRows();
    rangeEditor.showModal();
  }

  get("range-common").onchange = () => { get("range-common-label").hidden = !get("range-common").checked; };
  get("range-students").onchange = (event) => {
    const node = event.target.closest("[data-range-student]");
    const group = rangeRows[Number(node.dataset.rangeStudent)];
    group.level = event.target.value;
    group.changed = true;
    const maxDay = rangeGroupMaxDay(group);
    group.days = maxDay ? group.days.filter((day) => day <= maxDay) : [];
    renderRangeDays(node, group);
  };
  get("range-students").addEventListener("toggle", (event) => {
    if (!event.target.open) return;
    const node = event.target.closest("[data-range-student]");
    renderRangeDays(node, rangeRows[Number(node.dataset.rangeStudent)]);
  }, true);
  get("range-students").onclick = (event) => {
    const splitButton = event.target.closest("[data-range-split]");
    if (splitButton && !busy) {
      const index = Number(splitButton.dataset.rangeSplit);
      const group = rangeRows[index];
      const expanded = group.members.map((member) => {
        const level = group.level === "keep" ? member.originalLevel : group.level;
        const maxDay = Number(level) ? getVocabularyDayCount(Number(level)) : 0;
        const days = group.changed
          ? (maxDay ? group.days.filter((day) => day <= maxDay) : [])
          : [...member.originalDays];
        return {
          members: [member],
          mixedLevels: false,
          hasExisting: member.originalLevel === "existing",
          level,
          days,
          changed: group.changed,
        };
      });
      rangeRows.splice(index, 1, ...expanded);
      renderRangeEditorRows();
      get("range-students").querySelector(`[data-range-student="${index}"] select`)?.focus();
      return;
    }
    const button = event.target.closest("[data-student-day]");
    if (!button || busy) return;
    const node = button.closest("[data-range-student]");
    const group = rangeRows[Number(node.dataset.rangeStudent)];
    const day = Number(button.dataset.studentDay);
    group.days = group.days.includes(day) ? group.days.filter((selected) => selected !== day) : [...group.days, day].sort((a, b) => a - b);
    group.changed = true;
    renderRangeDays(node, group);
    node.querySelector(`[data-student-day="${day}"]`).focus();
  };

  get("range-close").onclick = () => rangeEditor.close();
  rangeEditor.addEventListener("cancel", (event) => { if (busy) event.preventDefault(); });
  rangeEditor.addEventListener("close", () => { rangeRows = []; get("range-students").replaceChildren(); });

  function openDeleteDialog(group) {
    deleteCandidates = group.exams.flatMap((exam) => exam.students.map((student) => {
      const gradedCount = scores.filter((record) =>
        record.examId === exam.id && record.studentId === student.id && WORKBOOK_ATTEMPTS.some((attempt) => Boolean(record[attempt]))
      ).length;
      const scopeText = workbookStudentScope(exam, student.id) || compactWorkbookScopeLabel(exam.scopeLabel || exam.title);
      return { exam, student, gradedCount, scopeText };
    })).sort((a, b) => a.student.name.localeCompare(b.student.name, "ko") || a.scopeText.localeCompare(b.scopeText, "ko"));
    deleteForm.reset();
    get("delete-class").textContent = `${group.name} · ${date.value} (삭제할 학생 시험을 선택해 주세요)`;
    get("delete-status").textContent = "";
    get("delete-select-all").textContent = "전체 선택";
    get("delete-list").innerHTML = deleteCandidates.map(({ exam, student, gradedCount, scopeText }, index) => `
      <label class="workbook-delete-item" data-delete-exam="${e(exam.id)}" data-delete-student="${e(student.id)}">
        <input type="checkbox" name="delete-entry" value="${index}">
        <div class="workbook-delete-meta">
          <strong>${e(student.name)}</strong>
          <span>${e(scopeText)} · ${exam.questionCount}문항</span>
          ${gradedCount ? `<strong class="workbook-delete-warning">채점 기록 ${gradedCount}건 포함 (삭제 시 점수 이력도 삭제됨)</strong>` : ""}
        </div>
      </label>`).join("");
    deleteDialog.showModal();
  }

  get("delete-select-all").onclick = () => {
    const boxes = Array.from(deleteForm.querySelectorAll('[name="delete-entry"]'));
    const next = !boxes.every((box) => box.checked);
    boxes.forEach((box) => { box.checked = next; });
    get("delete-select-all").textContent = next ? "선택 해제" : "전체 선택";
  };
  get("delete-close").onclick = () => { if (!busy) deleteDialog.close(); };
  deleteDialog.addEventListener("cancel", (event) => { if (busy) event.preventDefault(); });
  deleteDialog.addEventListener("close", () => { deleteCandidates = []; get("delete-list").replaceChildren(); });
  deleteForm.onsubmit = (event) => {
    event.preventDefault();
    const indices = new FormData(deleteForm).getAll("delete-entry").map(Number);
    const selected = indices.map((index) => deleteCandidates[index]).filter(Boolean);
    if (!selected.length) {
      get("delete-status").textContent = "삭제할 학생 시험을 하나 이상 선택해 주세요.";
      return;
    }
    const totalGraded = selected.reduce((sum, item) => sum + item.gradedCount, 0);
    if (totalGraded && !window.confirm(`선택한 학생 시험에 채점 기록 ${totalGraded}건이 있습니다. 삭제하면 점수 이력도 함께 지워집니다. 계속 삭제할까요?`)) {
      return;
    }
    const byExam = new Map();
    for (const item of selected) {
      if (!byExam.has(item.exam.id)) byExam.set(item.exam.id, { exam: item.exam, studentIds: [] });
      byExam.get(item.exam.id).studentIds.push(item.student.id);
    }
    void run(async () => {
      assertSession();
      let deletedCount = 0;
      try {
        for (const { exam, studentIds } of byExam.values()) {
          assertSession();
          await store.removeStudentsFromExam(exam, studentIds);
          deletedCount += studentIds.length;
        }
      } catch (error) {
        if (!deletedCount) throw error;
        deleteDialog.close();
        await loadDay();
        publishStatus(`학생 시험 ${deletedCount}건을 삭제했습니다. 남은 항목은 다시 시도해 주세요.`);
        return;
      }
      deleteDialog.close();
      await loadDay();
      publishStatus(`보관함에서 학생 시험 ${deletedCount}건을 삭제했습니다.`);
    }, "보관함 시험을 삭제하는 중", get("delete-status"));
  };
  rangeForm.onsubmit = (event) => {
    event.preventDefault();
    void run(async () => {
      assertSession();
      const commonText = get("range-common").checked ? get("range-pasted").value : null;
      const batches = new Map();
      const sortedScope = (value) => parseWorkbookDays(value).map(({ level, day }) => level * 100 + day).sort((a, b) => a - b).join(",");
      for (const group of rangeRows) {
        for (const member of group.members) {
          const { student, exam, version } = member;
          const effectiveLevel = group.level === "keep" ? Number(member.originalLevel) : Number(group.level);
          const rawText = commonText ?? version.rawText;
          let scope = version.scope;
          if (group.changed && group.level !== "existing") {
            if (effectiveLevel && !group.days.length) throw new Error(`${student.name} 학생의 출제 DAY를 선택해 주세요.`);
            if (effectiveLevel && group.days.some((day) => day > getVocabularyDayCount(effectiveLevel))) {
              throw new Error(`${student.name} 학생의 보카코드 레벨에서 선택할 수 없는 DAY가 포함되어 있습니다.`);
            }
            scope = effectiveLevel ? formatCompactVocabularyRange(group.days.map((day) => ({ level: effectiveLevel, day }))) : "";
          }
          if (sortedScope(scope) === sortedScope(version.scope) && rawText.trim() === version.rawText.trim()) continue;
          const key = JSON.stringify([scope, rawText]);
          if (!batches.has(exam.id)) batches.set(exam.id, { exam, revisions: new Map() });
          const { revisions } = batches.get(exam.id);
          if (!revisions.has(key)) {
            try {
              revisions.set(key, { studentIds: [], version: buildWorkbookVersion(scope, rawText, exam) });
            } catch (error) {
              throw new Error(`${student.name} · ${error.message}`);
            }
          }
          revisions.get(key).studentIds.push(student.id);
        }
      }
      if (!batches.size) {
        get("range-status").textContent = "변경된 범위가 없습니다.";
        return;
      }
      let saved = 0;
      try {
        for (const { exam, revisions } of batches.values()) {
          assertSession();
          await store.reviseStudents(exam, [...revisions.values()]);
          saved += [...revisions.values()].reduce((sum, item) => sum + item.studentIds.length, 0);
        }
      } catch (error) {
        if (!saved) throw error;
        rangeEditor.close();
        await loadDay();
        publishStatus(`${saved}건 저장했습니다. 나머지 범위는 다시 열어 수정해 주세요.`);
        return;
      }
      rangeEditor.close();
      await loadDay();
      publishStatus(`학생 시험 ${saved}건의 범위를 수정했습니다.`);
    }, "학생별 범위를 저장하는 중", get("range-status"));
  };

  const outputPdf = async (jobs, title, printWindow) => {
    assertSession();
    if (!checkPdfLibraries()) throw new Error("PDF 라이브러리를 불러오지 못했습니다.");
    const pdf = new window.jspdf.jsPDF({ orientation: "portrait", unit: "mm", format: "a4", compress: true });
    pdf.setProperties({ title });
    let hasPage = false;
    const copies = jobs.reduce((sum, job) => sum + job.students.length, 0);
    let completed = 0;
    try {
      for (const job of jobs) {
        assertSession();
        const version = await store.getVersion(job.exam, job.revision);
        assertSession();
        const items = job.study ? version.words : workbookQuestionOrder(version, job.attempt).map((position) => version.words[position]);
        for (const student of job.students) {
          assertSession();
          publishStatus(`PDF 생성 중 · ${completed}/${copies}부 완료`);
          const pagesBefore = hasPage ? pdf.getNumberOfPages() : 0;
          await appendPrintablePages(pdf, buildPrintablePages({
            className: job.exam.className, sessionNumber: attemptNumber(job.attempt),
            items, quizMode: job.study ? "word-to-meaning" : job.exam.quizMode,
            meaningMode: job.study ? "single" : job.exam.meaningMode,
            dateLabel: job.exam.date.replaceAll("-", "."), vocabularyLabel: "워크북",
            editionLabel: `버전 ${job.revision}`,
            answerKey: Boolean(job.key || job.study), studyList: job.study, studentName: student.name,
          }), hasPage);
          const addedPages = pdf.getNumberOfPages() - pagesBefore;
          hasPage = true;
          completed++;
          if (needsDuplexBlankPage(addedPages, completed, copies)) {
            pdf.addPage("a4", "portrait");
          }
        }
      }
      assertSession();
      if (!hasPage) throw new Error("출력할 시험지가 없습니다.");
      if (printWindow) {
        if (printWindow.closed) throw new Error("PDF가 준비되기 전에 인쇄 창이 닫혔습니다.");
        pdf.autoPrint();
        const link = URL.createObjectURL(pdf.output("blob"));
        printWindow.location.replace(link);
        const release = setInterval(() => {
          if (printWindow.closed) {
            clearInterval(release);
            URL.revokeObjectURL(link);
          }
        }, 1000);
        const firstCopies = jobs.filter((job) => job.attempt === "first" && !job.study && !job.key)
          .flatMap((job) => job.students.filter((student) => !recordFor(job.exam, student)?.firstPrintedAt)
            .map((student) => ({ exam: job.exam, student })));
        if (firstCopies.length) {
          let failures = 0;
          for (let start = 0; start < firstCopies.length; start += 10) {
            const result = await Promise.allSettled(firstCopies.slice(start, start + 10).map(({ exam, student }) =>
              store.markFirstPrinted(exam, student)));
            failures += result.filter((item) => item.status === "rejected").length;
            if (!store || panel.hidden) return;
          }
          try {
            await loadDay();
          } catch (error) {
            console.error(error);
            if (!store || panel.hidden) return;
            publishStatus("PDF 준비 완료 · 출력 상태를 보려면 새로고침해 주세요.");
            return;
          }
          if (failures) {
            publishStatus(`PDF 준비 완료 · ${failures}건의 출력 요청 기록을 저장하지 못했습니다.`);
            return;
          }
        }
      } else {
        downloadFile(pdf.output("blob"), `${sanitizeFilePart(title)}.pdf`);
      }
      publishStatus("PDF 준비 완료");
    } finally {
      elements.renderStage.innerHTML = "";
    }
  };
  const startOutput = (jobs, title, print) => {
    if (busy || !jobs.length) return;
    const printWindow = print ? window.open("", "_blank") : null;
    if (print && !printWindow) {
      publishStatus("인쇄 창을 열 수 없습니다. 이 사이트의 팝업을 허용해 주세요.");
      return;
    }
    if (printWindow) {
      printWindow.opener = null;
      printWindow.document.body.textContent = "인쇄할 PDF를 만드는 중입니다.";
    }
    void run(async () => {
      try {
        await outputPdf(jobs, title, printWindow);
      } catch (error) {
        printWindow?.close();
        throw error;
      }
    }, "PDF를 만드는 중");
  };
  const job = (exam, revision, attempt, students, extra) => ({ exam, revision, attempt, students, ...extra });

  const buildBatchPrintJobs = (targetExams, retestOnly) => targetExams.flatMap((exam) => {
    const batches = new Map();
    for (const student of exam.students) {
      const attempt = retestOnly ? nextWorkbookRetest(recordFor(exam, student)) : "first";
      if (!attempt) continue;
      const revision = activeWorkbookRevision(exam, student.id);
      const key = `${revision}:${attempt}`;
      if (!batches.has(key)) batches.set(key, job(exam, revision, attempt, []));
      batches.get(key).students.push(student);
    }
    return [...batches.values()];
  });

  get("daily").onclick = (event) => {
    const action = event.target.closest("button")?.dataset.action;
    if (!action) return;
    const retestOnly = action === "daily-retest";
    const jobs = buildBatchPrintJobs(exams, retestOnly);
    startOutput(jobs, `${date.value} ${retestOnly ? "재시험" : "1차"} 단어 시험`, true);
  };
  get("history-close").onclick = () => history.close();
  list.addEventListener("toggle", (event) => {
    const key = event.target.dataset?.printClass;
    if (!key || !list.contains(event.target)) return;
    if (event.target.open) expandedClasses.add(key);
    else expandedClasses.delete(key);
  }, true);
  list.oninput = (event) => {
    const cell = event.target.closest("[data-attempt]");
    if (!cell) return;
    const exam = exams.find((item) => item.id === cell.closest("[data-exam]").dataset.exam);
    const student = exam.students.find((item) => item.id === cell.closest("[data-student]").dataset.student);
    gradeDrafts.set(draftKey(exam, student, cell.dataset.attempt), {
      value: cell.querySelector("input").value,
      choice: cell.querySelector("select").value,
    });
  };
  list.onclick = (event) => {
    const trigger = event.target.closest("button");
    const action = trigger?.dataset.action;
    if (!action || busy) return;
    if (action === "print-class-first" || action === "print-class-retest") {
      const key = trigger.closest("[data-print-class]").dataset.printClass;
      const group = classGroups().flatMap((teacher) => [...teacher.classes.values()]).find((entry) => entry.key === key);
      if (!group) return;
      const retestOnly = action === "print-class-retest";
      const jobs = buildBatchPrintJobs(group.exams, retestOnly);
      startOutput(jobs, `${date.value} ${group.name} ${retestOnly ? "재시험" : "1차"} 단어 시험`, true);
      return;
    }
    if (action === "revise-class") {
      const key = trigger.closest("[data-print-class]").dataset.printClass;
      const group = classGroups().flatMap((teacher) => [...teacher.classes.values()]).find((entry) => entry.key === key);
      void run(async () => {
        await editClass(group);
        publishStatus(`${date.value} · 시험 ${exams.length}개`);
      }, "기존 시험 범위를 불러오는 중");
      return;
    }
    if (action === "delete-class") {
      const key = trigger.closest("[data-print-class]").dataset.printClass;
      const group = classGroups().flatMap((teacher) => [...teacher.classes.values()]).find((entry) => entry.key === key);
      if (group) openDeleteDialog(group);
      return;
    }
    const examCard = trigger.closest("[data-exam]");
    const exam = exams.find((item) => item.id === examCard.dataset.exam);
    const student = exam.students.find((item) => item.id === trigger.closest("[data-student]").dataset.student);
    if (action === "delete-one") {
      const scopeText = workbookStudentScope(exam, student.id) || compactWorkbookScopeLabel(exam.scopeLabel || exam.title);
      const gradedCount = scores.filter((record) =>
        record.examId === exam.id && record.studentId === student.id && WORKBOOK_ATTEMPTS.some((attempt) => Boolean(record[attempt]))
      ).length;
      const warning = gradedCount ? `\n(채점 기록 ${gradedCount}건도 함께 삭제됩니다.)` : "";
      if (!window.confirm(`${student.name} 학생의 "${scopeText}" 시험을 보관함에서 삭제할까요?${warning}`)) return;
      void run(async () => {
        assertSession();
        await store.removeStudentsFromExam(exam, [student.id]);
        await loadDay();
        publishStatus(`${student.name} 학생의 시험을 보관함에서 삭제했습니다.`);
      }, "학생 시험을 삭제하는 중");
      return;
    }
    if (action === "grade") {
      const cell = trigger.closest("[data-attempt]");
      const attempt = cell.dataset.attempt;
      const record = recordFor(exam, student);
      void run(async () => {
        await store.saveGrade(exam, student, workbookGrade(cell.querySelector("input").value, cell.querySelector("select").value, exam), attempt, record?.[attempt]);
        gradeDrafts.delete(draftKey(exam, student, attempt));
        await loadDay();
      }, "점수를 저장하는 중");
    } else if (action === "history") {
      void run(async () => {
        const records = await store.history(student.id, roster.classes);
        assertSession();
        get("history-heading").textContent = `${student.name} · 단어시험 이력`;
        const attempts = records.sort((a, b) => a.date.localeCompare(b.date) || a.revision-b.revision)
          .flatMap((record) => WORKBOOK_ATTEMPTS.filter((key) => record[key]).map((key) => ({ record, grade: record[key], key })));
        get("chart").innerHTML = attempts.map(({ record, grade, key }) => {
          const percent = grade.score === null ? null : Math.round(grade.score / record.maxScore * 100);
          const notes = [grade.manual ? "수동 판정" : "", workbookAttemptOpen(record, key) ? "" : "앞 차수 변경으로 비활성"]
            .filter(Boolean).join(" · ");
          return `<div class="workbook-chart-row">
            <span>${e(record.date)} · ${e(compactWorkbookScopeLabel(record.title))} · 버전 ${record.revision} · ${attemptNumber(key)}차</span>
            ${percent === null ? "" : `<meter min="0" max="100" value="${percent}" aria-label="점수 ${percent}%"></meter>`}
            <strong>${percent === null ? "점수 미입력" : `${grade.score}/${record.maxScore} (${percent}%)`} · ${gradeLabel(grade)}${notes ? ` · ${notes}` : ""}</strong>
          </div>`;
        }).join("") || "<p>기록된 점수가 없습니다.</p>";
        history.showModal();
        publishStatus("학생 이력을 불러왔습니다.");
      }, "학생 이력을 불러오는 중");
    } else {
      const attempt = trigger.dataset.round || "first";
      const key = action === "key-one";
      const revision = activeWorkbookRevision(exam, student.id);
      const material = `${attemptNumber(attempt)}차 ${key ? "답지" : "시험지"}`;
      const title = [exam.date, exam.className, compactWorkbookScopeLabel(exam.title), `v${revision}`, student.name, material].join("_");
      startOutput([job(exam, revision, attempt, [student], { key })], title, action === "print-one");

    }
  };

  const params = new URLSearchParams(window.location.search || "");
  if (params.get("mode") === "archive") {
    applyArchiveOnlyMode(true);
    void opening();
  } else if (typeof loadFirebaseServices === "function") {
    void (async () => {
      try {
        const api = await loadFirebaseServices();
        if (!api?.auth || !api.getDocFromServer) return;
        const user = api.auth.currentUser || await waitForAuthUser((next, error) => api.onAuthStateChanged(api.auth, next, error));
        if (!user || !panel.hidden) return;
        const profile = (await api.getDocFromServer(api.doc(api.db, "users", user.uid))).data();
        const isAssistantOnly = profile && profile.role !== "admin"
          && ["all", "assigned"].includes(profile.wordLabAccess)
          && !profile.loginDisabled && !profile.passwordResetRequired;
        if (isAssistantOnly) {
          applyArchiveOnlyMode(true);
          void opening();
        }
      } catch {
        // Ignore offline/unauthenticated startup check; regular generator remains usable.
      }
    })();
  }
}

document.addEventListener("DOMContentLoaded", initializeWorkbook);
