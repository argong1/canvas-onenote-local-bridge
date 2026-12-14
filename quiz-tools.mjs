// Student quiz-taking tools for Classic Quizzes, added on top of canvas-lms-mcp.
// Canvas has no student API for New Quizzes, so those are refused.
import { z } from 'zod';

export function registerQuizTools(server, { token, baseUrl, readOnly }) {
  const api = `${baseUrl.replace(/\/+$/, '')}/api/v1`;
  const tokens = new Map(); // quiz submission id -> validation_token

  async function call(method, path, body) {
    const res = await fetch(api + path, {
      method,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(body && { 'Content-Type': 'application/json' }),
      },
      body: body && JSON.stringify(body),
    });
    const text = await res.text();
    if (!res.ok) throw new Error(`Canvas ${method} ${path} failed (${res.status}): ${text.slice(0, 500)}`);
    return text ? JSON.parse(text) : {};
  }

  const quizPath = (c, q) => `/courses/${c}/quizzes/${q}`;

  async function currentSubmission(c, q) {
    try {
      return (await call('GET', `${quizPath(c, q)}/submission`)).quiz_submissions?.[0] ?? null;
    } catch (error) {
      if (error.message.includes('(404)')) return null;
      throw error;
    }
  }

  async function openAttempt(c, q) {
    const sub = await currentSubmission(c, q);
    if (!sub || sub.workflow_state !== 'untaken') {
      throw new Error('No attempt is in progress for this quiz. Use start_quiz_attempt first.');
    }
    const validation = sub.validation_token ?? tokens.get(String(sub.id));
    if (!validation) {
      throw new Error('Canvas did not return a validation token for this attempt. Finish it in the browser.');
    }
    return { sub, auth: { attempt: sub.attempt, validation_token: validation } };
  }

  async function questions(submissionId) {
    const data = await call('GET', `/quiz_submissions/${submissionId}/questions?include[]=quiz_question`);
    const full = new Map((data.quiz_questions ?? []).map((x) => [String(x.id), x]));
    return (data.quiz_submission_questions ?? []).map((entry) => {
      const x = { ...full.get(String(entry.id)), ...entry };
      // Allow-list of fields, so answer weights are never passed through.
      return {
        id: x.id,
        question_type: x.question_type,
        question_name: x.question_name,
        question_text: x.question_text,
        answers: x.answers?.map(({ id, text, html, blank_id }) => ({ id, text, html, blank_id })),
        matches: x.matches,
        saved_answer: x.answer ?? null,
      };
    });
  }

  const id = z.union([z.number().int().positive(), z.string().regex(/^[1-9]\d*$/)]);
  const ids = { course_id: id.describe('Canvas course ID'), quiz_id: id.describe('Canvas quiz ID') };
  const code = z.string().optional().describe('Quiz access code, if the quiz requires one');

  function tool(name, description, inputSchema, annotations, handler) {
    server.registerTool(name, { description, inputSchema, annotations }, async (args) => {
      try {
        return { content: [{ type: 'text', text: JSON.stringify(await handler(args), null, 2) }] };
      } catch (error) {
        return { isError: true, content: [{ type: 'text', text: error.message }] };
      }
    });
  }

  tool(
    'get_my_quiz_attempt',
    "Read the student's quiz settings and latest attempt, plus the questions and saved answers if an attempt is in progress. Does not start an attempt. Classic Quizzes only.",
    ids,
    { readOnlyHint: true, openWorldHint: true },
    async ({ course_id, quiz_id }) => {
      const quiz = await call('GET', quizPath(course_id, quiz_id));
      const sub = await currentSubmission(course_id, quiz_id);
      const { title, quiz_type, time_limit, allowed_attempts, question_count, due_at, lock_at,
        locked_for_user, has_access_code, one_question_at_a_time, cant_go_back, require_lockdown_browser } = quiz;
      const { id: submission_id, attempt, workflow_state, started_at, end_at, score } = sub ?? {};
      return {
        quiz: { title, quiz_type, time_limit, allowed_attempts, question_count, due_at, lock_at,
          locked_for_user, has_access_code, one_question_at_a_time, cant_go_back, require_lockdown_browser },
        submission: sub && { id: submission_id, attempt, workflow_state, started_at, end_at, score },
        questions: workflow_state === 'untaken' ? await questions(submission_id) : undefined,
      };
    },
  );

  if (readOnly) return;

  tool(
    'start_quiz_attempt',
    "Start a new attempt on a Classic Quiz as the student. This uses up an attempt and starts any time limit, and cannot be undone. Before calling, tell the user the quiz title, time limit and attempts allowed, and get their explicit confirmation.",
    { ...ids, access_code: code, confirm: z.literal(true).describe('Set only after the user confirmed starting this quiz') },
    { destructiveHint: true, openWorldHint: true },
    async ({ course_id, quiz_id, access_code }) => {
      const quiz = await call('GET', quizPath(course_id, quiz_id));
      if (quiz.quiz_type === 'quizzes.next') throw new Error('This is a New Quiz; Canvas has no API for taking it. Use the browser.');
      if (quiz.require_lockdown_browser) throw new Error('This quiz requires LockDown Browser and cannot be taken through the API.');
      const sub = (await call('POST', `${quizPath(course_id, quiz_id)}/submissions`, { access_code })).quiz_submissions[0];
      tokens.set(String(sub.id), sub.validation_token);
      return {
        submission_id: sub.id,
        attempt: sub.attempt,
        end_at: sub.end_at,
        questions: await questions(sub.id),
      };
    },
  );

  tool(
    'save_quiz_answers',
    "Save the student's chosen answers to the attempt in progress without submitting it. Enter only answers the user gave you. Answer format by question_type: multiple_choice/true_false = answer id; multiple_answers = array of ids; short_answer/essay = string; numerical/calculated = number; fill_in_multiple_blanks = {blank_id: text}; multiple_dropdowns = {blank_id: answer id}; matching = [{answer_id, match_id}].",
    {
      ...ids,
      access_code: code,
      answers: z.array(z.object({ question_id: id, answer: z.any() })).min(1),
    },
    { destructiveHint: false, idempotentHint: true, openWorldHint: true },
    async ({ course_id, quiz_id, access_code, answers }) => {
      const { sub, auth } = await openAttempt(course_id, quiz_id);
      await call('POST', `/quiz_submissions/${sub.id}/questions`, {
        ...auth,
        access_code,
        quiz_questions: answers.map((a) => ({ id: a.question_id, answer: a.answer })),
      });
      return { saved: answers.length, submitted: false, questions: await questions(sub.id) };
    },
  );

  tool(
    'submit_quiz_attempt',
    "Submit the attempt in progress for grading. Cannot be undone. Before calling, show the user every question with its saved answer, point out any unanswered ones, and get their explicit confirmation.",
    { ...ids, access_code: code, confirm: z.literal(true).describe('Set only after the user reviewed the answers and confirmed') },
    { destructiveHint: true, openWorldHint: true },
    async ({ course_id, quiz_id, access_code }) => {
      const { sub, auth } = await openAttempt(course_id, quiz_id);
      const done = (await call('POST', `${quizPath(course_id, quiz_id)}/submissions/${sub.id}/complete`, { ...auth, access_code }))
        .quiz_submissions[0];
      tokens.delete(String(sub.id));
      return { submission_id: done.id, attempt: done.attempt, workflow_state: done.workflow_state, finished_at: done.finished_at, score: done.score };
    },
  );
}
