import type { AnswerRequest, QuestionAnswer, QuestionOption, RunEvent } from "@counsel/shared";

export interface QuestionSpec {
  questionId: string;
  prompt: string;
  options: QuestionOption[];
  allowFreeText: boolean;
}

export type AnswerOutcome = "ok" | "unknown_question" | "bad_answer";

/**
 * A run's clarifying questions, asked one round at a time. Never logs: prompts, option labels and answers are the
 * lawyer's matter.
 */
export interface QuestionBridge {
  /**
   * Emits the asking step and one `question` event per question, then resolves with every answer keyed by question
   * id (in question order) once all are answered, after emitting the step `done`. No questions: an empty map and no
   * events. Rejects with the close reason if the bridge is or becomes closed.
   */
  open(questions: QuestionSpec[]): Promise<Map<string, QuestionAnswer>>;
  /** `unknown_question` unless the question is open and unanswered; `bad_answer` for an answer it doesn't allow. */
  answer(request: AnswerRequest): AnswerOutcome;
  /** Rejects the waiting round, and every later one, with `reason`. */
  close(reason: Error): void;
}

interface Round {
  questions: QuestionSpec[];
  answers: Map<string, QuestionAnswer>;
  step: Extract<RunEvent, { type: "agent.step" }>;
  resolve(answers: Map<string, QuestionAnswer>): void;
  reject(reason: Error): void;
}

const askingLabel = (count: number): string =>
  count === 1 ? "Asking 1 clarifying question" : `Asking ${count} clarifying questions`;

export function toAnswer(request: AnswerRequest): QuestionAnswer {
  if ("optionId" in request) return { optionId: request.optionId };
  if ("text" in request) return { text: request.text };
  return { skipped: true };
}

function allows(question: QuestionSpec, answer: QuestionAnswer): boolean {
  if ("optionId" in answer) return question.options.some((option) => option.id === answer.optionId);
  if ("text" in answer) return question.allowFreeText;
  return true;
}

export function createQuestionBridge(emit: (event: RunEvent) => void): QuestionBridge {
  let rounds = 0;
  let round: Round | undefined;
  let closedWith: Error | undefined;

  function finishIfAnswered(): void {
    if (round === undefined || round.answers.size < round.questions.length) return;
    const done = round;
    round = undefined;
    const answers = new Map<string, QuestionAnswer>();
    for (const { questionId } of done.questions) {
      const answer = done.answers.get(questionId);
      if (answer !== undefined) answers.set(questionId, answer);
    }
    emit({ ...done.step, status: "done" });
    done.resolve(answers);
  }

  return {
    open(questions) {
      if (questions.length === 0) return Promise.resolve(new Map());
      if (closedWith !== undefined) return Promise.reject(closedWith);
      if (round !== undefined) return Promise.reject(new Error("A round of questions is already open."));
      if (new Set(questions.map((question) => question.questionId)).size < questions.length) {
        return Promise.reject(new Error("Question ids must be unique within a round."));
      }

      rounds += 1;
      const step: Round["step"] = {
        type: "agent.step",
        stepId: `ask-${rounds}`,
        kind: "thinking",
        label: askingLabel(questions.length),
        status: "started",
      };
      return new Promise((resolve, reject) => {
        round = { questions, answers: new Map(), step, resolve, reject };
        emit(step);
        questions.forEach(({ questionId, prompt, options, allowFreeText }, i) => {
          emit({ type: "question", questionId, index: i + 1, total: questions.length, prompt, options, allowFreeText });
        });
      });
    },

    answer(request) {
      const question = round?.questions.find((candidate) => candidate.questionId === request.questionId);
      if (round === undefined || question === undefined || round.answers.has(question.questionId)) {
        return "unknown_question";
      }
      const answer = toAnswer(request);
      if (!allows(question, answer)) return "bad_answer";
      round.answers.set(question.questionId, answer);
      finishIfAnswered();
      return "ok";
    },

    close(reason) {
      if (closedWith !== undefined) return;
      closedWith = reason;
      const waiting = round;
      round = undefined;
      waiting?.reject(reason);
    },
  };
}
