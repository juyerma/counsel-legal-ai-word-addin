import { RunEvent } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { createQuestionBridge, type QuestionSpec } from "../src/runs/questions";

function setup(): { events: RunEvent[]; bridge: ReturnType<typeof createQuestionBridge> } {
  const events: RunEvent[] = [];
  const bridge = createQuestionBridge((event) => events.push(RunEvent.parse(event)));
  return { events, bridge };
}

const q = (questionId: string, optionIds: string[], allowFreeText = false): QuestionSpec => ({
  questionId,
  prompt: `Which ${questionId}?`,
  options: optionIds.map((id) => ({ id, label: `Option ${id}` })),
  allowFreeText,
});

const settled = async (promise: Promise<unknown>): Promise<boolean> => {
  let done = false;
  promise.then(
    () => (done = true),
    () => (done = true),
  );
  await new Promise((resolve) => setTimeout(resolve, 0));
  return done;
};

describe("QuestionBridge", () => {
  it("resolves once every question in the round is answered", async () => {
    const { bridge } = setup();
    const done = bridge.open([q("q1", ["a", "b"]), q("q2", ["c"])]);
    expect(bridge.answer({ questionId: "q1", optionId: "b" })).toBe("ok");
    expect(await settled(done)).toBe(false);
    expect(bridge.answer({ questionId: "q2", skipped: true })).toBe("ok");
    expect([...(await done).entries()]).toEqual([
      ["q1", { optionId: "b" }],
      ["q2", { skipped: true }],
    ]);
  });

  it("keeps the answers in question order whatever order they arrive in", async () => {
    const { bridge } = setup();
    const done = bridge.open([q("q1", [], true), q("q2", ["c"])]);
    expect(bridge.answer({ questionId: "q2", optionId: "c" })).toBe("ok");
    expect(bridge.answer({ questionId: "q1", text: "Use v4" })).toBe("ok");
    expect([...(await done).entries()]).toEqual([
      ["q1", { text: "Use v4" }],
      ["q2", { optionId: "c" }],
    ]);
  });

  it("emits the asking step and the question events with index and total", async () => {
    const { bridge, events } = setup();
    const first = bridge.open([q("q1", ["a", "b"]), q("q2", [], true)]);
    expect(events).toEqual([
      {
        type: "agent.step",
        stepId: "ask-1",
        kind: "thinking",
        label: "Asking 2 clarifying questions",
        status: "started",
      },
      {
        type: "question",
        questionId: "q1",
        index: 1,
        total: 2,
        prompt: "Which q1?",
        options: [
          { id: "a", label: "Option a" },
          { id: "b", label: "Option b" },
        ],
        allowFreeText: false,
      },
      { type: "question", questionId: "q2", index: 2, total: 2, prompt: "Which q2?", options: [], allowFreeText: true },
    ]);
    bridge.answer({ questionId: "q1", optionId: "a" });
    bridge.answer({ questionId: "q2", skipped: true });
    await first;
    expect(events.at(-1)).toEqual({
      type: "agent.step",
      stepId: "ask-1",
      kind: "thinking",
      label: "Asking 2 clarifying questions",
      status: "done",
    });

    events.length = 0;
    const second = bridge.open([q("q3", ["d"])]);
    bridge.answer({ questionId: "q3", optionId: "d" });
    await second;
    expect(
      events.map((event) => (event.type === "agent.step" ? [event.stepId, event.label, event.status] : event.type)),
    ).toEqual([
      ["ask-2", "Asking 1 clarifying question", "started"],
      "question",
      ["ask-2", "Asking 1 clarifying question", "done"],
    ]);
  });

  it("asking no questions resolves to an empty map and emits nothing", async () => {
    const { bridge, events } = setup();
    expect((await bridge.open([])).size).toBe(0);
    expect(events).toEqual([]);
  });

  it("rejects an option that isn't offered, and text when free text isn't allowed", async () => {
    const { bridge } = setup();
    const done = bridge.open([q("q1", ["a"]), q("q2", ["b"], true)]);
    expect(bridge.answer({ questionId: "q1", optionId: "b" })).toBe("bad_answer");
    expect(bridge.answer({ questionId: "q1", text: "Something else" })).toBe("bad_answer");
    expect(bridge.answer({ questionId: "q2", text: "Something else" })).toBe("ok");
    expect(await settled(done)).toBe(false);
    expect(bridge.answer({ questionId: "q1", optionId: "a" })).toBe("ok");
    expect((await done).get("q1")).toEqual({ optionId: "a" });
  });

  it("a second answer to the same question isn't accepted", async () => {
    const { bridge } = setup();
    expect(bridge.answer({ questionId: "q1", skipped: true })).toBe("unknown_question");
    const done = bridge.open([q("q1", ["a", "b"]), q("q2", ["c"])]);
    expect(bridge.answer({ questionId: "q1", optionId: "a" })).toBe("ok");
    expect(bridge.answer({ questionId: "q1", optionId: "b" })).toBe("unknown_question");
    expect(bridge.answer({ questionId: "nope", skipped: true })).toBe("unknown_question");
    bridge.answer({ questionId: "q2", optionId: "c" });
    expect((await done).get("q1")).toEqual({ optionId: "a" });
    expect(bridge.answer({ questionId: "q2", optionId: "c" })).toBe("unknown_question");
  });

  it("a second round while one is open, or a repeated question id, is refused rather than left waiting", async () => {
    const { bridge, events } = setup();
    await expect(bridge.open([q("q1", ["a"]), q("q1", ["b"])])).rejects.toThrow("unique");
    expect(events).toEqual([]);
    const first = bridge.open([q("q1", ["a"])]);
    await expect(bridge.open([q("q2", ["b"])])).rejects.toThrow("already open");
    bridge.answer({ questionId: "q1", optionId: "a" });
    expect((await first).get("q1")).toEqual({ optionId: "a" });
  });

  it("close rejects the waiting round", async () => {
    const { bridge, events } = setup();
    const done = bridge.open([q("q1", ["a"])]);
    const reason = new Error("run ended");
    bridge.close(reason);
    await expect(done).rejects.toBe(reason);
    expect(bridge.answer({ questionId: "q1", optionId: "a" })).toBe("unknown_question");
    events.length = 0;
    await expect(bridge.open([q("q2", ["b"])])).rejects.toBe(reason);
    expect(events).toEqual([]);
  });
});
