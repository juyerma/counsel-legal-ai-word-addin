import { cleanupFixtures, fixtureState, setupFixtures } from "../fixtures";
import { wordProbe } from "../util";

export const fixturesSetupProbe = wordProbe({
  id: "word.fixtures.setup",
  title: "Insert fixture paragraphs (run first, in a new blank document)",
  group: "Word · fixtures",
  description: "Appends F_PLAIN … F_TYPE + an end sentinel; other Word probes copy these.",
  async run() {
    const result = await setupFixtures();
    const failed = result.steps.filter((s) => s.ok !== true).map((s) => String(s.key));
    return {
      status: result.ok ? "pass" : "fail",
      summary: result.ok ? `${fixtureState().length} fixture paragraphs inserted` : `failed: ${failed.join(", ")}`,
      data: { fixtures: fixtureState(), steps: result.steps },
    };
  },
});

export const fixturesCleanupProbe = wordProbe({
  id: "word.fixtures.cleanup",
  title: "Delete all fixtures and probe leftovers",
  group: "Word · fixtures",
  manual: true,
  description: "Removes fixtures (by id and by text sweep) with tracking Off. Not part of 'Run all automatic'.",
  async run() {
    const report = await cleanupFixtures();
    return { status: "info", summary: `deleted ${String(report.paragraphsDeleted)} paragraph(s)`, data: report };
  },
});
