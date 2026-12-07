export { detectCapabilities, type Capabilities, type CapabilityEnv } from "./capabilities";
export { readOfficeHost, type OfficeHostInfo } from "./officeHost";
export { CounselError, toCounselError, type CounselErrorInit, type CounselErrorKind } from "./errors";
export { WriteQueue, type WriteJob, type WritePriority } from "./queue/writeQueue";
export {
  createMemoryDocumentSettings,
  createOfficeDocumentSettings,
  type DocumentSettingsPort,
} from "./settings/documentSettings";
export { runWord, type RunWordDeps, type WordRunMetrics } from "./word/runWord";
export type { CitationOutcome, WordDocumentPort } from "./word/documentPort";
export { createOfficeWordDocument, type OfficeWordDocumentDeps } from "./word/officeWordDocument";
export { escapeWordSearch } from "./word/searchEscape";
export {
  locateParagraphs,
  locateParagraphsOrText,
  type LocatedParagraph,
  type RelocatedParagraph,
} from "./word/locate";
export { refindByText, type ParagraphWant, type RefindBy, type Refound } from "./word/refind";
export { findMatches } from "./word/snippet";
export { planRangeOps, type RangeOp } from "./word/editor/rangePlan";
export { decideFlag, decideOps, type ApplyMode } from "./word/editor/decide";
export {
  wantForRecords,
  type AppliedRecord,
  type ApplyResult,
  type ApplyTarget,
  type ChangeFingerprint,
  type HighlightTarget,
  type RejectRecord,
  type RejectReport,
  type WordEditorPort,
} from "./word/editor/editorPort";
export {
  APPLY_GROUP_SIZE,
  createOfficeWordEditor,
  type OfficeWordEditorDeps,
} from "./word/editor/officeWordEditor";
export {
  createFakeWordDocument,
  type FakeDocument,
  type FakeParagraph,
  type FakeState,
  type FakeWordDocument,
} from "./fake/fakeWordDocument";
export { parseFakeState } from "./fake/fakeState";
export { mutualNda, northwindMsa } from "./fake/fixtures";
