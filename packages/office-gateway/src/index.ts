export { detectCapabilities, type Capabilities, type CapabilityEnv } from "./capabilities";
export { readOfficeHost, type OfficeHostInfo } from "./officeHost";
export { CounselError, toCounselError, type CounselErrorInit, type CounselErrorKind } from "./errors";
export { WriteQueue, type WriteJob, type WritePriority } from "./queue/writeQueue";
export { runWord, type RunWordDeps, type WordRunMetrics } from "./word/runWord";
export type { CitationOutcome, WordDocumentPort } from "./word/documentPort";
export { createOfficeWordDocument, type OfficeWordDocumentDeps } from "./word/officeWordDocument";
export { buildOutline, type OutlineSource } from "./word/outline";
export { escapeWordSearch } from "./word/searchEscape";
export { locateParagraphs, type LocatedParagraph } from "./word/locate";
export { findMatches, searchSnippet } from "./word/snippet";
export {
  createFakeWordDocument,
  type FakeDocument,
  type FakeParagraph,
  type FakeWordDocument,
} from "./fake/fakeWordDocument";
export { mutualNda, northwindMsa } from "./fake/fixtures";
