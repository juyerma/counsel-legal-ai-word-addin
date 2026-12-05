import { boot } from "../core/boot";
import type { Probe } from "../core/types";
import { capabilitiesProbe } from "../shared/capabilities";
import { dialogProbe } from "../shared/dialog";
import { streamingProbe } from "../shared/streaming";
import { webPlatformProbe } from "../shared/webplatform";
import { batchPartialFailureProbe } from "./probes/batch";
import { eventsApiWritesProbe, eventsTypingProbe } from "./probes/events";
import { fixturesCleanupProbe, fixturesSetupProbe } from "./probes/fixtures";
import { idsInsertProbe, idsReloadProbe, idsStabilityProbe } from "./probes/ids";
import { annotationsProbe, commentsBookmarksProbe, documentModeProbe, highlightProbe } from "./probes/misc";
import { offsetsMappingProbe } from "./probes/offsets";
import { perfCaptureProbe, perfSyncProbe } from "./probes/perf";
import { contentControlsLockedProbe, searchLimitsProbe } from "./probes/protection";
import { ooxmlRevisionsProbe } from "./probes/revisions";
import { textModelProbe } from "./probes/textModel";
import { fingerprintRejectProbe, trackingModesProbe } from "./probes/tracking";

/** Run order matters: fixtures.setup first; interactive and manual probes last. */
const probes: Probe[] = [
  capabilitiesProbe,
  webPlatformProbe,
  streamingProbe,
  documentModeProbe,
  fixturesSetupProbe,
  textModelProbe,
  ooxmlRevisionsProbe,
  offsetsMappingProbe,
  trackingModesProbe,
  fingerprintRejectProbe,
  batchPartialFailureProbe,
  eventsApiWritesProbe,
  idsStabilityProbe,
  idsInsertProbe,
  contentControlsLockedProbe,
  searchLimitsProbe,
  perfSyncProbe,
  annotationsProbe,
  highlightProbe,
  commentsBookmarksProbe,
  perfCaptureProbe,
  dialogProbe,
  eventsTypingProbe,
  idsReloadProbe,
  fixturesCleanupProbe,
];

void boot({
  host: "word",
  title: "Counsel Probe · Word",
  probes,
  warning: "Run in a new blank document. The probe inserts and deletes fixture content.",
  notes: [
    "Order: Run all automatic (starts with word.fixtures.setup) → interactive probes → Save to server. word.fixtures.cleanup is manual.",
  ],
});
