import { boot } from "../core/boot";
import type { Probe } from "../core/types";
import { capabilitiesProbe } from "../shared/capabilities";
import { dialogProbe } from "../shared/dialog";
import { streamingProbe } from "../shared/streaming";
import { webPlatformProbe } from "../shared/webplatform";
import { composeInsertProbe, composeSelectionProbe, composeSessionDataProbe } from "./compose";
import {
  concurrencyProbe,
  itemChangedProbe,
  naaProbe,
  notificationsProbe,
  outlookEnvProbe,
  readAttachmentsProbe,
  readBodyProbe,
  replyFormProbe,
} from "./probes";

const probes: Probe[] = [
  capabilitiesProbe,
  webPlatformProbe,
  streamingProbe,
  outlookEnvProbe,
  naaProbe,
  readBodyProbe,
  readAttachmentsProbe,
  concurrencyProbe,
  notificationsProbe,
  composeSessionDataProbe,
  dialogProbe,
  composeSelectionProbe,
  composeInsertProbe,
  replyFormProbe,
  itemChangedProbe,
];

void boot({
  host: "outlook",
  title: "Counsel Probe · Outlook",
  probes,
  notes: [
    "Run once on a received message (read mode) and once in a new draft (compose mode). Nothing is ever sent.",
    "Privacy: only lengths, counts, types, booleans, error codes, timings and file extensions are recorded.",
  ],
});
