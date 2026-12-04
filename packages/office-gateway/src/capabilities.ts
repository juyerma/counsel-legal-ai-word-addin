export type Capabilities = {
  host: "word" | "outlook" | "unknown";
  platform: string;
  build: string;
  /** Word: WordApi 1.6. Outlook: Mailbox 1.8. Never met on other hosts. */
  minimumMet: boolean;
  word?: {
    getTextOptions: boolean; // WordApi 1.7
    highlight: boolean; // WordApi 1.8
    annotations: boolean; // WordApi 1.7
    positions: boolean; // WordApiDesktop 1.4
  };
};

/** The slice of the Office environment that capability detection reads. */
export type CapabilityEnv = {
  host: string;
  platform: string;
  version: string;
  isSetSupported(name: string, version: string): boolean;
};

export function detectCapabilities(env: CapabilityEnv): Capabilities {
  const supports = (name: string, version: string) => env.isSetSupported(name, version);
  const base = { platform: env.platform, build: env.version };
  switch (env.host.toLowerCase()) {
    case "word":
      return {
        ...base,
        host: "word",
        minimumMet: supports("WordApi", "1.6"),
        word: {
          getTextOptions: supports("WordApi", "1.7"),
          highlight: supports("WordApi", "1.8"),
          annotations: supports("WordApi", "1.7"),
          positions: supports("WordApiDesktop", "1.4"),
        },
      };
    case "outlook":
      return { ...base, host: "outlook", minimumMet: supports("Mailbox", "1.8") };
    default:
      return { ...base, host: "unknown", minimumMet: false };
  }
}
