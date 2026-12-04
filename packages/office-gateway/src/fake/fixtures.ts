import type { FakeDocument } from "./fakeWordDocument";
import data from "./fixtures/mutual-nda.json";

/** An original 32-paragraph mutual NDA: a title, a preamble, sections "1." to "9." as level-0 list items, and a signature table. */
export const mutualNda: FakeDocument = data;
