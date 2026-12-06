import type { FakeDocument } from "./fakeWordDocument";
import ndaData from "./fixtures/mutual-nda.json";
import northwindData from "./fixtures/northwind-msa.json";

/**
 * An original 32-paragraph mutual NDA between Northwind Analytics, Inc. and Harbor Lane Robotics Ltd.: a title, a
 * preamble, sections "1." to "9." as level-0 list items, and a signature table. `npm run fixtures:docx` writes it to
 * `test-docs/harbor-lane-nda.docx`; fake mode opens it with `?doc=nda`.
 */
export const mutualNda: FakeDocument = ndaData;

/**
 * An original 33-paragraph Master Supply Agreement between Northwind Traders, Inc. and Fairway Foods LLC: a title,
 * a preamble, sections "1." to "10." with "n.m" clauses, and a signature table. `npm run fixtures:docx` writes it
 * to `test-docs/northwind-supply-msa.docx`.
 */
export const northwindMsa: FakeDocument = northwindData;
