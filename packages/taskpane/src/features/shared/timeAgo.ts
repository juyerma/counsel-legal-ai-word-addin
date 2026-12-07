const MINUTE_MS = 60_000;
const HOUR_MS = 60 * MINUTE_MS;
const DAY_MS = 24 * HOUR_MS;

const relativeTime = new Intl.RelativeTimeFormat("en", { numeric: "auto" });

const startOfDay = (date: Date) => new Date(date.getFullYear(), date.getMonth(), date.getDate()).getTime();

/**
 * How long ago `then` was, as `Intl.RelativeTimeFormat` says it, in lower case: "now" or minutes within the hour,
 * hours the same day, then calendar days ("yesterday"), weeks, months and years. A time after `now` (a clock change)
 * reads as now.
 */
export function timeAgo(then: Date, now: Date): string {
  const elapsed = Math.max(0, now.getTime() - then.getTime());
  // Rounded: a day with a daylight saving change isn't 24 hours long.
  const days = Math.max(0, Math.round((startOfDay(now) - startOfDay(then)) / DAY_MS));
  if (elapsed < MINUTE_MS) return relativeTime.format(0, "second");
  if (elapsed < HOUR_MS) return relativeTime.format(-Math.floor(elapsed / MINUTE_MS), "minute");
  if (days === 0) return relativeTime.format(-Math.floor(elapsed / HOUR_MS), "hour");
  if (days < 7) return relativeTime.format(-days, "day");
  if (days < 30) return relativeTime.format(-Math.floor(days / 7), "week");
  if (days < 365) return relativeTime.format(-Math.floor(days / 30), "month");
  return relativeTime.format(-Math.floor(days / 365), "year");
}

/** How long ago `then` was (see `timeAgo`) in sentence case, as a label alone: "Now", "Yesterday", "2 hours ago". */
export function timeAgoLabel(then: Date, now: Date): string {
  const phrase = timeAgo(then, now);
  return phrase.charAt(0).toUpperCase() + phrase.slice(1);
}
