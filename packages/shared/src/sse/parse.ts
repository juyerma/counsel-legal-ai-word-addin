export interface SseEvent {
  id: number | null;
  data: string;
}

/**
 * Incremental SSE parser. Chunks may split anywhere (even between `\r` and `\n`);
 * lines end in `\n` or `\r\n`, a blank line terminates an event, comment lines and
 * fields other than `id`/`data` are ignored, and blocks without `data` are dropped.
 */
export class SseParser {
  private buffer = "";
  private dataLines: string[] = [];
  private id: number | null = null;

  push(chunk: string): SseEvent[] {
    this.buffer += chunk;
    const events: SseEvent[] = [];
    let start = 0;
    let newline: number;
    while ((newline = this.buffer.indexOf("\n", start)) !== -1) {
      const end = newline > start && this.buffer[newline - 1] === "\r" ? newline - 1 : newline;
      const event = this.processLine(this.buffer.slice(start, end));
      if (event) events.push(event);
      start = newline + 1;
    }
    this.buffer = this.buffer.slice(start);
    return events;
  }

  private processLine(line: string): SseEvent | null {
    if (line === "") {
      const event = this.dataLines.length > 0 ? { id: this.id, data: this.dataLines.join("\n") } : null;
      this.dataLines = [];
      this.id = null;
      return event;
    }
    if (line.startsWith(":")) return null;
    const colon = line.indexOf(":");
    const field = colon === -1 ? line : line.slice(0, colon);
    let value = colon === -1 ? "" : line.slice(colon + 1);
    if (value.startsWith(" ")) value = value.slice(1);
    if (field === "data") this.dataLines.push(value);
    else if (field === "id") this.id = /^\d+$/.test(value) ? Number(value) : null;
    return null;
  }
}
