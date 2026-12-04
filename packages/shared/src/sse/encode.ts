/** Comment-only SSE block; keeps idle connections alive and is ignored by `SseParser`. */
export const SSE_HEARTBEAT = ": hb\n\n";

export function encodeSseEvent(id: number, data: unknown): string {
  return `id: ${id}\ndata: ${JSON.stringify(data)}\n\n`;
}
