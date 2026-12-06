const SAFE_LIMIT_MS = 240 * 1000;

function isPastSafeLimit(startTime) {
  if (typeof startTime !== "number") return false;
  return Date.now() - startTime > SAFE_LIMIT_MS;
}
