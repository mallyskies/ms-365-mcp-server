/**
 * Shared classification of Graph operations as destructive vs read-only.
 * Lives in `src/lib/` so it can be imported by both `graph-tools.ts` (which
 * enforces the confirm gate at execution time) and `lib/tool-schema.ts`
 * (which surfaces the `confirm` parameter in discovery-mode schemas).
 */

/** Minimal subset of EndpointConfig needed to classify destructiveness. */
export interface DestructiveCheckConfig {
  readOnly?: boolean;
}

const MUTATING_METHODS = new Set(['POST', 'PATCH', 'PUT', 'DELETE']);

interface BatchSubRequest {
  method?: unknown;
}

/**
 * A batch-style call (e.g. graph-batch's POST /$batch) wraps N independent
 * Graph sub-requests in one HTTP call, in the shape
 * `{ requests: [{ method, url, ... }, ...] }`. Detected by shape rather than
 * by tool name/alias, so any future batch-style tool is covered without a
 * code change here.
 */
function extractBatchRequests(
  params: Record<string, unknown> | undefined
): BatchSubRequest[] | undefined {
  if (!params) return undefined;
  const body = (params.body ?? params) as Record<string, unknown> | undefined;
  const requests = body?.requests;
  return Array.isArray(requests) ? (requests as BatchSubRequest[]) : undefined;
}

/**
 * A Graph operation is destructive when the HTTP method mutates server state.
 * POST endpoints flagged `readOnly` in endpoints.json (e.g. get-schedule,
 * find-meeting-times) are treated as non-destructive because they are queries
 * dressed as POST for body-based parameters.
 *
 * For a batch-shaped call, the outer HTTP method (always POST) says nothing
 * about what's inside — a batch of 15 GETs and a batch of 15 DELETEs look
 * identical from the outside. `params`, when supplied, lets the classifier
 * look inside and gate only when at least one sub-request itself mutates.
 * Malformed or missing sub-request methods are treated as mutating (fail
 * closed) rather than silently skipped.
 */
export function isDestructiveOperation(
  method: string,
  config: DestructiveCheckConfig | undefined,
  params?: Record<string, unknown>
): boolean {
  const upper = method.toUpperCase();
  if (!MUTATING_METHODS.has(upper)) return false;
  if (upper === 'POST' && config?.readOnly) return false;

  const batchRequests = extractBatchRequests(params);
  if (batchRequests) {
    return batchRequests.some((req) => {
      const subMethod = typeof req?.method === 'string' ? req.method.toUpperCase() : undefined;
      return subMethod === undefined || MUTATING_METHODS.has(subMethod);
    });
  }

  return true;
}
