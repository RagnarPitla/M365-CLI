import "isomorphic-fetch";
import { Client } from "@microsoft/microsoft-graph-client";
import { getToken } from "../auth/msal.js";

let graphClient: Client | null = null;

export function getGraphClient(): Client {
  if (!graphClient) {
    graphClient = Client.initWithMiddleware({
      authProvider: {
        getAccessToken: async () => getToken(),
      },
    });
  }
  return graphClient;
}

// Generic paginated fetch: follows @odata.nextLink automatically
export async function fetchAll<T>(
  endpoint: string,
  options?: { top?: number; select?: string; filter?: string; orderby?: string; maxPages?: number }
): Promise<T[]> {
  const client = getGraphClient();
  const results: T[] = [];
  let maxPages = options?.maxPages ?? 10;

  let request = client.api(endpoint);
  if (options?.top) request = request.top(options.top);
  if (options?.select) request = request.select(options.select);
  if (options?.filter) request = request.filter(options.filter);
  if (options?.orderby) request = request.orderby(options.orderby);

  let response = await request.get();
  results.push(...(response.value ?? []));

  while (response["@odata.nextLink"] && maxPages > 1) {
    response = await client.api(response["@odata.nextLink"]).get();
    results.push(...(response.value ?? []));
    maxPages--;
  }

  return results;
}

// Single resource fetch
export async function fetchOne<T>(endpoint: string, select?: string): Promise<T> {
  const client = getGraphClient();
  let request = client.api(endpoint);
  if (select) request = request.select(select);
  return request.get();
}

// POST request
export async function postGraph<T>(endpoint: string, body: unknown): Promise<T> {
  const client = getGraphClient();
  return client.api(endpoint).post(body);
}

// PATCH request
export async function patchGraph<T>(endpoint: string, body: unknown): Promise<T> {
  const client = getGraphClient();
  return client.api(endpoint).patch(body);
}

// DELETE request
export async function deleteGraph(endpoint: string): Promise<void> {
  const client = getGraphClient();
  await client.api(endpoint).delete();
}
