/**
 * Shared API client — used by both task pane and custom functions.
 */
import { appState } from './state';

export interface ApiRequestOptions {
  method?: 'GET' | 'POST' | 'PUT' | 'DELETE';
  body?: unknown;
  headers?: Record<string, string>;
}

/**
 * Make an authenticated API request to the configured backend.
 */
export async function apiRequest<T>(endpoint: string, options: ApiRequestOptions = {}): Promise<T> {
  const { method = 'GET', body, headers = {} } = options;

  if (!appState.apiBaseUrl) {
    throw new Error('API base URL not configured. Open the task pane to configure.');
  }

  const url = `${appState.apiBaseUrl}${endpoint}`;
  const requestHeaders: Record<string, string> = {
    'Content-Type': 'application/json',
    ...headers,
  };

  if (appState.apiKey) {
    requestHeaders['Authorization'] = `Bearer ${appState.apiKey}`;
  }

  const response = await fetch(url, {
    method,
    headers: requestHeaders,
    body: body ? JSON.stringify(body) : undefined,
  });

  if (!response.ok) {
    throw new Error(`API error ${response.status}: ${response.statusText}`);
  }

  return response.json() as Promise<T>;
}
