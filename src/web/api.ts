/** Typed client for the Excel Debloater REST API (same origin). */
import type {
  AnalysisView,
  ApiErrorBody,
  ConfigView,
  JobRef,
  JobStatusView,
  RuleInfo,
  RuleOptions,
  RulesResponse,
} from '../shared/apiTypes.js';

export class ApiError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message);
    this.name = 'ApiError';
  }
}

function errorFrom(status: number, body: unknown): ApiError {
  const err = (body as Partial<ApiErrorBody> | null)?.error;
  if (err && typeof err.code === 'string' && typeof err.message === 'string') return new ApiError(status, err.code, err.message);
  return new ApiError(status, 'HTTP_ERROR', `The server answered with an unexpected error (${status}).`);
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  let res: Response;
  try {
    res = await fetch(path, { ...init, headers: { Accept: 'application/json', ...init?.headers } });
  } catch {
    throw new ApiError(0, 'NETWORK_ERROR', 'Could not reach the server. Check that it is still running.');
  }
  if (res.status === 204) return undefined as T;
  const body: unknown = await res.json().catch(() => null);
  if (!res.ok) throw errorFrom(res.status, body);
  return body as T;
}

export const api = {
  config: () => request<ConfigView>('/api/config'),
  rules: async (): Promise<RuleInfo[]> => (await request<RulesResponse>('/api/rules')).data,
  job: (id: string) => request<JobStatusView>(`/api/jobs/${encodeURIComponent(id)}`),
  analysis: (id: string) => request<AnalysisView>(`/api/jobs/${encodeURIComponent(id)}/analysis`),
  startDebloat: (id: string, rules: RuleOptions) =>
    request<JobRef>(`/api/jobs/${encodeURIComponent(id)}/debloat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ rules }),
    }),
  deleteJob: (id: string) => request<void>(`/api/jobs/${encodeURIComponent(id)}`, { method: 'DELETE' }),
  downloadUrl: (id: string) => `/api/jobs/${encodeURIComponent(id)}/download`,

  /** Uploads with progress (fetch cannot report upload progress, XMLHttpRequest can). */
  upload(file: File, onProgress: (fraction: number) => void): { done: Promise<JobRef>; abort: () => void } {
    const xhr = new XMLHttpRequest();
    const done = new Promise<JobRef>((resolve, reject) => {
      xhr.open('POST', '/api/jobs');
      xhr.responseType = 'json';
      xhr.setRequestHeader('Accept', 'application/json');
      xhr.upload.onprogress = (e) => {
        if (e.lengthComputable) onProgress(e.loaded / e.total);
      };
      xhr.onload = () => {
        if (xhr.status === 202) resolve(xhr.response as JobRef);
        else reject(errorFrom(xhr.status, xhr.response));
      };
      xhr.onerror = () => reject(new ApiError(0, 'NETWORK_ERROR', 'The upload failed. Check your connection and that the server is running.'));
      xhr.onabort = () => reject(new ApiError(0, 'ABORTED', 'The upload was cancelled.'));
      const form = new FormData();
      form.append('file', file, file.name);
      xhr.send(form);
    });
    return { done, abort: () => xhr.abort() };
  },
};
