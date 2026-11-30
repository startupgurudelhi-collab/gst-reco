export interface ApiErrorDetails {
  code?: string;
  retryable?: boolean;
  batchId?: string;
  attemptedModel?: string;
  alternativeModel?: string;
  validationErrors?: string[];
}

export class ApiError extends Error {
  status: number;
  code?: string;
  retryable?: boolean;
  batchId?: string;
  attemptedModel?: string;
  alternativeModel?: string;
  validationErrors?: string[];

  constructor(message: string, status: number, details: ApiErrorDetails = {}) {
    super(message);
    this.status = status;
    this.code = details.code;
    this.retryable = details.retryable;
    this.batchId = details.batchId;
    this.attemptedModel = details.attemptedModel;
    this.alternativeModel = details.alternativeModel;
    this.validationErrors = details.validationErrors;
  }
}

export async function apiFetch<T>(
  url: string,
  token: string | null,
  options: RequestInit = {}
): Promise<T> {
  const headers = new Headers(options.headers || {});
  if (token) {
    headers.set('Authorization', `Bearer ${token}`);
  }
  if (!(options.body instanceof FormData) && !headers.has('Content-Type') && options.body) {
    headers.set('Content-Type', 'application/json');
  }

  const res = await fetch(url, {
    ...options,
    headers,
  });

  const text = await res.text();
  let data: unknown = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = null;
  }

  if (!res.ok) {
    const obj = data && typeof data === 'object' ? (data as Record<string, unknown>) : null;
    const errMsg =
      (obj && typeof obj.error === 'string' ? obj.error : null) ||
      `Request failed (${res.status})`;
    throw new ApiError(errMsg, res.status, {
      code: obj && typeof obj.code === 'string' ? obj.code : undefined,
      retryable: obj && typeof obj.retryable === 'boolean' ? obj.retryable : undefined,
      batchId: obj && typeof obj.batchId === 'string' ? obj.batchId : undefined,
      attemptedModel:
        obj && typeof obj.attemptedModel === 'string' ? obj.attemptedModel : undefined,
      alternativeModel:
        obj && typeof obj.alternativeModel === 'string' ? obj.alternativeModel : undefined,
      validationErrors:
        obj && Array.isArray(obj.validationErrors)
          ? obj.validationErrors.map(String)
          : undefined,
    });
  }

  return data as T;
}

export async function apiFetchBlob(url: string, token: string | null): Promise<Blob> {
  const headers = new Headers();
  if (token) {
    headers.set('Authorization', `Bearer ${token}`);
  }
  const res = await fetch(url, { headers });
  if (!res.ok) {
    let errMsg = `Download failed (${res.status})`;
    try {
      const json = (await res.json()) as { error?: string };
      if (json?.error) errMsg = json.error;
    } catch {
      // ignore non-json error body
    }
    throw new ApiError(errMsg, res.status);
  }
  return res.blob();
}

export interface UploadProgressInfo {
  loaded: number;
  total: number;
  lengthComputable: boolean;
}

/**
 * Streams a multipart FormData upload via XMLHttpRequest so large PDFs (up to 50 MB)
 * are never copied into JS memory and real browser upload byte progress is reported.
 */
export function apiUploadWithProgress<T>(
  url: string,
  token: string | null,
  formData: FormData,
  onUploadProgress?: (info: UploadProgressInfo) => void
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const xhr = new XMLHttpRequest();
    xhr.open('POST', url, true);
    if (token) {
      xhr.setRequestHeader('Authorization', `Bearer ${token}`);
    }

    if (xhr.upload && onUploadProgress) {
      xhr.upload.onprogress = (evt) => {
        onUploadProgress({
          loaded: evt.loaded,
          total: evt.total,
          lengthComputable: evt.lengthComputable,
        });
      };
    }

    xhr.onload = () => {
      let data: unknown = null;
      try {
        data = xhr.responseText ? JSON.parse(xhr.responseText) : null;
      } catch {
        data = null;
      }

      if (xhr.status >= 200 && xhr.status < 300) {
        resolve(data as T);
        return;
      }

      const obj = data && typeof data === 'object' ? (data as Record<string, unknown>) : null;
      const errMsg =
        (obj && typeof obj.error === 'string' ? obj.error : null) ||
        `Upload failed (${xhr.status})`;
      reject(
        new ApiError(errMsg, xhr.status, {
          code: obj && typeof obj.code === 'string' ? obj.code : undefined,
          retryable: obj && typeof obj.retryable === 'boolean' ? obj.retryable : undefined,
          batchId: obj && typeof obj.batchId === 'string' ? obj.batchId : undefined,
        })
      );
    };

    xhr.onerror = () => {
      reject(new ApiError('Network error while uploading PDF. Please retry.', 0));
    };

    xhr.onabort = () => {
      reject(new ApiError('PDF upload was cancelled.', 0));
    };

    xhr.send(formData);
  });
}

export function triggerBlobDownload(blob: Blob, filename: string): void {
  const objUrl = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = objUrl;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(objUrl), 5000);
}
