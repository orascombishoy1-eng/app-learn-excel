export interface DriveUploadResult {
  id: string;
  name: string;
  webViewLink: string;
}

export class DriveAuthError extends Error {
  constructor(message = 'انتهت صلاحية جلسة Google، سجّل دخولك مرة أخرى.') {
    super(message);
    this.name = 'DriveAuthError';
  }
}

/**
 * Sanitizes a user-facing file name for safe Google Drive upload while preserving Arabic characters.
 */
export function sanitizeDriveFileName(rawName: string, fallback = 'excel_academy_export'): string {
  const cleaned = rawName
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_');
  return cleaned || fallback;
}

/**
 * Builds the multipart/related FormData payload for Google Drive v3 simple/multipart upload.
 */
export function buildDriveMultipartForm(blob: Blob, fileName: string, mimeType: string): FormData {
  const metadata = {
    name: sanitizeDriveFileName(fileName),
    mimeType,
  };
  const form = new FormData();
  form.append(
    'metadata',
    new Blob([JSON.stringify(metadata)], { type: 'application/json;charset=UTF-8' })
  );
  form.append('file', blob, metadata.name);
  return form;
}

/**
 * Uploads a Blob directly to the authenticated user's Google Drive using the drive.file scope.
 */
export async function uploadFileToGoogleDrive(params: {
  blob: Blob;
  fileName: string;
  mimeType: string;
  accessToken: string;
}): Promise<DriveUploadResult> {
  const { blob, fileName, mimeType, accessToken } = params;
  const form = buildDriveMultipartForm(blob, fileName, mimeType);

  const response = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
      body: form,
    }
  );

  if (response.status === 401) {
    throw new DriveAuthError();
  }

  if (!response.ok) {
    let detail = '';
    try {
      const errJson = (await response.json()) as { error?: { message?: string } };
      detail = errJson?.error?.message || '';
    } catch {
      // ignore non-JSON error body
    }
    throw new Error(detail || `فشل الرفع إلى Google Drive (رمز ${response.status}).`);
  }

  const data = (await response.json()) as { id: string; name: string; webViewLink?: string };
  return {
    id: data.id,
    name: data.name,
    webViewLink: data.webViewLink || `https://drive.google.com/file/d/${data.id}/view`,
  };
}
