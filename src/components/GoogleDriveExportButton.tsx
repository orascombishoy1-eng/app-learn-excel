import { useEffect, useState } from 'react';
import {
  CheckCircle2,
  CloudUpload,
  ExternalLink,
  Loader2,
  LogOut,
  X,
  AlertCircle,
} from 'lucide-react';
import type { User } from 'firebase/auth';
import {
  clearCachedAccessToken,
  getAccessToken,
  getCurrentUser,
  googleSignIn,
  initAuth,
  logout,
} from '../utils/googleAuth';
import {
  DriveAuthError,
  sanitizeDriveFileName,
  uploadFileToGoogleDrive,
  type DriveUploadResult,
} from '../utils/googleDrive';

function FormattedFileName({ name, className = '' }: { name: string; className?: string }) {
  const hasArabic = /[\u0600-\u06FF]/.test(name);
  if (!hasArabic) {
    return (
      <bdi dir="ltr" className={className}>
        {name}
      </bdi>
    );
  }
  const match = name.match(/^(.*?)([_-]?\d{4}-\d{2}-\d{2}\.[a-z0-9]+|\.[a-z0-9]+)$/i);
  if (!match) {
    return (
      <bdi dir="rtl" className={className}>
        {name}
      </bdi>
    );
  }
  const stem = match[1].replace(/[_-]+$/, '');
  const tail = match[2].replace(/^[_-]+/, '');
  return (
    <span className={`inline-flex flex-wrap items-baseline gap-1 ${className}`}>
      <bdi dir="rtl">{stem}</bdi>
      <bdi dir="ltr" className="text-slate-500 dark:text-slate-400 font-medium">
        {tail}
      </bdi>
    </span>
  );
}

interface GoogleDriveExportButtonProps {
  label?: string;
  fileName: string;
  mimeType: string;
  getBlob: () => Blob;
  description?: string;
  className?: string;
}

function GoogleLogo() {
  return (
    <svg
      version="1.1"
      xmlns="http://www.w3.org/2000/svg"
      viewBox="0 0 48 48"
      className="w-4 h-4 shrink-0"
      aria-hidden="true"
    >
      <path
        fill="#EA4335"
        d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
      />
      <path
        fill="#4285F4"
        d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
      />
      <path
        fill="#FBBC05"
        d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
      />
      <path
        fill="#34A853"
        d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
      />
      <path fill="none" d="M0 0h48v48H0z" />
    </svg>
  );
}

export function GoogleDriveExportButton({
  label = 'تصدير إلى Google Drive',
  fileName,
  mimeType,
  getBlob,
  description = 'سيتم إنشاء ورفع نسخة جديدة من الملف داخل حساب Google Drive الخاص بك.',
  className = '',
}: GoogleDriveExportButtonProps) {
  const [modalOpen, setModalOpen] = useState(false);
  const [user, setUser] = useState<User | null>(() => getCurrentUser());
  const [hasToken, setHasToken] = useState<boolean>(() => Boolean(getAccessToken()));
  const [isBusy, setIsBusy] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [uploaded, setUploaded] = useState<DriveUploadResult | null>(null);

  useEffect(() => {
    return initAuth(
      (signedInUser) => {
        setUser(signedInUser);
        setHasToken(Boolean(getAccessToken()));
      },
      () => {
        setUser(null);
        setHasToken(false);
      }
    );
  }, []);

  const performUpload = async (token: string) => {
    setIsBusy(true);
    setErrorMsg(null);
    setUploaded(null);
    try {
      const blob = getBlob();
      const result = await uploadFileToGoogleDrive({
        blob,
        fileName,
        mimeType,
        accessToken: token,
      });
      setUploaded(result);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearCachedAccessToken();
        setHasToken(false);
        setErrorMsg(err.message);
      } else {
        setErrorMsg(
          err instanceof Error ? err.message : 'حصل خطأ أثناء رفع الملف إلى Google Drive.'
        );
      }
    } finally {
      setIsBusy(false);
    }
  };

  const handleOpen = () => {
    setErrorMsg(null);
    setUploaded(null);
    setUser(getCurrentUser());
    setHasToken(Boolean(getAccessToken()));
    setModalOpen(true);
  };

  const handleSignInAndUpload = async () => {
    setIsBusy(true);
    setErrorMsg(null);
    setUploaded(null);
    try {
      const result = await googleSignIn();
      setUser(result.user);
      setHasToken(true);
      await performUpload(result.accessToken);
    } catch (err) {
      setIsBusy(false);
      setErrorMsg(
        err instanceof Error && err.message.includes('popup')
          ? 'تم إغلاق أو حظر نافذة تسجيل الدخول. اسمح بالنوافذ المنبثقة وجرّب تاني.'
          : 'تعذّر تسجيل الدخول بحساب Google. جرّب مرة تانية.'
      );
    }
  };

  const handleDirectUpload = async () => {
    const token = getAccessToken();
    if (!token) {
      setHasToken(false);
      setErrorMsg('سجّل دخولك بحساب Google الأول عشان نرفع الملف.');
      return;
    }
    await performUpload(token);
  };

  const handleSignOut = async () => {
    await logout();
    setUser(null);
    setHasToken(false);
    setUploaded(null);
    setErrorMsg(null);
  };

  const cleanName = sanitizeDriveFileName(fileName);

  return (
    <>
      <button
        type="button"
        onClick={handleOpen}
        className={`inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-emerald-600 hover:text-[#0F7652] dark:hover:text-emerald-400 transition-colors cursor-pointer whitespace-nowrap shrink-0 ${className}`}
      >
        <CloudUpload className="w-3.5 h-3.5 shrink-0" />
        <span>{label}</span>
      </button>

      {modalOpen && (
        <div
          className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print"
          role="dialog"
          aria-modal="true"
          aria-labelledby="gdrive-export-title"
        >
          <div className="w-full max-w-md rounded-2xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#121C19] p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 dark:border-slate-800 pb-3.5">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-lg bg-emerald-50 dark:bg-emerald-950/60 text-[#0F7652] dark:text-emerald-400 flex items-center justify-center shrink-0">
                  <CloudUpload className="w-4 h-4" />
                </div>
                <div>
                  <h2
                    id="gdrive-export-title"
                    className="text-base font-bold text-slate-900 dark:text-white"
                  >
                    تصدير إلى Google Drive
                  </h2>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400">
                    حفظ آمن داخل حسابك الخاص
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setModalOpen(false)}
                aria-label="إغلاق نافذة التصدير"
                className="p-1 rounded-md text-slate-400 hover:text-slate-700 dark:hover:text-white cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-2 text-xs text-slate-600 dark:text-slate-300">
              <p className="leading-relaxed">{description}</p>
              <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] px-3 py-2.5 space-y-1">
                <span className="block text-[11px] text-slate-500 dark:text-slate-400">اسم الملف:</span>
                <FormattedFileName
                  name={cleanName}
                  className="font-semibold text-slate-800 dark:text-slate-100 leading-snug"
                />
              </div>
            </div>

            {user && hasToken && (
              <div className="flex items-center justify-between gap-2 rounded-lg border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/60 dark:bg-emerald-950/30 px-3 py-2 text-xs">
                <span className="text-emerald-900 dark:text-emerald-200 truncate">
                  متصل: {user.email || user.displayName || 'حساب Google'}
                </span>
                <button
                  type="button"
                  onClick={handleSignOut}
                  className="inline-flex items-center gap-1 text-slate-600 dark:text-slate-300 hover:text-red-600 shrink-0 cursor-pointer"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  <span>خروج</span>
                </button>
              </div>
            )}

            {errorMsg && (
              <div
                role="alert"
                className="rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50/70 dark:bg-red-950/30 px-3 py-2.5 text-xs text-red-800 dark:text-red-200 flex items-start gap-2"
              >
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{errorMsg}</span>
              </div>
            )}

            {uploaded && (
              <div
                role="status"
                className="rounded-lg border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 px-3.5 py-3 space-y-2 text-xs text-emerald-900 dark:text-emerald-200"
              >
                <div className="flex items-start gap-2">
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 dark:text-emerald-400 shrink-0 mt-0.5" />
                  <p className="font-semibold">
                    تم رفع الملف <FormattedFileName name={uploaded.name} className="break-all" /> بنجاح على Google Drive!
                  </p>
                </div>
                <a
                  href={uploaded.webViewLink}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 font-bold text-[#0F7652] dark:text-emerald-300 hover:underline"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>فتح الملف في Google Drive</span>
                </a>
              </div>
            )}

            <div className="flex flex-col-reverse sm:flex-row sm:items-center sm:justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setModalOpen(false)}
                className="rounded-lg border border-slate-300 dark:border-slate-700 px-4 py-2 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 cursor-pointer"
              >
                {uploaded ? 'إغلاق' : 'إلغاء'}
              </button>

              {!uploaded && (
                hasToken ? (
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={handleDirectUpload}
                    className="inline-flex items-center justify-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] disabled:opacity-60 px-5 py-2 text-xs font-semibold text-white cursor-pointer"
                  >
                    {isBusy ? (
                      <>
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                        <span>جاري الرفع...</span>
                      </>
                    ) : (
                      <>
                        <CloudUpload className="w-3.5 h-3.5" />
                        <span>رفع الملف الآن</span>
                      </>
                    )}
                  </button>
                ) : (
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={handleSignInAndUpload}
                    className="inline-flex items-center justify-center gap-2.5 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-[#1A2421] hover:bg-slate-50 dark:hover:bg-[#22302C] disabled:opacity-60 px-4 py-2 text-xs font-semibold text-slate-800 dark:text-slate-100 shadow-sm transition-colors cursor-pointer"
                  >
                    {isBusy ? (
                      <Loader2 className="w-4 h-4 animate-spin text-[#0F7652]" />
                    ) : (
                      <GoogleLogo />
                    )}
                    <span>{isBusy ? 'جاري الاتصال والرفع...' : 'تسجيل الدخول بـ Google والرفع'}</span>
                  </button>
                )
              )}
            </div>
          </div>
        </div>
      )}
    </>
  );
}
