import { useState } from 'react';
import { createPortal } from 'react-dom';
import { Download, Share, PlusSquare, WifiOff, X } from 'lucide-react';
import { usePWAInstall, useOnlineStatus } from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  compact?: boolean;
}

export function PWAInstallButton({ compact = false }: PWAInstallButtonProps) {
  const { canInstallDirectly, isInstalled, isIOS, installApp } = usePWAInstall();
  const [showInstructions, setShowInstructions] = useState(false);

  if (isInstalled) return null;

  const handleClick = async () => {
    if (canInstallDirectly) {
      await installApp();
      return;
    }
    setShowInstructions(true);
  };

  return (
    <>
      {compact ? (
        <button
          type="button"
          onClick={handleClick}
          aria-label="تثبيت التطبيق على الجهاز"
          className="p-2 rounded-lg text-[#0F7652] dark:text-emerald-300 hover:bg-emerald-50 dark:hover:bg-emerald-950/50 transition-colors cursor-pointer"
        >
          <Download className="w-5 h-5" />
        </button>
      ) : (
        <button
          type="button"
          onClick={handleClick}
          className="w-full flex items-center justify-between gap-2 rounded-lg border border-emerald-700/25 dark:border-emerald-500/30 bg-emerald-50 dark:bg-emerald-950/40 px-3.5 py-2 text-xs font-semibold text-[#0F7652] dark:text-emerald-300 hover:bg-emerald-100/80 dark:hover:bg-emerald-900/50 transition-colors whitespace-nowrap cursor-pointer"
        >
          <span className="truncate">تثبيت التطبيق أوفلاين</span>
          <Download className="w-4 h-4 shrink-0" />
        </button>
      )}

      {showInstructions &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/55 backdrop-blur-[2px] no-print"
            onClick={(e) => {
              if (e.target === e.currentTarget) setShowInstructions(false);
            }}
          >
            <div
              role="dialog"
              aria-modal="true"
              aria-labelledby="pwa-install-title"
              className="w-full max-w-md rounded-2xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#141F1B] p-6 shadow-2xl space-y-4"
            >
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h2 id="pwa-install-title" className="font-display text-lg font-extrabold text-slate-900 dark:text-white">
                    إزاي تثبّت إكسل بالمصري على جهازك؟
                  </h2>
                  <p className="text-xs text-slate-600 dark:text-slate-300 mt-1 leading-relaxed">
                    بعد التثبيت التطبيق بيشتغل معاك بالكامل من غير أي إنترنت نهائياً، كل المعادلات والأمثلة والمعمل متخزنين عندك.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setShowInstructions(false)}
                  aria-label="إغلاق النافذة"
                  className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              {isIOS ? (
                <ol className="space-y-2.5 text-sm text-slate-700 dark:text-slate-200">
                  <li className="flex items-start gap-2.5 rounded-xl bg-slate-50 dark:bg-[#1B2A24] p-3 border border-slate-200 dark:border-slate-800">
                    <Share className="w-4 h-4 mt-0.5 text-[#0F7652] dark:text-emerald-300 shrink-0" />
                    <span>
                      دوس على زرار <strong>المشاركة (Share)</strong> اللي في شريط متصفح Safari تحت أو فوق.
                    </span>
                  </li>
                  <li className="flex items-start gap-2.5 rounded-xl bg-slate-50 dark:bg-[#1B2A24] p-3 border border-slate-200 dark:border-slate-800">
                    <PlusSquare className="w-4 h-4 mt-0.5 text-[#0F7652] dark:text-emerald-300 shrink-0" />
                    <span>
                      اسكرول واختار <strong>إضافة إلى الشاشة الرئيسية (Add to Home Screen)</strong>، وبعدين دوس <strong>إضافة</strong>.
                    </span>
                  </li>
                </ol>
              ) : (
                <ol className="space-y-2.5 text-sm text-slate-700 dark:text-slate-200">
                  <li className="rounded-xl bg-slate-50 dark:bg-[#1B2A24] p-3 border border-slate-200 dark:border-slate-800">
                    على <strong>أندرويد (Chrome)</strong>: دوس على التلات نقط فوق واختار <strong>تثبيت التطبيق</strong> أو <strong>إضافة إلى الشاشة الرئيسية</strong>.
                  </li>
                  <li className="rounded-xl bg-slate-50 dark:bg-[#1B2A24] p-3 border border-slate-200 dark:border-slate-800">
                    على <strong>آيفون (Safari)</strong>: دوس زرار المشاركة <strong>Share</strong> وبعدين <strong>Add to Home Screen</strong>.
                  </li>
                  <li className="rounded-xl bg-slate-50 dark:bg-[#1B2A24] p-3 border border-slate-200 dark:border-slate-800">
                    على <strong>الكمبيوتر</strong>: دوس أيقونة التثبيت الموجودة جوه شريط العنوان في Chrome أو Edge.
                  </li>
                </ol>
              )}

              <button
                type="button"
                onClick={() => setShowInstructions(false)}
                className="w-full rounded-xl bg-[#0F7652] hover:bg-[#0B5D40] text-white py-2.5 text-sm font-bold transition-colors cursor-pointer"
              >
                تمام، فهمت
              </button>
            </div>
          </div>,
          document.body
        )}
    </>
  );
}

export function OfflineIndicator() {
  const isOnline = useOnlineStatus();
  if (isOnline) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="flex items-center justify-center gap-2 bg-amber-100 dark:bg-amber-950/70 border-b border-amber-300/70 dark:border-amber-800 px-4 py-2 text-xs font-semibold text-amber-950 dark:text-amber-100 no-print"
    >
      <WifiOff className="w-3.5 h-3.5 shrink-0" />
      <span>شغال دلوقتي من غير إنترنت — كل المعادلات والأمثلة والمعمل متاحين بالكامل.</span>
    </div>
  );
}
