import React, { useState, useRef, useEffect } from "react";
import { doc, setDoc, addDoc, collection, serverTimestamp } from "firebase/firestore";
import {
  Building2,
  Upload,
  X,
  Save,
  Trash2,
  CheckCircle2,
  AlertTriangle,
  Link as LinkIcon,
  Image as ImageIcon,
} from "lucide-react";
import { db, auth } from "../lib/firebase";

export const MAX_LOGO_DATA_LENGTH = 550000;

/**
 * Safely constructs an image `src` for a logo path or Data URL without breaking `data:`/`blob:` URIs.
 */
export function getLogoSrc(logo?: string | null, timestamp?: number): string {
  if (!logo) return "";
  const trimmed = logo.trim();
  if (!trimmed) return "";
  if (trimmed.startsWith("data:") || trimmed.startsWith("blob:")) {
    return trimmed;
  }
  if (!timestamp) return trimmed;
  return `${trimmed}${trimmed.includes("?") ? "&" : "?"}t=${timestamp}`;
}

/**
 * Resizes and compresses a logo image file into a Firestore-safe Data URL while preserving transparency.
 */
export async function compressLogoFile(file: File): Promise<string> {
  if (!file.type.startsWith("image/")) {
    throw new Error("INVALID_TYPE");
  }
  if (file.size > 5 * 1024 * 1024) {
    throw new Error("FILE_TOO_LARGE");
  }

  // Keep small SVGs crisp directly
  if (file.type === "image/svg+xml") {
    const svgDataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ""));
      reader.onerror = () => reject(new Error("READ_FAILED"));
      reader.readAsDataURL(file);
    });
    if (svgDataUrl.length <= MAX_LOGO_DATA_LENGTH) {
      return svgDataUrl;
    }
  }

  const rawDataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ""));
    reader.onerror = () => reject(new Error("READ_FAILED"));
    reader.readAsDataURL(file);
  });

  // Load into an HTMLImageElement for canvas scaling
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error("IMAGE_DECODE_FAILED"));
    el.src = rawDataUrl;
  });

  const renderCanvas = (maxDim: number, mime: string, quality?: number): string => {
    const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
    const width = Math.max(1, Math.round(img.width * scale));
    const height = Math.max(1, Math.round(img.height * scale));
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext("2d");
    if (!ctx) return rawDataUrl;
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);
    return quality !== undefined ? canvas.toDataURL(mime, quality) : canvas.toDataURL(mime);
  };

  // Prefer WebP (preserves alpha & small size), fallback to PNG, then JPEG if still huge
  const attempts: Array<() => string> = [
    () => renderCanvas(512, "image/webp", 0.9),
    () => renderCanvas(512, "image/png"),
    () => renderCanvas(384, "image/webp", 0.82),
    () => renderCanvas(320, "image/png"),
    () => renderCanvas(320, "image/jpeg", 0.85),
  ];

  for (const attempt of attempts) {
    try {
      const result = attempt();
      if (result && result.startsWith("data:image/") && result.length <= MAX_LOGO_DATA_LENGTH) {
        return result;
      }
    } catch {
      // try next attempt
    }
  }

  throw new Error("COMPRESSED_TOO_LARGE");
}

interface CompanyLogoModalProps {
  isOpen: boolean;
  onClose: () => void;
  lang: "ar" | "en";
  currentLogo: string;
  logoTimestamp?: number;
  companyName: string;
  currentUser?: { id?: string; username?: string; displayName?: string } | null;
  onLogoSaved: (logoPath: string) => void;
}

export const CompanyLogoModal: React.FC<CompanyLogoModalProps> = ({
  isOpen,
  onClose,
  lang,
  currentLogo,
  logoTimestamp,
  companyName,
  currentUser,
  onLogoSaved,
}) => {
  const [mode, setMode] = useState<"upload" | "url">("upload");
  const [draftLogo, setDraftLogo] = useState<string>("");
  const [urlInput, setUrlInput] = useState<string>("");
  const [processing, setProcessing] = useState(false);
  const [saving, setSaving] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [previewBroken, setPreviewBroken] = useState(false);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; message: string } | null>(
    null
  );
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (isOpen) {
      setDraftLogo("");
      setUrlInput(
        currentLogo && !currentLogo.startsWith("data:") ? currentLogo : ""
      );
      setPreviewBroken(false);
      setFeedback(null);
      setMode("upload");
    }
  }, [isOpen, currentLogo]);

  if (!isOpen) return null;

  const isAr = lang === "ar";
  const effectivePreview =
    draftLogo || (mode === "url" && urlInput.trim() ? urlInput.trim() : getLogoSrc(currentLogo, logoTimestamp));

  const handleFile = async (file: File | undefined | null) => {
    if (!file) return;
    setProcessing(true);
    setFeedback(null);
    setPreviewBroken(false);
    try {
      const dataUrl = await compressLogoFile(file);
      setDraftLogo(dataUrl);
    } catch (err: any) {
      const code = err?.message;
      let msg = isAr ? "تعذر قراءة الصورة، يرجى اختيار ملف آخر." : "Could not process image. Please pick another file.";
      if (code === "INVALID_TYPE") {
        msg = isAr ? "يرجى اختيار ملف صورة صالح (PNG, JPG, WebP, SVG)." : "Please select a valid image file (PNG, JPG, WebP, SVG).";
      } else if (code === "FILE_TOO_LARGE" || code === "COMPRESSED_TOO_LARGE") {
        msg = isAr ? "حجم الصورة كبير جداً، يرجى اختيار صورة أصغر من 5 ميجابايت." : "Image is too large. Please pick an image under 5MB.";
      }
      setFeedback({ type: "error", message: msg });
    } finally {
      setProcessing(false);
    }
  };

  const persistLogo = async (newLogoPath: string) => {
    setSaving(true);
    setFeedback(null);
    try {
      await setDoc(
        doc(db, "settings", "config"),
        {
          logoPath: newLogoPath,
          updatedAt: serverTimestamp(),
        },
        { merge: true }
      );

      try {
        await addDoc(collection(db, "system_logs"), {
          action: newLogoPath ? "COMPANY_LOGO_UPDATED" : "COMPANY_LOGO_REMOVED",
          userId: currentUser?.id || auth.currentUser?.uid || "system",
          username: currentUser?.username || currentUser?.displayName || auth.currentUser?.email || "Admin",
          details: newLogoPath ? "Updated company logo from main page" : "Removed company logo",
          entity: "settings",
          timestamp: serverTimestamp(),
        });
      } catch {
        // Non-blocking audit log
      }

      onLogoSaved(newLogoPath);
      setFeedback({
        type: "success",
        message: newLogoPath
          ? isAr
            ? "تم تحديث شعار الشركة وحفظه بنجاح"
            : "Company logo updated and saved"
          : isAr
            ? "تمت إزالة شعار الشركة والعودة للأيقونة الافتراضية"
            : "Company logo removed",
      });
      setTimeout(() => {
        onClose();
      }, 650);
    } catch (err: any) {
      console.error("Error saving company logo:", err);
      setFeedback({
        type: "error",
        message: isAr
          ? `فشل حفظ الشعار: ${err?.message || ""}`
          : `Failed to save logo: ${err?.message || ""}`,
      });
    } finally {
      setSaving(false);
    }
  };

  const handleSave = async () => {
    const candidate = mode === "url" ? urlInput.trim() : draftLogo;
    if (!candidate) {
      setFeedback({
        type: "error",
        message: isAr ? "يرجى اختيار صورة أو إدخال رابط للشعار أولاً." : "Please select an image or enter a logo URL first.",
      });
      return;
    }
    if (mode === "url" && !/^https?:\/\//i.test(candidate) && !candidate.startsWith("/")) {
      setFeedback({
        type: "error",
        message: isAr ? "يرجى إدخال رابط صورة يبدأ بـ https://" : "Please enter a valid URL starting with https://",
      });
      return;
    }
    if (candidate.length > MAX_LOGO_DATA_LENGTH) {
      setFeedback({
        type: "error",
        message: isAr ? "حجم الشعار أكبر من الحد المسموح به." : "Logo exceeds maximum allowed size.",
      });
      return;
    }
    await persistLogo(candidate);
  };

  const handleRemoveLogo = async () => {
    await persistLogo("");
  };

  const hasChanges = mode === "url" ? Boolean(urlInput.trim() && urlInput.trim() !== currentLogo) : Boolean(draftLogo);

  return (
    <div
      className="fixed inset-0 z-[100] bg-slate-950/70 backdrop-blur-sm flex items-center justify-center p-4"
      dir={isAr ? "rtl" : "ltr"}
      onClick={(e) => {
        if (e.target === e.currentTarget && !saving) onClose();
      }}
    >
      <div className="bg-white rounded-3xl sm:rounded-[2rem] shadow-2xl border border-slate-100 w-full max-w-xl max-h-[92dvh] flex flex-col overflow-hidden animate-in fade-in-0 zoom-in-95 duration-200">
        {/* Header */}
        <div className="px-5 sm:px-6 py-4 sm:py-5 bg-slate-950 text-white flex items-center justify-between shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-300 shrink-0">
              <ImageIcon size={20} />
            </div>
            <div className="min-w-0">
              <h3 className="text-base sm:text-lg font-black leading-tight truncate">
                {isAr ? "تغيير شعار الشركة" : "Change Company Logo"}
              </h3>
              <p className="text-xs text-slate-400 font-medium line-clamp-1">
                {isAr
                  ? "يظهر الشعار في الصفحة الرئيسية والشريط العلوي والفواتير وشاشة الدخول"
                  : "Shown on the main page, header, invoices, and login screen"}
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            disabled={saving}
            className="min-w-[40px] min-h-[40px] p-2 rounded-xl text-slate-400 hover:text-white hover:bg-white/10 transition-colors flex items-center justify-center shrink-0"
            aria-label={isAr ? "إغلاق" : "Close"}
          >
            <X size={20} />
          </button>
        </div>

        <div className="p-4 sm:p-6 space-y-5 overflow-y-auto flex-1">
          {/* Dual Live Preview */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="rounded-2xl bg-slate-950 p-4 flex flex-col items-center justify-center gap-2 border border-slate-800 min-h-[128px]">
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">
                {isAr ? "معاينة الصفحة الرئيسية" : "Home Preview"}
              </span>
              {effectivePreview && !previewBroken ? (
                <img
                  src={effectivePreview}
                  alt="Dark Preview"
                  className="max-h-16 max-w-full object-contain drop-shadow-md"
                  onError={() => setPreviewBroken(true)}
                />
              ) : (
                <Building2 size={44} className="text-white/25" />
              )}
            </div>

            <div className="rounded-2xl bg-slate-50 p-4 flex flex-col items-center justify-center gap-2 border border-slate-200 min-h-[128px]">
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">
                {isAr ? "الشريط العلوي والفاتورة" : "Header & Invoice"}
              </span>
              <div className="flex items-center gap-2">
                {effectivePreview && !previewBroken ? (
                  <img
                    src={effectivePreview}
                    alt="Light Preview"
                    className="max-h-14 max-w-[110px] object-contain"
                    onError={() => setPreviewBroken(true)}
                  />
                ) : (
                  <div className="w-10 h-10 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
                    <Building2 size={20} />
                  </div>
                )}
                <span className="text-xs font-black text-slate-800 truncate max-w-[90px]">
                  {companyName || "SAM ERP"}
                </span>
              </div>
            </div>
          </div>

          {/* Mode Tabs */}
          <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-xl">
            <button
              type="button"
              onClick={() => {
                setMode("upload");
                setFeedback(null);
              }}
              className={`py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all ${
                mode === "upload"
                  ? "bg-white text-indigo-600 shadow-sm"
                  : "text-slate-500 hover:text-slate-800"
              }`}
            >
              <Upload size={15} />
              {isAr ? "رفع صورة من الجهاز" : "Upload from Device"}
            </button>
            <button
              type="button"
              onClick={() => {
                setMode("url");
                setFeedback(null);
              }}
              className={`py-2 px-3 rounded-lg text-xs font-black flex items-center justify-center gap-2 transition-all ${
                mode === "url"
                  ? "bg-white text-indigo-600 shadow-sm"
                  : "text-slate-500 hover:text-slate-800"
              }`}
            >
              <LinkIcon size={15} />
              {isAr ? "رابط صورة مباشر" : "Direct Image URL"}
            </button>
          </div>

          {/* Upload or URL Area */}
          {mode === "upload" ? (
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setDragging(true);
              }}
              onDragLeave={() => setDragging(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDragging(false);
                const f = e.dataTransfer.files?.[0];
                handleFile(f);
              }}
              onClick={() => fileInputRef.current?.click()}
              className={`border-2 border-dashed rounded-2xl p-6 text-center cursor-pointer transition-all ${
                dragging
                  ? "border-indigo-500 bg-indigo-50/70"
                  : "border-slate-200 hover:border-indigo-400 hover:bg-slate-50"
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept="image/png,image/jpeg,image/webp,image/svg+xml,image/gif"
                className="hidden"
                onChange={(e) => {
                  handleFile(e.target.files?.[0]);
                  e.target.value = "";
                }}
              />
              <div className="w-12 h-12 mx-auto mb-3 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                {processing ? (
                  <div className="w-5 h-5 border-2 border-indigo-600 border-t-transparent rounded-full animate-spin" />
                ) : (
                  <Upload size={22} />
                )}
              </div>
              <p className="text-sm font-black text-slate-800">
                {processing
                  ? isAr
                    ? "جاري تجهيز الصورة..."
                    : "Preparing image..."
                  : isAr
                    ? "اضغط لاختيار شعار الشركة أو اسحب الصورة هنا"
                    : "Click to select your logo or drag & drop here"}
              </p>
              <p className="text-xs text-slate-400 mt-1 font-medium">
                {isAr
                  ? "يدعم PNG (خلفية شفافة) و JPG و WebP و SVG — يتم الضغط والحفظ تلقائياً"
                  : "Supports PNG (transparent), JPG, WebP, SVG — optimized automatically"}
              </p>
            </div>
          ) : (
            <div className="space-y-2">
              <label className="text-xs font-black text-slate-500">
                {isAr ? "رابط صورة الشعار (HTTPS)" : "Logo Image URL (HTTPS)"}
              </label>
              <input
                type="url"
                dir="ltr"
                value={urlInput}
                onChange={(e) => {
                  setUrlInput(e.target.value);
                  setPreviewBroken(false);
                }}
                placeholder="https://example.com/company-logo.png"
                className="w-full p-3.5 rounded-xl bg-slate-50 border border-slate-200 focus:border-indigo-500 focus:bg-white outline-none text-sm font-semibold"
              />
            </div>
          )}

          {/* Feedback Banner */}
          {feedback && (
            <div
              className={`p-3.5 rounded-xl text-xs font-bold flex items-center gap-2.5 ${
                feedback.type === "success"
                  ? "bg-emerald-50 text-emerald-700 border border-emerald-200"
                  : "bg-rose-50 text-rose-700 border border-rose-200"
              }`}
            >
              {feedback.type === "success" ? (
                <CheckCircle2 size={16} className="shrink-0" />
              ) : (
                <AlertTriangle size={16} className="shrink-0" />
              )}
              <span>{feedback.message}</span>
            </div>
          )}

          {/* Actions */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100">
            {currentLogo ? (
              <button
                type="button"
                onClick={handleRemoveLogo}
                disabled={saving || processing}
                className="px-4 py-2.5 rounded-xl text-xs font-black text-rose-600 bg-rose-50 hover:bg-rose-100 transition-all flex items-center gap-2 disabled:opacity-50"
              >
                <Trash2 size={15} />
                {isAr ? "إزالة الشعار" : "Remove Logo"}
              </button>
            ) : (
              <div />
            )}

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                disabled={saving}
                className="px-4 py-2.5 rounded-xl text-xs font-black text-slate-600 bg-slate-100 hover:bg-slate-200 transition-all"
              >
                {isAr ? "إلغاء" : "Cancel"}
              </button>
              <button
                type="button"
                onClick={handleSave}
                disabled={saving || processing || !hasChanges}
                className="px-5 py-2.5 rounded-xl text-xs font-black text-white bg-indigo-600 hover:bg-indigo-700 shadow-lg shadow-indigo-200 transition-all flex items-center gap-2 disabled:opacity-50"
              >
                {saving ? (
                  <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin" />
                ) : (
                  <Save size={15} />
                )}
                {isAr ? "حفظ الشعار" : "Save Logo"}
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
