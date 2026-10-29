import React, { useEffect, useState } from 'react';
import type { CSSProperties } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  Bot,
  Check,
  CheckCircle2,
  FileSpreadsheet,
  History,
  MousePointer2,
  Sliders,
  Sparkles,
  X,
} from 'lucide-react';
import type { NavView } from './Sidebar';

interface SpotlightRect {
  top: number;
  left: number;
  right: number;
  bottom: number;
  width: number;
  height: number;
}

interface AdminOnboardingTourProps {
  step: number;
  hasImportedData: boolean;
  hasPricing: boolean;
  hasEstimation: boolean;
  onStepChange: (step: number, view: NavView) => void;
  onSkip: () => void;
  onFinish: () => void;
}

const steps = [
  {
    view: 'dashboard' as NavView,
    icon: Sparkles,
    eyebrow: 'Selamat datang',
    title: 'Siapkan Johen Estimator bersama-sama',
    description: 'Panduan singkat ini membawa Anda dari database kosong sampai hasil estimasi tersimpan. Anda tetap dapat mengklik dan mengisi halaman selama tutorial berjalan.',
    instructions: [
      'Import katalog item dari Excel.',
      'Atur rate dan persentase harga.',
      'Hitung akun dengan AI Estimator.',
      'Simpan hasil ke riwayat.',
    ],
    action: 'Mulai tutorial',
    target: null,
    featureName: 'Alur penggunaan aplikasi',
  },
  {
    view: 'import' as NavView,
    icon: FileSpreadsheet,
    eyebrow: 'Langkah 1',
    title: 'Import database dari Excel',
    description: 'Database item adalah dasar seluruh perhitungan. Mulai dari halaman Import Database yang sudah terbuka.',
    instructions: [
      'Isi nama game dan mata uang, misalnya Valorant dan VP.',
      'Unduh contoh XLS jika belum memiliki format file.',
      'Pilih File Excel / CSV, lalu unggah file Anda.',
      'Periksa data dan klik “Simpan item ke database”.',
    ],
    action: 'Lanjut ke pengaturan harga',
    target: 'import-upload',
    featureName: 'Area upload database Excel',
  },
  {
    view: 'pricing' as NavView,
    icon: Sliders,
    eyebrow: 'Langkah 2',
    title: 'Atur rumus pada Pricing Settings',
    description: 'Tahap ini menentukan bagaimana total currency diubah menjadi harga Rupiah.',
    instructions: [
      'Isi nilai tukar Rupiah untuk 1 currency game.',
      'Atur persentase Low, Medium, dan High.',
      'Pilih metode pembulatan yang diinginkan.',
      'Klik tombol “Simpan Pengaturan”.',
    ],
    action: 'Lanjut ke AI Estimator',
    target: 'pricing-settings',
    featureName: 'Form pengaturan harga',
  },
  {
    view: 'estimator' as NavView,
    icon: Bot,
    eyebrow: 'Langkah 3',
    title: 'Hitung akun dengan AI Estimator',
    description: 'Masukkan daftar item akun. AI akan mencocokkannya dengan database dan menghitung tiga rekomendasi harga.',
    instructions: [
      'Pilih game yang ingin dihitung.',
      'Ketik atau tempel daftar skin dan item akun.',
      'Kirim pesan, lalu periksa item yang dikenali.',
      'Jika hasil sudah benar, klik “Simpan ke History”.',
    ],
    action: 'Lihat Estimation History',
    target: 'estimator-composer',
    featureName: 'Kolom input AI Estimator',
  },
  {
    view: 'history' as NavView,
    icon: History,
    eyebrow: 'Langkah 4',
    title: 'Hasil tersimpan di riwayat',
    description: 'Estimation History menyimpan snapshot item, rumus, dan harga saat estimasi dibuat sehingga hasil lama tidak berubah saat pengaturan baru diterapkan.',
    instructions: [
      'Buka detail untuk melihat rincian perhitungan.',
      'Gunakan duplikat jika ingin menghitung ulang akun serupa.',
      'Tutorial selesai—aplikasi siap digunakan.',
    ],
    action: 'Selesai',
    target: 'history-table',
    featureName: 'Tabel Estimation History',
  },
];

export const AdminOnboardingTour: React.FC<AdminOnboardingTourProps> = ({
  step,
  hasImportedData,
  hasPricing,
  hasEstimation,
  onStepChange,
  onSkip,
  onFinish,
}) => {
  const active = steps[step] ?? steps[0];
  const Icon = active.icon;
  const isWelcome = step === 0;
  const isLast = step === steps.length - 1;
  const [spotlight, setSpotlight] = useState<SpotlightRect | null>(null);
  const [viewportWidth, setViewportWidth] = useState(() => window.innerWidth);
  const stageComplete = step === 1
    ? hasImportedData
    : step === 2
      ? hasPricing
      : step >= 3
        ? hasEstimation
        : false;

  const goTo = (nextStep: number) => {
    const target = steps[nextStep];
    if (target) onStepChange(nextStep, target.view);
  };

  useEffect(() => {
    if (!active.target) {
      setSpotlight(null);
      return;
    }

    let targetElement: HTMLElement | null = null;
    let frame = 0;

    const measureTarget = () => {
      if (!targetElement) return;
      const rect = targetElement.getBoundingClientRect();
      const padding = 10;
      const top = Math.max(8, rect.top - padding);
      const left = Math.max(8, rect.left - padding);
      const right = Math.min(window.innerWidth - 8, rect.right + padding);
      const bottom = Math.min(window.innerHeight - 8, rect.bottom + padding);
      setViewportWidth(window.innerWidth);
      setSpotlight({ top, left, right, bottom, width: right - left, height: bottom - top });
    };

    const findAndMeasure = () => {
      targetElement = document.querySelector<HTMLElement>(`[data-tour-target="${active.target}"]`);
      if (!targetElement) {
        setSpotlight(null);
        return;
      }
      targetElement.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
      frame = window.requestAnimationFrame(measureTarget);
    };

    const timer = window.setTimeout(findAndMeasure, 180);
    const handleViewportChange = () => {
      window.cancelAnimationFrame(frame);
      frame = window.requestAnimationFrame(measureTarget);
    };
    window.addEventListener('resize', handleViewportChange);
    document.addEventListener('scroll', handleViewportChange, true);

    return () => {
      window.clearTimeout(timer);
      window.cancelAnimationFrame(frame);
      window.removeEventListener('resize', handleViewportChange);
      document.removeEventListener('scroll', handleViewportChange, true);
    };
  }, [active.target]);

  const getCardStyle = (): CSSProperties | undefined => {
    if (isWelcome || viewportWidth < 640) return undefined;
    if (!spotlight) return { right: 20, bottom: 16 };
    const cardWidth = 390;
    const gap = 18;
    const availableRight = window.innerWidth - spotlight.right;
    if (availableRight >= cardWidth + gap) {
      return { left: spotlight.right + gap, top: Math.max(16, Math.min(spotlight.top, window.innerHeight - 570)) };
    }
    if (spotlight.left >= cardWidth + gap) {
      return { left: spotlight.left - cardWidth - gap, top: Math.max(16, Math.min(spotlight.top, window.innerHeight - 570)) };
    }
    if (spotlight.top >= 540) {
      return { left: Math.max(16, window.innerWidth - cardWidth - 20), bottom: window.innerHeight - spotlight.top + gap };
    }
    if (window.innerHeight - spotlight.bottom >= 540) {
      return { left: Math.max(16, window.innerWidth - cardWidth - 20), top: spotlight.bottom + gap };
    }
    return { right: 20, top: 16 };
  };

  const overlayClass = 'fixed z-[70] bg-slate-950/70 backdrop-blur-[1px] transition-all duration-300';
  const cardStyle = getCardStyle();

  return (
    <>
      {isWelcome ? (
        <div className="fixed inset-0 z-[70] bg-slate-950/70 backdrop-blur-[2px]" aria-hidden="true" />
      ) : spotlight ? (
        <div aria-hidden="true">
          <div className={overlayClass} style={{ left: 0, right: 0, top: 0, height: spotlight.top }} />
          <div className={overlayClass} style={{ left: 0, top: spotlight.top, width: spotlight.left, height: spotlight.height }} />
          <div className={overlayClass} style={{ left: spotlight.right, right: 0, top: spotlight.top, height: spotlight.height }} />
          <div className={overlayClass} style={{ left: 0, right: 0, top: spotlight.bottom, bottom: 0 }} />
          <div
            className="pointer-events-none fixed z-[72] rounded-2xl border-2 border-blue-400 transition-all duration-300"
            style={{ top: spotlight.top, left: spotlight.left, width: spotlight.width, height: spotlight.height, boxShadow: '0 0 0 4px rgba(96,165,250,.3), 0 0 32px rgba(59,130,246,.65)' }}
          />
          <div
            className="pointer-events-none fixed z-[73] inline-flex items-center gap-2 rounded-full bg-blue-600 px-3 py-1.5 text-[10px] font-bold text-white shadow-lg"
            style={{ left: Math.max(12, spotlight.left), top: spotlight.top > 48 ? spotlight.top - 40 : spotlight.top + 12 }}
          >
            <span className="relative flex h-2 w-2"><span className="absolute inline-flex h-full w-full animate-ping rounded-full bg-white opacity-75" /><span className="relative inline-flex h-2 w-2 rounded-full bg-white" /></span>
            <MousePointer2 className="h-3.5 w-3.5" />
            Sedang dijelaskan: {active.featureName}
          </div>
        </div>
      ) : (
        <div className="fixed inset-0 z-[70] bg-slate-950/70 backdrop-blur-[2px]" aria-hidden="true" />
      )}
      <section
        role="dialog"
        aria-modal={isWelcome}
        aria-labelledby="admin-onboarding-title"
        style={cardStyle}
        className={`fixed z-[80] max-h-[calc(100vh-2rem)] overflow-y-auto border border-blue-100 bg-white shadow-2xl ${isWelcome ? 'left-1/2 top-1/2 w-[calc(100%-2rem)] max-w-lg -translate-x-1/2 -translate-y-1/2 rounded-3xl' : 'bottom-4 left-4 right-4 rounded-2xl sm:bottom-auto sm:left-auto sm:right-auto sm:w-[390px]'}`}
      >
        <div className="h-1 bg-slate-100">
          <div className="h-full bg-gradient-to-r from-blue-500 to-indigo-500 transition-all" style={{ width: `${((step + 1) / steps.length) * 100}%` }} />
        </div>

        <div className="p-5 sm:p-6">
          {!isWelcome && (
            <div className="mb-4 flex items-center gap-2 rounded-xl border border-blue-100 bg-blue-50 px-3 py-2 text-[10px] font-semibold text-blue-700">
              <MousePointer2 className="h-4 w-4 shrink-0" />
              <span>Fitur aktif: <strong>{active.featureName}</strong></span>
            </div>
          )}
          <div className="flex items-start justify-between gap-4">
            <div className="flex min-w-0 items-start gap-3">
              <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-50 text-blue-600 ring-1 ring-blue-100"><Icon className="h-5 w-5" /></span>
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-[10px] font-bold uppercase tracking-[0.16em] text-blue-600">{active.eyebrow}</span>
                  {!isWelcome && (
                    <span className={`inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-[9px] font-bold ${stageComplete ? 'bg-emerald-50 text-emerald-700' : 'bg-slate-100 text-slate-500'}`}>
                      {stageComplete ? <Check className="h-2.5 w-2.5" /> : null}
                      {stageComplete ? 'Sudah dilakukan' : 'Belum selesai'}
                    </span>
                  )}
                </div>
                <h2 id="admin-onboarding-title" className="mt-1 text-base font-extrabold leading-6 text-slate-900">{active.title}</h2>
              </div>
            </div>
            <button type="button" onClick={onSkip} aria-label="Lewati tutorial" title="Lewati tutorial" className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"><X className="h-4 w-4" /></button>
          </div>

          <p className="mt-4 text-[11px] leading-5 text-slate-600">{active.description}</p>

          <ol className="mt-4 space-y-2.5 rounded-xl border border-slate-100 bg-slate-50/70 p-3.5">
            {active.instructions.map((instruction, index) => (
              <li key={instruction} className="flex items-start gap-2.5 text-[11px] leading-4 text-slate-600">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-full bg-white text-[9px] font-bold text-blue-600 shadow-xs ring-1 ring-slate-200">{index + 1}</span>
                <span className="pt-0.5">{instruction}</span>
              </li>
            ))}
          </ol>

          <div className="mt-5 flex items-center justify-between gap-3">
            <button type="button" onClick={onSkip} className="text-[11px] font-semibold text-slate-400 transition-colors hover:text-slate-700">Lewati tutorial</button>
            <div className="flex items-center gap-2">
              {step > 0 && (
                <button type="button" onClick={() => goTo(step - 1)} className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-3 py-2 text-[11px] font-semibold text-slate-600 hover:bg-slate-50"><ArrowLeft className="h-3.5 w-3.5" />Sebelumnya</button>
              )}
              <button type="button" onClick={() => isLast ? onFinish() : goTo(step + 1)} className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-3.5 py-2 text-[11px] font-bold text-white shadow-sm hover:bg-blue-700">
                {isLast && <CheckCircle2 className="h-3.5 w-3.5" />}
                {active.action}
                {!isLast && <ArrowRight className="h-3.5 w-3.5" />}
              </button>
            </div>
          </div>

          <div className="mt-4 flex items-center justify-center gap-1.5" aria-label={`Tahap ${step + 1} dari ${steps.length}`}>
            {steps.map((_, index) => <span key={index} className={`h-1.5 rounded-full transition-all ${index === step ? 'w-5 bg-blue-600' : index < step ? 'w-1.5 bg-emerald-400' : 'w-1.5 bg-slate-200'}`} />)}
          </div>
        </div>
      </section>
    </>
  );
};
