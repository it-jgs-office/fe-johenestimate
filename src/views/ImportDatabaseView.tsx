/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  FileSpreadsheet,
  Upload,
  Download,
  CheckCircle2,
  AlertCircle,
  AlertTriangle,
  History,
  FileCheck,
  ArrowRight,
  RotateCcw,
  Layers,
  Link2,
  LoaderCircle,
} from 'lucide-react';
import { ImportBatch, User } from '../types';
import { repository } from '../services/repository';
import { api } from '../services/api';
import { useToast } from '../context/ToastContext';

interface ImportDatabaseViewProps {
  currentUser: User;
  onNavigateToItems: () => void;
}

interface ParsedImportRow {
  rowNumber: number;
  game: string;
  category: string;
  rarity: string;
  itemName?: string;
  estimatedCurrency: number;
  isValid: boolean;
  errors: string[];
  isDuplicate: boolean;
  gameIdResolved?: string;
  categoryIdResolved?: string;
  rarityIdResolved?: string;
}

export const ImportDatabaseView: React.FC<ImportDatabaseViewProps> = ({
  currentUser,
  onNavigateToItems,
}) => {
  const { showToast } = useToast();
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [step, setStep] = useState<1 | 2 | 3>(1);
  const [fileName, setFileName] = useState('');
  const [importSource, setImportSource] = useState<'file' | 'spreadsheet'>('file');
  const [isImporting, setIsImporting] = useState(false);
  const [loadingMessage, setLoadingMessage] = useState('');
  const [gameName, setGameName] = useState('');
  const [currencyName, setCurrencyName] = useState('');
  const [spreadsheetUrl, setSpreadsheetUrl] = useState('');
  const [parsedRows, setParsedRows] = useState<ParsedImportRow[]>([]);
  const [previewMatrix, setPreviewMatrix] = useState<unknown[][]>([]);
  const [conflictMode, setConflictMode] = useState<
    'skip_duplicates' | 'update_existing' | 'import_new_only'
  >('update_existing');

  const [importHistory, setImportHistory] = useState<ImportBatch[]>(() =>
    repository.getImportBatches()
  );

  // Download a ready-to-edit Excel template with sample data.
  const handleDownloadTemplate = () => {
    const worksheet = XLSX.utils.aoa_to_sheet([
      ['Kategori', 'Special', 'Heroic', 'Legendary'],
      ['Vandal', 875, 1775, 2175],
      ['Phantom', 875, 1775, 2175],
    ]);
    worksheet['!cols'] = [{ wch: 22 }, { wch: 14 }, { wch: 14 }, { wch: 14 }];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Template Item');
    XLSX.writeFile(workbook, 'johen_item_database_template.xls', { bookType: 'xls' });
    showToast('Contoh XLS Diunduh', 'File Excel berisi format dan contoh data siap diedit.', 'success');
  };

  // Handle File Input
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) void readSpreadsheet(file);
  };

  // Drag and Drop
  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) void readSpreadsheet(file);
  };

  const handleConnectSpreadsheet = async () => {
    if (isImporting) return;
    if (!gameName.trim() || !currencyName.trim() || !spreadsheetUrl.trim()) {
      showToast('Data belum lengkap', 'Masukkan nama game, mata uang, dan link Google Spreadsheet publik.', 'warning');
      return;
    }

    try {
      setIsImporting(true);
      setLoadingMessage('Menyinkronkan spreadsheet ke database...');
      const result = await api<{ created: number; updated: number }>('/catalog/spreadsheet-sources', {
        method: 'POST',
        body: JSON.stringify({ gameName: gameName.trim(), currencyName: currencyName.trim(), spreadsheetUrl: spreadsheetUrl.trim() }),
      });
      await repository.hydrate();
      showToast('Spreadsheet Tersambung', `${result.created + result.updated} item disinkronkan. Perubahan akan diperiksa tiap menit.`, 'success');
      setStep(3);
    } catch (error) {
      showToast('Spreadsheet Gagal Tersambung', error instanceof Error ? error.message : 'Link spreadsheet tidak dapat dibaca.', 'error');
    } finally {
      setIsImporting(false);
      setLoadingMessage('');
    }
  };

  const readSpreadsheet = async (file: File) => {
    if (!gameName.trim() || !currencyName.trim()) {
      showToast('Data game belum lengkap', 'Masukkan nama game dan mata uang sebelum mengunggah data harga.', 'warning');
      return;
    }
    setFileName(file.name);
    try {
      const isExcel = /\.(xlsx|xls)$/i.test(file.name);
      const source = isExcel ? await file.arrayBuffer() : await file.text();
      const workbook = XLSX.read(source, { type: isExcel ? 'array' : 'string' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(firstSheet, { header: 1, defval: '' });
      setPreviewMatrix(matrix);
      processMatrix(matrix);
    } catch {
      showToast('Berkas tidak dapat dibaca', 'Gunakan file Excel (.xlsx/.xls) atau CSV dengan format matriks.', 'error');
    }
  };

  const processMatrix = (matrix: unknown[][]) => {
    if (matrix.length < 2 || matrix[0].length < 2) {
      showToast('Berkas Kosong', 'Berkas harus memiliki kolom Kategori dan minimal satu item.', 'error');
      return;
    }
    const games = repository.getGames();
    const categories = repository.getCategories();
    const rarities = repository.getRarities();
    const existingItems = repository.getItems();
    const columnHeaders = matrix[0].slice(1).map((header) => String(header).trim());
    const rows: ParsedImportRow[] = [];

    matrix.slice(1).forEach((line, rowIndex) => {
      const categoryRaw = String(line[0] ?? '').trim();
      columnHeaders.forEach((headerRaw, rarityIndex) => {
        const rawValue = line[rarityIndex + 1];
        if (!categoryRaw || !headerRaw || rawValue === '' || rawValue === null || rawValue === undefined) return;

        const headerCurrency = /^\s*\d[\d.,\s]*(?:VP)?\s*$/i.test(headerRaw)
          ? Number(headerRaw.replace(/[^\d]/g, ''))
          : 0;
        const isVpColumn = headerCurrency > 0;
        const skinEntries = isVpColumn
          ? String(rawValue)
              .split(/\r?\n/)
              .map((entry) => entry.trim())
              .filter(Boolean)
              .map((entry) => {
                const explicitPrice = entry.match(/^(.*?)\s*=\s*(\d+)\s*$/);
                return {
                  name: (explicitPrice?.[1] ?? entry).trim(),
                  currency: Number(explicitPrice?.[2] ?? headerCurrency),
                };
              })
          : [{ name: headerRaw, currency: Number(String(rawValue).replace(/[^\d]/g, '')) }];

        skinEntries.forEach(({ name, currency }) => {
          if (!name) return;
          const errors = isNaN(currency) || currency <= 0 ? ['Nilai currency harus angka > 0'] : [];
          const matchedGame = games.find((game) => game.name.toLowerCase() === gameName.trim().toLowerCase());
          const matchedCategory = matchedGame ? categories.find((category) => category.gameId === matchedGame.id && category.name.toLowerCase() === categoryRaw.toLowerCase()) : undefined;
          const matchedRarity = matchedGame ? rarities.find((rarity) => rarity.gameId === matchedGame.id && rarity.name.toLowerCase() === name.toLowerCase()) : undefined;
          const isDuplicate = Boolean(matchedGame && matchedCategory && matchedRarity && existingItems.some((item) => item.gameId === matchedGame.id && item.categoryId === matchedCategory.id && item.rarityId === matchedRarity.id));
          rows.push({ rowNumber: rowIndex + 2, game: gameName.trim(), category: categoryRaw, rarity: name, itemName: isVpColumn ? `${categoryRaw} ${name}` : undefined, estimatedCurrency: currency, isValid: errors.length === 0, errors, isDuplicate, gameIdResolved: matchedGame?.id, categoryIdResolved: matchedCategory?.id, rarityIdResolved: matchedRarity?.id });
        });
      });
    });

    if (rows.length === 0) {
      showToast('Data tidak ditemukan', 'Isi nilai currency pada minimal satu kolom item.', 'warning');
      return;
    }

    setParsedRows(rows);
    setStep(2);
    showToast('Berkas Berhasil Dibaca', `${rows.length} harga kategori-item berhasil dimuat untuk diperiksa.`, 'info');
  };

  // Execute Import
  const handleConfirmImport = async () => {
    if (isImporting) return;
    const validRows = parsedRows.filter((row) => row.isValid);
    const failedCount = parsedRows.length - validRows.length;
    if (validRows.length === 0) return;

    try {
      setIsImporting(true);
      setLoadingMessage('Menyimpan item ke database...');
      const result = await api<{ created: number; updated: number; skipped: number }>('/catalog/import', {
        method: 'POST',
        body: JSON.stringify({
          mode: conflictMode,
          currencyName: currencyName.trim(),
          rows: validRows.map(({ game, category, rarity, itemName, estimatedCurrency }) => ({ game, category, rarity, itemName, estimatedCurrency })),
        }),
      });
      await repository.hydrate();
      const successfulCount = result.created + result.updated;

    // Log Batch
    const batch: ImportBatch = {
      id: `BATCH-${Date.now()}`,
      fileName,
      timestamp: new Date().toISOString(),
      totalRows: parsedRows.length,
      successfulRows: successfulCount,
      failedRows: failedCount,
      userId: currentUser.id,
      userName: currentUser.name,
      mode: conflictMode,
    };
    repository.logImportBatch(batch);
    setImportHistory(repository.getImportBatches());

    setStep(3);
      showToast('Impor Selesai!', `${successfulCount} item berhasil diimpor ke database master.`, 'success');
    } catch (error) {
      showToast('Impor Gagal', error instanceof Error ? error.message : 'Data tidak dapat disimpan ke server.', 'error');
    } finally {
      setIsImporting(false);
      setLoadingMessage('');
    }
  };

  const validRowsCount = parsedRows.filter((r) => r.isValid).length;
  const invalidRowsCount = parsedRows.filter((r) => !r.isValid).length;
  const duplicateRowsCount = parsedRows.filter((r) => r.isDuplicate).length;
  const canUpload = Boolean(gameName.trim() && currencyName.trim());
  const previewHeaders = previewMatrix[0] ?? [];
  const previewRows = previewMatrix.slice(1);

  const resetImport = () => {
    setStep(1);
    setFileName('');
    setParsedRows([]);
    setPreviewMatrix([]);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const workflowSteps = [
    { number: 1, title: 'Siapkan data', description: 'Isi identitas dan pilih sumber' },
    { number: 2, title: 'Periksa data', description: 'Cek isi dan aturan duplikat' },
    { number: 3, title: 'Selesai', description: 'Data masuk ke katalog' },
  ];

  return (
    <div className="app-page mx-auto flex-1 max-w-7xl space-y-6 overflow-y-auto p-4 md:p-8">
      {isImporting && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/25 p-4 backdrop-blur-[1px]" role="status" aria-live="polite">
          <div className="w-full max-w-sm rounded-2xl border border-blue-100 bg-white p-6 text-center shadow-xl">
            <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-2xl bg-blue-50 text-blue-600">
              <LoaderCircle className="h-6 w-6 animate-spin" />
            </div>
            <p className="text-sm font-bold text-slate-900">Memproses impor</p>
            <p className="mt-1 text-xs text-slate-500">{loadingMessage}</p>
            <p className="mt-4 text-[11px] text-slate-400">Jangan tutup halaman sampai proses selesai.</p>
          </div>
        </div>
      )}
      <div className="flex flex-col gap-4 border-b border-slate-200 pb-5 sm:flex-row sm:items-center sm:justify-between">
        <div className="max-w-2xl">
          <div className="mb-2 inline-flex items-center gap-1.5 rounded-full border border-blue-100 bg-blue-50 px-2.5 py-1 text-[10px] font-bold uppercase tracking-wider text-blue-700">
            <Layers className="h-3.5 w-3.5" />
            Data Management
          </div>
          <h1 className="flex items-center gap-2 text-xl font-bold tracking-tight text-slate-900 md:text-2xl">
            <FileSpreadsheet className="h-6 w-6 text-emerald-600" />
            Import Database Item
          </h1>
          <p className="mt-1.5 text-xs leading-5 text-slate-500">
            Ikuti tiga tahap berikut untuk menambahkan atau memperbarui banyak harga item sekaligus.
          </p>
        </div>
        {step !== 1 && (
          <button
            type="button"
            onClick={resetImport}
            className="inline-flex items-center gap-2 self-start rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 shadow-2xs transition-colors hover:bg-slate-50 sm:self-auto"
          >
            <RotateCcw className="h-4 w-4" />
            Mulai ulang
          </button>
        )}
      </div>

      <nav aria-label="Tahapan import database" className="rounded-2xl border border-slate-200 bg-white p-3 shadow-2xs sm:p-4">
        <ol className="grid grid-cols-3">
          {workflowSteps.map((item, index) => {
            const isActive = step === item.number;
            const isComplete = step > item.number;
            return (
              <li key={item.number} className="relative flex min-w-0 items-start gap-2 px-1 sm:gap-3 sm:px-3">
                {index < workflowSteps.length - 1 && (
                  <span className={`absolute left-[calc(50%+1rem)] right-[-50%] top-4 h-px sm:left-[calc(50%+1.5rem)] ${isComplete ? 'bg-emerald-400' : 'bg-slate-200'}`} aria-hidden="true" />
                )}
                <span className={`relative z-10 flex h-8 w-8 shrink-0 items-center justify-center rounded-full border text-xs font-bold transition-colors ${isComplete ? 'border-emerald-500 bg-emerald-500 text-white' : isActive ? 'border-blue-600 bg-blue-600 text-white ring-4 ring-blue-50' : 'border-slate-200 bg-slate-50 text-slate-400'}`}>
                  {isComplete ? <CheckCircle2 className="h-4 w-4" /> : item.number}
                </span>
                <span className="min-w-0 pt-0.5">
                  <span className={`block truncate text-[11px] font-bold sm:text-xs ${isActive ? 'text-blue-700' : isComplete ? 'text-emerald-700' : 'text-slate-500'}`}>{item.title}</span>
                  <span className="mt-0.5 hidden text-[10px] text-slate-400 md:block">{item.description}</span>
                </span>
              </li>
            );
          })}
        </ol>
      </nav>

      {step === 1 && (
        <div className="grid items-start gap-5 lg:grid-cols-[minmax(0,1fr)_300px]">
          <section data-tour-target="import-upload" className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs">
            <div className="border-b border-slate-100 px-5 py-4 sm:px-6">
              <h2 className="text-sm font-bold text-slate-900">Siapkan data yang akan diimpor</h2>
              <p className="mt-1 text-[11px] text-slate-500">Lengkapi bagian 1 sampai 3 secara berurutan.</p>
            </div>

            <div className="space-y-7 p-5 sm:p-6">
              <div>
                <div className="mb-3 flex items-center gap-2">
                  <span className="flex h-6 w-6 items-center justify-center rounded-full bg-blue-600 text-[11px] font-bold text-white">1</span>
                  <div>
                    <h3 className="text-xs font-bold text-slate-900">Tentukan tujuan data</h3>
                    <p className="text-[10px] text-slate-500">Semua baris akan dimasukkan ke game dan mata uang ini.</p>
                  </div>
                </div>
                <div className="grid gap-4 sm:grid-cols-2">
                  <label className="block">
                    <span className="mb-1.5 block text-[11px] font-semibold text-slate-700">Nama game <span className="text-rose-500">*</span></span>
                    <input type="text" value={gameName} onChange={(event) => setGameName(event.target.value)} placeholder="Contoh: Valorant" className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none" />
                  </label>
                  <label className="block">
                    <span className="mb-1.5 block text-[11px] font-semibold text-slate-700">Mata uang game <span className="text-rose-500">*</span></span>
                    <input type="text" value={currencyName} onChange={(event) => setCurrencyName(event.target.value)} placeholder="Contoh: VP atau Diamond" className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none" />
                  </label>
                </div>
                {!canUpload && (
                  <div className="mt-3 flex items-start gap-2 rounded-lg bg-amber-50 px-3 py-2.5 text-[10px] leading-4 text-amber-800">
                    <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                    Isi nama game dan mata uang terlebih dahulu agar sumber data dapat diproses.
                  </div>
                )}
              </div>

              <div className="border-t border-slate-100 pt-6">
                <div className="mb-3 flex items-center gap-2">
                  <span className="flex h-6 w-6 items-center justify-center rounded-full bg-blue-600 text-[11px] font-bold text-white">2</span>
                  <div>
                    <h3 className="text-xs font-bold text-slate-900">Pilih sumber data</h3>
                    <p className="text-[10px] text-slate-500">Pilih satu cara yang paling sesuai.</p>
                  </div>
                </div>
                <div className="grid gap-3 sm:grid-cols-2">
                  <button type="button" onClick={() => setImportSource('file')} aria-pressed={importSource === 'file'} className={`rounded-xl border p-3.5 text-left transition-all ${importSource === 'file' ? 'border-blue-500 bg-blue-50/70 ring-2 ring-blue-500/10' : 'border-slate-200 hover:border-slate-300 hover:bg-slate-50'}`}>
                    <div className="flex items-start gap-3">
                      <span className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${importSource === 'file' ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500'}`}><FileSpreadsheet className="h-4 w-4" /></span>
                      <span><span className="block text-xs font-bold text-slate-900">File Excel / CSV</span><span className="mt-1 block text-[10px] leading-4 text-slate-500">Untuk impor satu kali dari perangkat.</span></span>
                    </div>
                  </button>
                  <button type="button" onClick={() => setImportSource('spreadsheet')} aria-pressed={importSource === 'spreadsheet'} className={`rounded-xl border p-3.5 text-left transition-all ${importSource === 'spreadsheet' ? 'border-emerald-500 bg-emerald-50/70 ring-2 ring-emerald-500/10' : 'border-slate-200 hover:border-slate-300 hover:bg-slate-50'}`}>
                    <div className="flex items-start gap-3">
                      <span className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${importSource === 'spreadsheet' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-500'}`}><Link2 className="h-4 w-4" /></span>
                      <span><span className="block text-xs font-bold text-slate-900">Google Spreadsheet</span><span className="mt-1 block text-[10px] leading-4 text-slate-500">Untuk data yang terus disinkronkan.</span></span>
                    </div>
                  </button>
                </div>
              </div>

              <div className="border-t border-slate-100 pt-6">
                <div className="mb-3 flex items-center gap-2">
                  <span className={`flex h-6 w-6 items-center justify-center rounded-full text-[11px] font-bold text-white ${canUpload ? 'bg-blue-600' : 'bg-slate-300'}`}>3</span>
                  <div>
                    <h3 className="text-xs font-bold text-slate-900">{importSource === 'file' ? 'Unggah dan baca file' : 'Hubungkan spreadsheet'}</h3>
                    <p className="text-[10px] text-slate-500">{importSource === 'file' ? 'Sistem akan menampilkan pratinjau sebelum menyimpan.' : 'Pastikan akses link sudah dibuka untuk publik.'}</p>
                  </div>
                </div>

                {importSource === 'file' ? (
                  <div onDragOver={(event) => event.preventDefault()} onDrop={handleDrop} onClick={() => canUpload && fileInputRef.current?.click()} className={`group flex min-h-52 flex-col items-center justify-center rounded-2xl border-2 border-dashed p-6 text-center transition-all ${canUpload ? 'cursor-pointer border-blue-200 bg-blue-50/30 hover:border-blue-500 hover:bg-blue-50/60' : 'cursor-not-allowed border-slate-200 bg-slate-50 opacity-75'}`}>
                    <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept=".csv,.xlsx,.xls" disabled={!canUpload} className="hidden" />
                    <span className={`mb-3 flex h-12 w-12 items-center justify-center rounded-xl ${canUpload ? 'bg-blue-100 text-blue-600 group-hover:scale-105' : 'bg-slate-200 text-slate-400'} transition-transform`}><Upload className="h-6 w-6" /></span>
                    <p className="text-sm font-bold text-slate-900">Tarik file ke sini atau pilih dari perangkat</p>
                    <p className="mt-1 text-[11px] text-slate-500">Mendukung .xlsx, .xls, dan .csv</p>
                    <span className={`mt-4 rounded-lg px-4 py-2 text-xs font-semibold ${canUpload ? 'bg-blue-600 text-white shadow-xs' : 'bg-slate-200 text-slate-400'}`}>{canUpload ? 'Pilih file' : 'Lengkapi bagian 1 dahulu'}</span>
                  </div>
                ) : (
                  <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-4">
                    <label className="mb-1.5 block text-[11px] font-semibold text-slate-700">Link Google Spreadsheet <span className="text-rose-500">*</span></label>
                    <input type="url" value={spreadsheetUrl} onChange={(event) => setSpreadsheetUrl(event.target.value)} placeholder="https://docs.google.com/spreadsheets/d/..." className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-500 focus:outline-none" />
                    <div className="mt-2 flex items-start gap-2 text-[10px] leading-4 text-slate-500"><AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" /><span>Atur akses menjadi <strong className="text-slate-700">Siapa saja yang memiliki link dapat melihat</strong>. Data akan disinkronkan ulang setiap menit.</span></div>
                    <button type="button" onClick={() => void handleConnectSpreadsheet()} disabled={isImporting || !canUpload || !spreadsheetUrl.trim()} className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-xs font-bold text-white transition-colors hover:bg-emerald-700 disabled:bg-slate-200 disabled:text-slate-400 sm:w-auto"><Link2 className="h-4 w-4" />Hubungkan spreadsheet</button>
                  </div>
                )}
              </div>
            </div>
          </section>

          <aside className="space-y-4 lg:sticky lg:top-0">
            <div className="rounded-2xl border border-blue-100 bg-gradient-to-br from-blue-50 to-white p-5 shadow-2xs">
              <div className="mb-3 flex items-center gap-2"><FileCheck className="h-4 w-4 text-blue-600" /><h2 className="text-xs font-bold text-slate-900">Baru pertama kali?</h2></div>
              <ol className="space-y-3 text-[11px] leading-5 text-slate-600">
                <li className="flex gap-2.5"><span className="font-bold text-blue-600">1.</span><span>Unduh template agar susunan kolom langsung benar.</span></li>
                <li className="flex gap-2.5"><span className="font-bold text-blue-600">2.</span><span>Isi kategori di kolom pertama dan nama item di baris teratas.</span></li>
                <li className="flex gap-2.5"><span className="font-bold text-blue-600">3.</span><span>Isi harga pada perpotongan kategori dan item, lalu unggah.</span></li>
              </ol>
              <button type="button" onClick={handleDownloadTemplate} className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-xl border border-blue-200 bg-white px-3 py-2.5 text-xs font-bold text-blue-700 transition-colors hover:bg-blue-50"><Download className="h-4 w-4" />Unduh contoh XLS</button>
            </div>

            <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs">
              <div className="border-b border-slate-100 px-4 py-3"><h3 className="text-[11px] font-bold text-slate-800">Contoh susunan file</h3></div>
              <div className="overflow-x-auto p-4">
                <table className="w-full min-w-56 text-[9px]">
                  <thead><tr className="text-slate-500"><th className="border border-slate-200 bg-slate-50 p-2 text-left">Kategori</th><th className="border border-slate-200 bg-slate-50 p-2 text-center">Special</th><th className="border border-slate-200 bg-slate-50 p-2 text-center">Legendary</th></tr></thead>
                  <tbody><tr><td className="border border-slate-200 p-2 font-semibold">Vandal</td><td className="border border-slate-200 p-2 text-center">875</td><td className="border border-slate-200 p-2 text-center">2175</td></tr><tr><td className="border border-slate-200 p-2 font-semibold">Phantom</td><td className="border border-slate-200 p-2 text-center">875</td><td className="border border-slate-200 p-2 text-center">2175</td></tr></tbody>
                </table>
              </div>
            </div>
          </aside>
        </div>
      )}

      {/* STEP 2: Preview & Validation */}
      {step === 2 && (
        <div className="space-y-6">
          <div className="flex flex-col gap-3 rounded-2xl border border-blue-100 bg-blue-50/60 p-4 sm:flex-row sm:items-center sm:justify-between sm:p-5">
            <div className="flex items-start gap-3">
              <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white"><FileCheck className="h-5 w-5" /></span>
              <div>
                <h2 className="text-sm font-bold text-slate-900">Periksa data sebelum disimpan</h2>
                <p className="mt-1 text-[11px] leading-4 text-slate-500">Pastikan jumlah data sudah sesuai, lalu tentukan tindakan untuk item yang sudah ada.</p>
              </div>
            </div>
            <div className="rounded-xl border border-blue-100 bg-white px-3 py-2 text-[10px] text-slate-500 sm:text-right">
              <span className="block font-semibold text-slate-700">File terpilih</span>
              <span className="block max-w-56 truncate font-mono text-blue-700">{fileName}</span>
            </div>
          </div>

          {/* Summary KPI Cards */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 text-center">
            <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
              <span className="text-[10px] text-slate-500 uppercase tracking-wider block">Total item</span>
              <span className="font-mono font-bold text-lg text-slate-900 dark:text-slate-100">
                {parsedRows.length}
              </span>
            </div>
            <div className="p-3.5 rounded-xl border border-emerald-200 dark:border-emerald-900 bg-emerald-50/40 dark:bg-emerald-950/30">
              <span className="text-[10px] text-emerald-700 dark:text-emerald-400 uppercase tracking-wider block">Siap diimpor</span>
              <span className="font-mono font-bold text-lg text-emerald-800 dark:text-emerald-200">
                {validRowsCount}
              </span>
            </div>
            <div className="p-3.5 rounded-xl border border-rose-200 dark:border-rose-900 bg-rose-50/40 dark:bg-rose-950/30">
              <span className="text-[10px] text-rose-700 dark:text-rose-400 uppercase tracking-wider block">Perlu diperbaiki</span>
              <span className="font-mono font-bold text-lg text-rose-800 dark:text-rose-200">
                {invalidRowsCount}
              </span>
            </div>
            <div className="p-3.5 rounded-xl border border-amber-200 dark:border-amber-900 bg-amber-50/40 dark:bg-amber-950/30">
              <span className="text-[10px] text-amber-700 dark:text-amber-400 uppercase tracking-wider block">Duplikat Terdeteksi</span>
              <span className="font-mono font-bold text-lg text-amber-800 dark:text-amber-200">
                {duplicateRowsCount}
              </span>
            </div>
          </div>

          {invalidRowsCount > 0 && (
            <div className="flex items-start gap-2.5 rounded-xl border border-amber-200 bg-amber-50 p-3 text-[11px] leading-4 text-amber-800">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
              <span><strong>{invalidRowsCount} item tidak valid</strong> dan tidak akan disimpan. Perbaiki file lalu pilih “Ganti file” jika item tersebut juga perlu diimpor.</span>
            </div>
          )}

          <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-xs">
            <h4 className="font-bold text-slate-900 dark:text-slate-100">Jika item sudah ada, apa yang harus dilakukan?</h4>
            <p className="mb-3 mt-1 text-[10px] text-slate-500">Pilihan yang disarankan adalah memperbarui harga item yang sudah ada.</p>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
              <label className={`flex cursor-pointer items-start gap-2 rounded-lg border p-3 transition-colors ${conflictMode === 'update_existing' ? 'border-blue-500 bg-blue-50' : 'border-slate-200 hover:bg-slate-50'}`}>
                <input
                  type="radio"
                  name="conflict"
                  checked={conflictMode === 'update_existing'}
                  onChange={() => setConflictMode('update_existing')}
                  className="text-blue-600"
                />
                <div>
                  <span className="font-semibold block text-slate-900 dark:text-slate-100">Perbarui item yang ada</span>
                  <span className="text-[10px] text-slate-500">Harga lama diganti dengan harga file.</span>
                  <span className="mt-1 inline-block rounded bg-blue-100 px-1.5 py-0.5 text-[9px] font-bold text-blue-700">Disarankan</span>
                </div>
              </label>

              <label className={`flex cursor-pointer items-start gap-2 rounded-lg border p-3 transition-colors ${conflictMode === 'skip_duplicates' ? 'border-blue-500 bg-blue-50' : 'border-slate-200 hover:bg-slate-50'}`}>
                <input
                  type="radio"
                  name="conflict"
                  checked={conflictMode === 'skip_duplicates'}
                  onChange={() => setConflictMode('skip_duplicates')}
                  className="text-blue-600"
                />
                <div>
                  <span className="font-semibold block text-slate-900 dark:text-slate-100">Lewati duplikat</span>
                  <span className="text-[10px] text-slate-500">Data lama tetap dipertahankan.</span>
                </div>
              </label>

              <label className={`flex cursor-pointer items-start gap-2 rounded-lg border p-3 transition-colors ${conflictMode === 'import_new_only' ? 'border-blue-500 bg-blue-50' : 'border-slate-200 hover:bg-slate-50'}`}>
                <input
                  type="radio"
                  name="conflict"
                  checked={conflictMode === 'import_new_only'}
                  onChange={() => setConflictMode('import_new_only')}
                  className="text-blue-600"
                />
                <div>
                  <span className="font-semibold block text-slate-900 dark:text-slate-100">Hanya item baru</span>
                  <span className="text-[10px] text-slate-500">Item lama tidak disentuh sama sekali.</span>
                </div>
              </label>
            </div>
          </div>

          {/* Preview Table */}
          <div className="border border-slate-200 dark:border-slate-800 rounded-2xl bg-white dark:bg-slate-900 overflow-hidden shadow-2xs">
            <div className="p-3 border-b border-slate-100 dark:border-slate-800 flex items-center justify-between text-xs">
              <span className="font-bold text-slate-800 dark:text-slate-200">
                Pratinjau isi file
              </span>
              <span className="text-slate-500">{parsedRows.length} item diproses</span>
            </div>

            <div className="overflow-auto max-h-96">
              <table className="w-full min-w-[920px] text-left text-xs">
                <thead className="bg-slate-50 dark:bg-slate-800/60 text-slate-500 font-medium sticky top-0 border-b border-slate-200 dark:border-slate-800">
                  <tr>
                    {previewHeaders.map((header, index) => (
                      <th
                        key={`header-${index}`}
                        className={`min-w-32 py-3 px-4 font-bold text-slate-700 dark:text-slate-200 ${index === 0 ? 'sticky left-0 z-10 min-w-44 bg-slate-50 dark:bg-slate-800' : 'text-center'}`}
                      >
                        {String(header ?? '')}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {previewRows.map((row, rowIndex) => (
                    <tr key={`row-${rowIndex}`} className="hover:bg-slate-50/60 dark:hover:bg-slate-800/40">
                      {previewHeaders.map((_, columnIndex) => (
                        <td
                          key={`cell-${rowIndex}-${columnIndex}`}
                          className={`whitespace-pre-line px-4 py-3 align-top text-slate-700 dark:text-slate-300 ${columnIndex === 0 ? 'sticky left-0 z-[1] bg-white font-semibold dark:bg-slate-900 dark:text-slate-200' : ''}`}
                        >
                          {String(row[columnIndex] ?? '')}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {/* Step 2 Actions */}
            <div className="flex flex-col-reverse gap-3 border-t border-slate-100 p-4 text-xs sm:flex-row sm:items-center sm:justify-between">
              <button
                type="button"
                onClick={resetImport}
                className="rounded-lg border border-slate-200 px-4 py-2 font-medium text-slate-700 hover:bg-slate-50"
              >
                Ganti file
              </button>

              <button
                type="button"
                onClick={handleConfirmImport}
                disabled={isImporting || validRowsCount === 0}
                className="flex items-center justify-center gap-2 rounded-lg bg-blue-600 px-5 py-2.5 font-bold text-white shadow-xs transition-colors hover:bg-blue-700 disabled:opacity-40"
              >
                <span>Simpan {validRowsCount} item ke database</span>
                <ArrowRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      )}

      {/* STEP 3: Success Screen */}
      {step === 3 && (
        <div className="mx-auto max-w-xl overflow-hidden rounded-2xl border border-emerald-200 bg-white text-center shadow-xs">
          <div className="bg-gradient-to-b from-emerald-50 to-white px-6 pb-5 pt-8 sm:px-10">
            <div className="mx-auto flex h-16 w-16 items-center justify-center rounded-full bg-emerald-100 text-emerald-600 ring-8 ring-emerald-50">
              <CheckCircle2 className="h-9 w-9" />
            </div>
            <div className="mt-5">
              <p className="text-[10px] font-bold uppercase tracking-[0.18em] text-emerald-600">Tahap 3 dari 3</p>
              <h3 className="mt-1 text-lg font-bold text-slate-900">Database berhasil diperbarui</h3>
              <p className="mx-auto mt-2 max-w-md text-xs leading-5 text-slate-500">Item yang berhasil diproses sudah tersedia di katalog dan dapat langsung digunakan oleh AI Estimator.</p>
            </div>
          </div>
          <div className="flex flex-col-reverse gap-2 border-t border-slate-100 p-4 sm:flex-row sm:justify-center">
            <button
              onClick={resetImport}
              className="rounded-lg border border-slate-200 px-4 py-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              Import data lainnya
            </button>
            <button
              onClick={onNavigateToItems}
              className="inline-flex items-center justify-center gap-2 rounded-lg bg-blue-600 px-4 py-2.5 text-xs font-semibold text-white shadow-xs hover:bg-blue-700"
            >
              Lihat katalog item
              <ArrowRight className="h-4 w-4" />
            </button>
          </div>
        </div>
      )}

      {/* Import History Table */}
      <div className="border border-slate-200 dark:border-slate-800 rounded-2xl bg-white dark:bg-slate-900 overflow-hidden shadow-2xs">
        <div className="flex items-start gap-3 border-b border-slate-100 p-4 sm:items-center">
          <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-500"><History className="h-4 w-4" /></span>
          <div><h3 className="text-xs font-bold text-slate-900">Riwayat import</h3><p className="mt-0.5 text-[10px] text-slate-500">Daftar proses import yang pernah dilakukan.</p></div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-800/60 text-slate-500 font-medium">
              <tr>
                <th className="py-2.5 px-3">Nama file</th>
                <th className="py-2.5 px-3">Waktu import</th>
                <th className="py-2.5 px-3 text-center">Total item</th>
                <th className="py-2.5 px-3 text-center">Berhasil</th>
                <th className="py-2.5 px-3 text-center">Gagal</th>
                <th className="py-2.5 px-3">Pengunggah</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {importHistory.length === 0 ? (
                <tr>
                  <td colSpan={6} className="py-6 text-center text-slate-400">
                    Belum ada riwayat impor berkas sebelumnya.
                  </td>
                </tr>
              ) : (
                importHistory.map((batch) => (
                  <tr key={batch.id}>
                    <td className="py-2.5 px-3 font-semibold text-slate-900 dark:text-slate-100">
                      {batch.fileName}
                    </td>
                    <td className="py-2.5 px-3 text-slate-500">
                      {new Date(batch.timestamp).toLocaleString('id-ID')}
                    </td>
                    <td className="py-2.5 px-3 text-center font-mono">{batch.totalRows}</td>
                    <td className="py-2.5 px-3 text-center font-mono font-bold text-emerald-600">
                      {batch.successfulRows}
                    </td>
                    <td className="py-2.5 px-3 text-center font-mono text-rose-600">
                      {batch.failedRows}
                    </td>
                    <td className="py-2.5 px-3 text-slate-600 dark:text-slate-400">
                      {batch.userName}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
