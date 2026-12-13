import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import mammoth from 'mammoth';
import { Capacitor } from '@capacitor/core';
import { Directory, Filesystem } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import type { LessonDocCategory, SchoolIdentity } from '../types';

export interface DownloadResult {
  ok: boolean;
  mode: 'native' | 'web';
  fileName: string;
  savedLocation?: string;
  error?: string;
}

export interface NativeDownloadBridge {
  isNativePlatform: () => boolean;
  writeDocumentsFile?: (fileName: string, base64Data: string) => Promise<string>;
  writeCacheFile: (fileName: string, base64Data: string) => Promise<string>;
  shareFile: (options: { fileName: string; uri: string }) => Promise<void>;
}

export function sanitizeFileName(fileName: string): string {
  const trimmed = (fileName || 'dokumen').trim();
  const cleaned = trimmed
    .replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/^_+|_+$/g, '');
  return cleaned || 'dokumen';
}

export async function blobToBase64(blob: Blob): Promise<string> {
  const buffer = await blob.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

function emitDownloadFeedback(message: string, tone: 'success' | 'error' | 'info', fileName: string): void {
  if (typeof window === 'undefined') return;
  try {
    window.dispatchEvent(
      new CustomEvent('app:download-feedback', {
        detail: { message, tone, fileName },
      })
    );
  } catch {
    // Ignore custom event dispatch errors in restricted environments
  }
}

function isShareCanceledError(err: unknown): boolean {
  const msg = err instanceof Error ? err.message : String(err ?? '');
  return /cancel/i.test(msg);
}

const defaultNativeBridge: NativeDownloadBridge = {
  isNativePlatform: () => {
    try {
      return Capacitor.isNativePlatform();
    } catch {
      return false;
    }
  },
  writeDocumentsFile: async (fileName: string, base64Data: string) => {
    const res = await Filesystem.writeFile({
      path: `GURU-ADMIN-PRO/${fileName}`,
      data: base64Data,
      directory: Directory.Documents,
      recursive: true,
    });
    return res.uri;
  },
  writeCacheFile: async (fileName: string, base64Data: string) => {
    const res = await Filesystem.writeFile({
      path: fileName,
      data: base64Data,
      directory: Directory.Cache,
      recursive: true,
    });
    return res.uri;
  },
  shareFile: async ({ fileName, uri }) => {
    await Share.share({
      title: fileName,
      text: `File ${fileName} dari GURU ADMIN PRO`,
      files: [uri],
      dialogTitle: `Simpan atau Buka ${fileName}`,
    });
  },
};

function triggerWebBlobDownload(blob: Blob, safeName: string): void {
  try {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = safeName;
    link.rel = 'noopener';
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (err) {
    console.warn('Direct link download blocked or failed, using data URI fallback:', err);
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = reader.result as string;
      const w = window.open(dataUrl, '_blank');
      if (!w) {
        const fallbackLink = document.createElement('a');
        fallbackLink.href = dataUrl;
        fallbackLink.download = safeName;
        fallbackLink.textContent = `Klik untuk mengunduh ${safeName}`;
        fallbackLink.style.cssText =
          'position:fixed;top:20px;right:20px;z-index:9999;background:#2563eb;color:#fff;padding:12px 20px;border-radius:8px;font-family:sans-serif;font-weight:bold;box-shadow:0 4px 12px rgba(0,0,0,0.3);';
        document.body.appendChild(fallbackLink);
        fallbackLink.click();
      }
    };
    reader.readAsDataURL(blob);
  }
}

export async function executeDownloadWithDeps(
  blob: Blob,
  fileName: string,
  bridge: NativeDownloadBridge,
  webDownloader: (b: Blob, name: string) => void = triggerWebBlobDownload
): Promise<DownloadResult> {
  const safeName = sanitizeFileName(fileName);

  if (bridge.isNativePlatform()) {
    try {
      const base64Data = await blobToBase64(blob);
      let savedLocation = '';

      if (bridge.writeDocumentsFile) {
        try {
          await bridge.writeDocumentsFile(safeName, base64Data);
          savedLocation = `Documents/GURU-ADMIN-PRO/${safeName}`;
        } catch {
          // Android 10 or restricted storage may disallow public Documents write; Cache + Share still works
        }
      }

      const cacheUri = await bridge.writeCacheFile(safeName, base64Data);
      try {
        await bridge.shareFile({ fileName: safeName, uri: cacheUri });
      } catch (shareErr) {
        if (!isShareCanceledError(shareErr) && !savedLocation) {
          throw shareErr;
        }
      }

      const msg = savedLocation
        ? `File tersimpan di ${savedLocation}`
        : `File ${safeName} siap dibuka atau disimpan.`;
      emitDownloadFeedback(msg, 'success', safeName);
      return {
        ok: true,
        mode: 'native',
        fileName: safeName,
        savedLocation: savedLocation || cacheUri,
      };
    } catch (err) {
      const errorMsg = err instanceof Error ? err.message : 'Gagal menyimpan file di perangkat.';
      emitDownloadFeedback(`Gagal mengunduh ${safeName}: ${errorMsg}`, 'error', safeName);
      return {
        ok: false,
        mode: 'native',
        fileName: safeName,
        error: errorMsg,
      };
    }
  }

  webDownloader(blob, safeName);
  emitDownloadFeedback(`File ${safeName} berhasil diunduh.`, 'success', safeName);
  return {
    ok: true,
    mode: 'web',
    fileName: safeName,
  };
}

export async function downloadBlob(blob: Blob, fileName: string): Promise<DownloadResult> {
  return executeDownloadWithDeps(blob, fileName, defaultNativeBridge);
}

export async function exportToExcel(
  sheetName: string,
  fileName: string,
  rows: Array<Record<string, string | number>>
): Promise<DownloadResult> {
  const worksheet = XLSX.utils.json_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName.slice(0, 31));
  const buffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
  return downloadBlob(
    new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
    fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`
  );
}

export async function exportToCsv(
  fileName: string,
  rows: Array<Record<string, string | number>>
): Promise<DownloadResult> {
  const worksheet = XLSX.utils.json_to_sheet(rows);
  const csv = '\uFEFF' + XLSX.utils.sheet_to_csv(worksheet);
  return downloadBlob(
    new Blob([csv], { type: 'text/csv;charset=utf-8;' }),
    fileName.endsWith('.csv') ? fileName : `${fileName}.csv`
  );
}

export async function parseSpreadsheetFile(file: File): Promise<Array<Record<string, unknown>>> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return [];
  const worksheet = workbook.Sheets[firstSheetName];
  return XLSX.utils.sheet_to_json<Record<string, unknown>>(worksheet, { defval: '' });
}

async function imageUrlToDataUrl(url: string): Promise<string | null> {
  if (!url) return null;
  if (url.startsWith('data:image/')) return url;
  try {
    const response = await fetch(url);
    const blob = await response.blob();
    return await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(String(reader.result));
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}

export async function exportOfficialPdf(options: {
  school: SchoolIdentity;
  title: string;
  subtitle: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  fileName: string;
  preparedBy?: string;
}): Promise<DownloadResult> {
  const doc = new jsPDF({ orientation: options.headers.length > 7 ? 'landscape' : 'portrait', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();

  const logoData = await imageUrlToDataUrl(options.school.logoUrl);
  if (logoData) {
    try {
      const imgType = logoData.startsWith('data:image/png') ? 'PNG' : 'JPEG';
      doc.addImage(logoData, imgType, 14, 10, 20, 20);
    } catch {
      // Fallback safely if custom uploaded image format differs
    }
  }

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text(options.school.name.toUpperCase(), pageWidth / 2 + 4, 14, { align: 'center' });

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.text(
    `${options.school.address}, ${options.school.district}, ${options.school.city}, ${options.school.province} ${options.school.postalCode}`,
    pageWidth / 2 + 4,
    20,
    { align: 'center' }
  );
  doc.text(
    `NPSN: ${options.school.npsn} | Telp: ${options.school.phone} | Email: ${options.school.email}`,
    pageWidth / 2 + 4,
    25,
    { align: 'center' }
  );

  doc.setLineWidth(0.8);
  doc.line(14, 32, pageWidth - 14, 32);
  doc.setLineWidth(0.25);
  doc.line(14, 33.2, pageWidth - 14, 33.2);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.text(options.title.toUpperCase(), pageWidth / 2, 41, { align: 'center' });
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.text(options.subtitle, pageWidth / 2, 46, { align: 'center' });

  autoTable(doc, {
    startY: 51,
    head: [options.headers],
    body: options.rows.map((r) => r.map((c) => String(c))),
    styles: { fontSize: 8, cellPadding: 2.5 },
    headStyles: { fillColor: [30, 64, 175], textColor: 255, fontStyle: 'bold' },
    alternateRowStyles: { fillColor: [241, 245, 249] },
  });

  const finalY = (doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? 120;
  const sigY = Math.min(finalY + 14, doc.internal.pageSize.getHeight() - 36);
  const dateLabel = new Date().toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric',
  });

  doc.setFontSize(9);
  doc.text(`${options.school.reportFooterCity || options.school.city}, ${dateLabel}`, pageWidth - 65, sigY);
  doc.text('Mengetahui, Kepala Sekolah', 20, sigY + 5);
  doc.text(options.preparedBy ? 'Guru / Penyusun' : 'Administrator Akademik', pageWidth - 65, sigY + 5);
  doc.setFont('helvetica', 'bold');
  doc.text(options.school.principalName, 20, sigY + 24);
  doc.text(options.preparedBy || 'Admin Sekolah', pageWidth - 65, sigY + 24);
  doc.setFont('helvetica', 'normal');
  doc.text(`NIP. ${options.school.principalNip || '-'}`, 20, sigY + 29);

  const pdfFileName = options.fileName.endsWith('.pdf') ? options.fileName : `${options.fileName}.pdf`;
  const pdfBlob = doc.output('blob');
  return downloadBlob(pdfBlob, pdfFileName);
}

export async function exportWordDocument(options: {
  school: SchoolIdentity;
  title: string;
  subtitle: string;
  headers?: string[];
  rows?: Array<Array<string | number>>;
  paragraphs?: string[];
  fileName: string;
}): Promise<DownloadResult> {
  const children: Array<Paragraph | Table> = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      heading: HeadingLevel.HEADING_2,
      children: [new TextRun({ text: options.school.name.toUpperCase(), bold: true, size: 28 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: `${options.school.address}, ${options.school.city}, ${options.school.province} | NPSN: ${options.school.npsn}`,
          size: 18,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { bottom: { color: '1E40AF', size: 12, style: BorderStyle.DOUBLE } },
      children: [
        new TextRun({
          text: `Telp: ${options.school.phone} · Email: ${options.school.email}`,
          size: 18,
        }),
      ],
    }),
    new Paragraph({ text: '' }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      heading: HeadingLevel.HEADING_3,
      children: [new TextRun({ text: options.title, bold: true, size: 24 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: options.subtitle, italics: true, size: 20 })],
    }),
    new Paragraph({ text: '' }),
  ];

  if (options.paragraphs) {
    for (const p of options.paragraphs) {
      children.push(
        new Paragraph({
          spacing: { after: 140 },
          children: [new TextRun({ text: p, size: 22 })],
        })
      );
    }
  }

  if (options.headers && options.rows && options.headers.length > 0) {
    const headerRow = new TableRow({
      children: options.headers.map(
        (h) =>
          new TableCell({
            shading: { fill: '1E40AF' },
            children: [
              new Paragraph({
                children: [new TextRun({ text: h, bold: true, color: 'FFFFFF', size: 18 })],
              }),
            ],
          })
      ),
    });

    const dataRows = options.rows.map(
      (r) =>
        new TableRow({
          children: r.map(
            (cell) =>
              new TableCell({
                children: [new Paragraph({ children: [new TextRun({ text: String(cell), size: 18 })] })],
              })
          ),
        })
    );

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [headerRow, ...dataRows],
      })
    );
  }

  children.push(new Paragraph({ text: '' }));
  children.push(
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      children: [
        new TextRun({
          text: `${options.school.reportFooterCity || options.school.city}, ${new Date().toLocaleDateString('id-ID')}`,
          size: 20,
        }),
      ],
    })
  );
  children.push(
    new Paragraph({
      children: [new TextRun({ text: `Mengetahui, Kepala Sekolah: ${options.school.principalName} (NIP. ${options.school.principalNip})`, size: 20 })],
    })
  );

  const doc = new Document({ sections: [{ children }] });
  const blob = await Packer.toBlob(doc);
  return downloadBlob(blob, options.fileName.endsWith('.docx') ? options.fileName : `${options.fileName}.docx`);
}

export async function parseDocxFile(file: File): Promise<{ html: string; text: string }> {
  const arrayBuffer = await file.arrayBuffer();
  const [htmlRes, textRes] = await Promise.all([
    mammoth.convertToHtml({ arrayBuffer }),
    mammoth.extractRawText({ arrayBuffer }),
  ]);
  return { html: htmlRes.value, text: textRes.value };
}

export async function downloadLessonDocTemplate(params: {
  category: LessonDocCategory;
  school: SchoolIdentity;
  subject: string;
  teacherName: string;
}): Promise<DownloadResult> {
  const { category, school, subject, teacherName } = params;
  return exportWordDocument({
    school,
    title: `TEMPLATE ${category.toUpperCase()}`,
    subtitle: `Mata Pelajaran: ${subject} · Tahun Pelajaran ${school.activeYear} · Semester ${school.activeSemester}`,
    headers: ['Komponen Perangkat', 'Uraian / Isian Guru', 'Alokasi / Target'],
    rows: [
      ['Satuan Pendidikan', school.name, `NPSN ${school.npsn}`],
      ['Guru Penyusun', teacherName, `Mapel ${subject}`],
      ['Capaian / Tujuan Pembelajaran', '[Isi rumusan CP/TP sesuai Kurikulum Merdeka]', 'Fase E / F'],
      ['Kegiatan Inti & Asesmen', '[Isi langkah pembelajaran berdiferensiasi & rubrik]', 'Formatif & Sumatif'],
      ['Remedial & Pengayaan', '[Isi tindak lanjut ketuntasan KKM]', `KKM ${school.gradingFormula.kkm}`],
    ],
    paragraphs: [
      `Dokumen template resmi ${category} siap diisi oleh guru mata pelajaran ${subject}. Anda dapat mengedit tabel di atas di Microsoft Word / LibreOffice lalu mengunggah kembali file DOCX ke Pusat Perangkat Pembelajaran GURU ADMIN PRO.`,
    ],
    fileName: `Template_${category.replace(/[^a-zA-Z0-9]+/g, '_')}_${subject.replace(/\s+/g, '_')}.docx`,
  });
}
