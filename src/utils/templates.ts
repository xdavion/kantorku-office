import { PresentationModel, WorkbookModel } from '../types/office';
import { uid } from './fileHelpers';

export function createBlankWordHtml(): string {
  return `
    <h1>Dokumen Baru</h1>
    <p>Mulai menulis dokumen Anda di sini. Gunakan toolbar di bawah untuk mengatur <strong>tebal</strong>, <em>miring</em>, heading, daftar, warna, tabel, dan gambar.</p>
  `.trim();
}

export function createSampleWordHtml(): string {
  return `
    <h1>Laporan Ringkas Proyek</h1>
    <p><strong>Tanggal:</strong> ${new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}<br/><strong>Status:</strong> <mark>Aktif</mark></p>
    <h2>1. Ringkasan Eksekutif</h2>
    <p>Dokumen ini dapat dibaca, diedit langsung di ponsel Android, dan diekspor kembali ke format <strong>Microsoft Word (.docx)</strong> yang kompatibel penuh.</p>
    <h2>2. Daftar Target Utama</h2>
    <ul>
      <li>Penyelesaian desain dan validasi fitur utama</li>
      <li>Pengujian dokumen Word, Excel, dan PowerPoint secara offline</li>
      <li>Distribusi dan dokumentasi pengguna</li>
    </ul>
    <h2>3. Ringkasan Jadwal</h2>
    <table>
      <tr>
        <th>Tahap</th>
        <th>PIC</th>
        <th>Status</th>
      </tr>
      <tr>
        <td>Perencanaan</td>
        <td>Tim Produk</td>
        <td>Selesai</td>
      </tr>
      <tr>
        <td>Pengembangan</td>
        <td>Tim Engineering</td>
        <td>Berjalan</td>
      </tr>
    </table>
  `.trim();
}

export function createBlankWorkbook(): WorkbookModel {
  return {
    activeSheetIndex: 0,
    sheets: [
      {
        id: uid('sheet'),
        name: 'Sheet1',
        cells: {
          A1: { raw: 'Item', style: { bold: true, bg: '#E0F2FE', color: '#0C4A6E' } },
          B1: { raw: 'Qty', style: { bold: true, bg: '#E0F2FE', color: '#0C4A6E', align: 'right' } },
          C1: { raw: 'Harga Satuan', style: { bold: true, bg: '#E0F2FE', color: '#0C4A6E', align: 'right' } },
          D1: { raw: 'Subtotal', style: { bold: true, bg: '#E0F2FE', color: '#0C4A6E', align: 'right' } },
          A2: { raw: 'Kertas A4 Rim' },
          B2: { raw: '4', style: { align: 'right' } },
          C2: { raw: '55000', style: { format: 'currency', align: 'right' } },
          D2: { raw: '=B2*C2', style: { format: 'currency', align: 'right' } },
          A3: { raw: 'Tinta Printer' },
          B3: { raw: '2', style: { align: 'right' } },
          C3: { raw: '125000', style: { format: 'currency', align: 'right' } },
          D3: { raw: '=B3*C3', style: { format: 'currency', align: 'right' } },
          A4: { raw: 'Map Dokumen' },
          B4: { raw: '10', style: { align: 'right' } },
          C4: { raw: '12000', style: { format: 'currency', align: 'right' } },
          D4: { raw: '=B4*C4', style: { format: 'currency', align: 'right' } },
          A5: { raw: 'TOTAL', style: { bold: true, bg: '#F1F5F9' } },
          B5: { raw: '=SUM(B2:B4)', style: { bold: true, bg: '#F1F5F9', align: 'right' } },
          C5: { raw: '', style: { bg: '#F1F5F9' } },
          D5: { raw: '=SUM(D2:D4)', style: { bold: true, bg: '#DCFCE7', color: '#166534', format: 'currency', align: 'right' } },
        },
        colWidths: { 0: 150, 1: 72, 2: 130, 3: 140 },
        rowCount: 40,
        colCount: 14,
      },
    ],
  };
}

export function createBlankPresentation(): PresentationModel {
  return {
    activeSlideIndex: 0,
    slides: [
      {
        id: uid('slide'),
        background: '#0F172A',
        elements: [
          {
            id: uid('el'),
            type: 'shape',
            shape: 'roundRect',
            x: 8,
            y: 14,
            w: 22,
            h: 8,
            bg: '#EA580C',
            text: 'PRESENTASI',
            fontSize: 12,
            bold: true,
            color: '#FFFFFF',
            align: 'center',
          },
          {
            id: uid('el'),
            type: 'text',
            x: 8,
            y: 28,
            w: 84,
            h: 26,
            text: 'Judul Presentasi Anda',
            fontSize: 34,
            bold: true,
            color: '#FFFFFF',
            align: 'left',
          },
          {
            id: uid('el'),
            type: 'text',
            x: 8,
            y: 58,
            w: 75,
            h: 16,
            text: 'Ketuk elemen untuk mengedit, geser posisi, atau jalankan Mode Presentasi Fullscreen.',
            fontSize: 16,
            color: '#CBD5E1',
            align: 'left',
          },
        ],
        notes: 'Slide pembuka presentasi.',
      },
      {
        id: uid('slide'),
        background: '#FFFFFF',
        elements: [
          {
            id: uid('el'),
            type: 'text',
            x: 7,
            y: 10,
            w: 86,
            h: 14,
            text: 'Poin Utama Pembahasan',
            fontSize: 26,
            bold: true,
            color: '#0F172A',
            align: 'left',
          },
          {
            id: uid('el'),
            type: 'shape',
            shape: 'roundRect',
            x: 7,
            y: 30,
            w: 27,
            h: 52,
            bg: '#EFF6FF',
            borderColor: '#BFDBFE',
            text: '01\n\nAnalisis\nKebutuhan',
            fontSize: 15,
            bold: true,
            color: '#1E3A8A',
            align: 'center',
          },
          {
            id: uid('el'),
            type: 'shape',
            shape: 'roundRect',
            x: 36.5,
            y: 30,
            w: 27,
            h: 52,
            bg: '#ECFDF5',
            borderColor: '#A7F3D0',
            text: '02\n\nEksekusi\nCepat',
            fontSize: 15,
            bold: true,
            color: '#065F46',
            align: 'center',
          },
          {
            id: uid('el'),
            type: 'shape',
            shape: 'roundRect',
            x: 66,
            y: 30,
            w: 27,
            h: 52,
            bg: '#FFF7ED',
            borderColor: '#FED7AA',
            text: '03\n\nEvaluasi\n& Hasil',
            fontSize: 15,
            bold: true,
            color: '#9A3412',
            align: 'center',
          },
        ],
        notes: 'Jelaskan tiga pilar utama.',
      },
    ],
  };
}
