export interface HeaderInfo {
  sekolah: string;
  mapel: string;
  kelas: string;
  kurikulum: string;
  tahunAjaran: string;
  semester: string;
  guru: string;
}

export interface KisiKisiItem {
  no: number;
  materi: string;
  atpOrKd: string;
  indikator: string;
  level: string; // C1-C6
  bentuk: string; // PG, PGK, ISIAN, URAIAN
  kunci: string;
  bobot: number;
}

export interface SoalItem {
  no: number;
  tipe: string; // PG, PGK, ISIAN, URAIAN
  level: string; // C1-C6
  pertanyaan: string;
  gambar?: string;
  isOpsiGambar?: boolean;
  promptManualAi?: string;
  opsi?: string[];
  opsiBenar?: number[]; // index of correct options
  kunci: string;
  analisis: string;
  rubrikPenilaian?: string;
}

export interface AnalisisHotsLots {
  totalHots: number;
  totalLots: number;
  ringkasan: string;
}

export interface ExamPackage {
  headerInfo: HeaderInfo;
  kisiKisi: KisiKisiItem[];
  soalList: SoalItem[];
  analisisHotsLots: AnalisisHotsLots;
}
