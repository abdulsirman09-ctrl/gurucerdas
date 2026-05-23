import React, { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Wand2,
  BookOpen,
  Settings,
  Layers,
  FileText,
  KeyRound,
  BarChart3,
  Download,
  Printer,
  ChevronRight,
  Plus,
  Minus,
  CheckSquare,
  Sparkles,
  HelpCircle,
  School,
  User,
  AlertCircle,
  Info,
  Calendar,
  RotateCcw,
  FileSpreadsheet
} from "lucide-react";
import {
  PieChart,
  Pie,
  Cell,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  Legend,
  ResponsiveContainer
} from "recharts";
import { ExamPackage, SoalItem, KisiKisiItem } from "./types";

// High-Fidelity Preset Example to showcase the full power on immediate load!
const PRESET_EXAM: ExamPackage = {
  headerInfo: {
    sekolah: "MI Congko",
    mapel: "IPAS (Ilmu Pengetahuan Alam dan Sosial)",
    kelas: "IV",
    kurikulum: "Kurikulum Merdeka",
    tahunAjaran: "2026/2027",
    semester: "Genap",
    guru: "Abdul Siriman Sirih"
  },
  kisiKisi: [
    {
      no: 1,
      materi: "Siklus Air dan Pentingnya Penghijauan",
      atpOrKd: "Menganalisis siklus air dan dampaknya terhadap kelangsungan makhluk hidup serta pentingnya menjaga daerah resapan air.",
      indikator: "Disajikan ilustrasi tentang hutan gundul di lereng gunung, peserta didik dapat menguji dampak tidak langsungnya terhadap ketersediaan air tanah lokal.",
      level: "C4",
      bentuk: "PG",
      kunci: "B",
      bobot: 10
    },
    {
      no: 2,
      materi: "Siklus Air dan Kelestarian Lingkungan",
      atpOrKd: "Menganalisis siklus air dan dampaknya terhadap kelangsungan makhluk hidup serta pentingnya menjaga daerah resapan air.",
      indikator: "Disajikan stimulus visual berupa skema siklus air, peserta didik dapat mengidentifikasi proses transpirasi dan evaporasi secara akurat.",
      level: "C2",
      bentuk: "PGK",
      kunci: "A dan C",
      bobot: 15
    },
    {
      no: 3,
      materi: "Penyelamatan Sumber Daya Air",
      atpOrKd: "Mengembangkan sikap peduli lingkungan melalui tindakan nyata menghemat konsumsi air bersih sehari-hari.",
      indikator: "Mengidentifikasi aksi terpuji bertema cinta lingkungan untuk menanggulangi pemborosan pasokan air di permukiman padat.",
      level: "C3",
      bentuk: "PG",
      kunci: "C",
      bobot: 10
    },
    {
      no: 4,
      materi: "Pencemaran Air dan Dampak Sosial Ekologi",
      atpOrKd: "Menganalisis siklus air dan dampaknya terhadap kelangsungan makhluk hidup serta pentingnya menjaga daerah resapan air.",
      indikator: "Diberikan pernyataan singkat tentang pembuangan limbah detergen rumah tangga ke kolam warga, peserta didik dapat melengkapi istilah pencemaran biologis yang terjadi.",
      level: "C3",
      bentuk: "ISIAN",
      kunci: "Eutrofikasi / Pencemaran Air",
      bobot: 15
    },
    {
      no: 5,
      materi: "Restorasi Ekosistem Air & Kepedulian Kasih",
      atpOrKd: "Mengembangkan rancangan solusi kompeten sosial-partisipatif untuk menjaga ketersediaan air bersih di madrasah/sekolah masing-masing.",
      indikator: "Disajikan studi kasus tentang krisis air di salah satu desa tetangga, peserta didik dapat menyusun rencana aksi 3-langkah gotong royong anak sekolah dalam menghemat air.",
      level: "C6",
      bentuk: "URAIAN",
      kunci: "Skema Gotong Royong Hemat Air",
      bobot: 50
    }
  ],
  soalList: [
    {
      no: 1,
      tipe: "PG",
      level: "C4",
      pertanyaan: "Gunung di dekat desa Congko mengalami pembalakan liar sehingga menjadi gundul gersang. Ketika musim hujan tiba secara lebat, mengapa masyarakat desa justru terancam kesulitan mendapatkan pasokan air bersih alami di sumur rumah mereka beberapa bulan kemudian setelahnya? Perhatikan gambar!",
      gambar: "https://image.pollinations.ai/p/deforested_mountain_slope_indonesia_rainy_season_mud_illustration?width=600&height=400&seed=101",
      isOpsiGambar: false,
      opsi: [
        "Akar pohon yang hilang justru membuat uap air meresap lebih cepat kembali ke awan konveksi matahari.",
        "Air hujan langsung mengalir deras menjadi aliran permukaan (run-off) yang membawa lumpur ke perkampungan, sehingga minim air yang terserap (infiltrasi) ke dalam tanah.",
        "Ketiadaan pohon menarik angin topan bertiup kencang, menolak air jatuh di lereng subur MI Congko.",
        "Sumur desa mengering akibat gravitasi bumi yang melonjak kuat menarik uap air langsung menuju dasar laut terdalam."
      ],
      opsiBenar: [1],
      kunci: "B. Air hujan langsung mengalir deras menjadi aliran permukaan (run-off) yang membawa lumpur ke perkampungan, sehingga minim air yang terserap (infiltrasi) ke dalam tanah.",
      analisis: "Akar pohon bertindak sebagai penghambat laju kecepatan aliran limpasan permukaan dan memfasilitasi penyerapan air bersih ke dalam tanah (infiltrasi) secara alami. Tanpa pohon, air mengalir deras ke sungai terdekat tanpa tersimpan ke cadangan akuifer air tanah."
    },
    {
      no: 2,
      tipe: "PGK",
      level: "C2",
      pertanyaan: "Perhatikan diagram siklus hidrologi air yang terjadi secara kontinu di bumi kita tercinta di bawah ini. Berdasarkan skema sains tersebut, manakah dua pernyataan yang paling tepat mengenai proses perubahan wujud zat cair menjadi gas dan sebaliknya? (Pilihlah dua jawaban yang benar!)",
      gambar: "https://image.pollinations.ai/p/water_cycle_diagram_clouds_ocean_rain_educational_kids?width=600&height=400&seed=102",
      isOpsiGambar: false,
      opsi: [
        "Penguapan air dari samudra bebas ke angkasa akibat bantuan radiasi termal dari matahari disebut evaporasi.",
        "Proses rembesan air ke perut terdalam bumi melalui bebatuan disebut dengan kondensasi awan kumulonimbus.",
        "Pelepasan uap air organik dari hasil fotosintesis pori-pori stomata daun pepohonan dinamakan transpirasi.",
        "Air hujan yang beku murni diakibatkan evaporasi gumpalan salju dari gurun pasir."
      ],
      opsiBenar: [0, 2],
      kunci: "Pernyataan A (Evaporasi air samudra) dan C (Transpirasi vegetasi pepohonan).",
      analisis: "Evaporasi adalah penguapan air permukaan bebas berskala makro. Transpirasi mewakili penguapan biologis dari tumbuhan hidup. Keduanya terus mengisi atmosfer untuk membentuk siklus air yang lestari."
    },
    {
      no: 3,
      tipe: "PG",
      level: "C3",
      pertanyaan: "Sambil membawa buku catatan, Andi mendapati keran saluran wudhu di sekolah mengalir tiada henti karena katupnya kendor. Di sisi lain, Andi baru saja mendengar ceramah Guru tentang terbatasnya air bersih di pemukiman warga terdekat. Sebagai wujud rasa empati budi pekerti dan tanggung jawab terhadap sesama, tindakan Andi yang paling mulia adalah...",
      gambar: "https://image.pollinations.ai/p/clean_water_dripping_from_leaky_tap_indonesia_school?width=600&height=400&seed=103",
      isOpsiGambar: false,
      opsi: [
        "Mengabaikannya begitu saja karena Andi bukan petugas sarana prasarana sekolah.",
        "Menggunakan kebocoran air tersebut sebagai wahana bermain meluncurkan kapal kertas mainan.",
        "Berusaha memutar keran semampunya untuk mengurangi deras limpasan, memosisikan wadah penampung sekadarnya, dan bergegas melapor ke Wali Kelas atau petugas TU agar ditindaklanjuti secara cepat.",
        "Menandai lokasi keran bocor tersebut dengan coretan kapur bertuliskan peringatan keras bernada amarah."
      ],
      opsiBenar: [2],
      kunci: "C. Berusaha memutar keran semampunya untuk mengurangi deras limpasan, memosisikan wadah penampung sekadarnya, dan bergegas melapor ke Wali Kelas atau petugas TU agar ditindaklanjuti secara cepat.",
      analisis: "Tindakan Andi mencerminkan pengamalan Profil Pelajar Pancasila berakhlak mulia kepada alam, peduli sesama makhluk hidup, serta sigap berinisiatif sosial tanpa merusak lingkungan."
    },
    {
      no: 4,
      tipe: "ISIAN",
      level: "C3",
      pertanyaan: "Detergen rumah tangga yang dibuang serampangan ke empang warga terdekat menyumbang unsur fosfor berlebih. Kejadian tersebut memicu ledakan pertumbuhan gulma air seperti eceng gondok di permukaan danau sehingga menutupi sinar matahari bagi plankton di dasar kolam. Peristiwa pencemaran ekosistem air tawar ini dikenal dengan istilah sains...",
      gambar: "https://image.pollinations.ai/p/eutrophication_lake_covered_with_green_algae_plants?width=600&height=400&seed=104",
      isOpsiGambar: false,
      kunci: "Eutrofikasi (Boombing Alga / Algae Blooming)",
      analisis: "Eutrofikasi merupakan penumpukan bahan organik hara pupuk berlebih yang memecah rantai makanan badan air karena berkurangnya oksigen terlarut (COD/DO)."
    },
    {
      no: 5,
      tipe: "URAIAN",
      level: "C6",
      pertanyaan: "Warga dua desa di perbatasan MI Congko seringkali bersinggungan paham perihal jatah aliran air irigasi sawah ketika puncak musim kemarau menjelang. Sebagai perwakilan kepengurusan kelas IV yang santun dan menjunjung tinggi gotong royong, buatlah rancangan kampanye sederhana (minimal 3 butir aksi) agar siswa madrasah dapat ikut berkontribusi aktif melestarikan kerukunan antar desa sekaligus merawat ketersediaan air bersih bersama!",
      gambar: "https://image.pollinations.ai/p/indonesian_schoolchildren_planting_small_trees_peacefully?width=600&height=400&seed=105",
      isOpsiGambar: false,
      kunci: "Rancangan Gerakan Hemat Air & Kerukunan Siswa MI Congko",
      analisis: "Butir C6 (Mencipta) menantang siswa meremajakan kerukunan dengan rancangan inovasi aksi gotong royong kemanusiaan.",
      rubrikPenilaian: "Skor Maksimal 30: Memaparkan 3 usulan aksi kreatif seperti: 1) Membuat poster cinta lingkungan damai terpasang di perbatasan, 2) Melakukan piket kelompok patroli hemat air keran madrasah, dan 3) Menyebarkan informasi pembuatan sumur resapan sederhana. Skor 20: Jika memaparkan 2 aksi saja. Skor 10: Memaparkan 1 aksi. Skor 0: Kosong atau tidak relevan."
    }
  ],
  analisisHotsLots: {
    "totalHots": 2,
    "totalLots": 3,
    "ringkasan": "Paket asesmen ini memiliki komposisi ideal setingkat kognitif tinggi kelas IV SD/MI, dikemas dengan studi kasus cinta alam sekitar demi mendukung pembinaan moral siswa secara komprehensif."
  }
};

const COGNITIVE_LEVELS = [
  { id: "C1", name: "C1: Mengingat", color: "#10b981", desc: "Mengambil memori lama, menyebutkan fakta." },
  { id: "C2", name: "C2: Memahami", color: "#34d399", desc: "Menjelaskan konsep secara mandiri." },
  { id: "C3", name: "C3: Aplikasi", color: "#f59e0b", desc: "Menggunakan prosedur di situasi baru." },
  { id: "C4", name: "C4: Analisis", color: "#f43f5e", desc: "Menelaah hubungan sebab akibat." },
  { id: "C5", name: "C5: Evaluasi", color: "#e11d48", desc: "Mengkritisi & menyimpulkan data." },
  { id: "C6", name: "C6: Mencipta", color: "#be123c", desc: "Merancang pemecahan masalah baru." }
];

export default function App() {
  // Core config state
  const [jenjang, setJenjang] = useState<string>("SD/MI");
  const [namaGuru, setNamaGuru] = useState<string>("Abdul Siriman Sirih");
  const [namaSekolah, setNamaSekolah] = useState<string>("MI Congko");
  const [kelas, setKelas] = useState<string>("IV");
  const [mapel, setMapel] = useState<string>("Ilmu Pengetahuan Alam dan Sosial (IPAS)");
  const [kurikulum, setKurikulum] = useState<string>("merdeka");
  const [mainInput, setMainInput] = useState<string>(
    "Menganalisis siklus air dan dampaknya terhadap kelangsungan makhluk hidup serta menjelaskan cara menjaga ketersediaan pasokan air bersih bagi keluhuran bumi."
  );

  // Parameters
  const [proportionHotsLots, setProportionHotsLots] = useState<number>(50);
  const [dominantLevel, setDominantLevel] = useState<string>("C4");
  const [stimulusBased, setStimulusBased] = useState<boolean>(true);
  const [interdisciplinary, setInterdisciplinary] = useState<boolean>(true);

  // Advanced Question Counter Matrix (Level C1-C6 x Type)
  const [customDistribution, setCustomDistribution] = useState<Record<string, Record<string, number>>>({
    C1: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
    C2: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
    C3: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
    C4: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
    C5: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
    C6: { pg: 0, pgk: 0, isian: 0, uraian: 0 }
  });

  // UI status
  const [activeTab, setActiveTab] = useState<"kisi" | "rumusan" | "analisis">("kisi");
  const [loading, setLoading] = useState<boolean>(false);
  const [loadingStep, setLoadingStep] = useState<string>("");
  const [examData, setExamData] = useState<ExamPackage | null>(PRESET_EXAM);
  const [errorText, setErrorText] = useState<string | null>(null);

  // Auto update counters sum
  const [totalQuestionsRequested, setTotalQuestionsRequested] = useState<number>(0);

  useEffect(() => {
    let sum = 0;
    Object.values(customDistribution).forEach(types => {
      Object.values(types).forEach(val => {
        sum += val;
      });
    });
    setTotalQuestionsRequested(sum);
  }, [customDistribution]);

  // Adjust counters Helper
  const modifyCounter = (level: string, type: string, change: number) => {
    setCustomDistribution(prev => {
      const current = prev[level]?.[type] || 0;
      const nextVal = Math.max(0, current + change);
      return {
        ...prev,
        [level]: {
          ...prev[level],
          [type]: nextVal
        }
      };
    });
  };

  // Quick Preset Templates to test easily
  const applyPresetTemplate = (topic: string) => {
    if (topic === "air") {
      setMapel("Ilmu Pengetahuan Alam dan Sosial (IPAS)");
      setKelas("IV");
      setNamaSekolah("MI Congko");
      setNamaGuru("Abdul Siriman Sirih");
      setKurikulum("merdeka");
      setMainInput(
        "Siswa menganalisis siklus air, perubahan wujud yang menyertainya serta dampaknya terhadap kelestarian alam dan lingkungan hidup masyarakat pedesaan."
      );
      setCustomDistribution({
        C1: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
        C2: { pg: 0, pgk: 1, isian: 0, uraian: 0 },
        C3: { pg: 1, pgk: 0, isian: 1, uraian: 0 },
        C4: { pg: 1, pgk: 0, isian: 0, uraian: 0 },
        C5: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
        C6: { pg: 0, pgk: 0, isian: 0, uraian: 1 }
      });
      setDominantLevel("C4");
      setProportionHotsLots(50);
    } else if (topic === "pancasila") {
      setMapel("Pendidikan Pancasila");
      setKelas("V");
      setNamaSekolah("SD Harapan Mulia");
      setNamaGuru("Siti Rahmawati, S.Pd.");
      setKurikulum("merdeka");
      setMainInput(
        "Peserta didik mampu memahami dan menceritakan implementasi nilai-nilai kebaikan gotong royong Pancasila dalam membangun harmoni kehidupan bertetangga di perkotaan modern."
      );
      setCustomDistribution({
        C1: { pg: 1, pgk: 0, isian: 0, uraian: 0 },
        C2: { pg: 0, pgk: 1, isian: 0, uraian: 0 },
        C3: { pg: 0, pgk: 0, isian: 1, uraian: 0 },
        C4: { pg: 0, pgk: 0, isian: 0, uraian: 1 },
        C5: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
        C6: { pg: 0, pgk: 0, isian: 0, uraian: 0 }
      });
      setDominantLevel("C2");
      setProportionHotsLots(40);
    } else {
      setMapel("Matematika");
      setKelas("VI");
      setNamaSekolah("SD Pelita Bangsa");
      setNamaGuru("Rian Hidayat, M.Pd.");
      setKurikulum("k13");
      setMainInput(
        "Menghitung volume bangun ruang gabungan balok dan kubus, serta menerapkan pemecahan masalah dalam menghemat kotak kemasan donat daur ulang."
      );
      setCustomDistribution({
        C1: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
        C2: { pg: 1, pgk: 0, isian: 0, uraian: 0 },
        C3: { pg: 0, pgk: 0, isian: 2, uraian: 0 },
        C4: { pg: 0, pgk: 0, isian: 0, uraian: 1 },
        C5: { pg: 0, pgk: 0, isian: 0, uraian: 0 },
        C6: { pg: 0, pgk: 0, isian: 0, uraian: 0 }
      });
      setDominantLevel("C3");
      setProportionHotsLots(60);
    }
  };

  // Call Express API endpoint to generate content
  const handleGenerateExam = async () => {
    if (!mainInput.trim()) {
      setErrorText("Harap masukkan deskripsi Capaian Pembelajaran (CP) atau Kompetensi Dasar (KD) terlebih dahulu!");
      return;
    }

    setLoading(true);
    setErrorText(null);
    setLoadingStep("1. Menghubungkan ke server AI Studio & Guru Companion...");

    try {
      setTimeout(() => {
        setLoadingStep("2. Menganalisis parameter kognitif C1-C6 & rincian sebaran...");
      }, 2500);

      setTimeout(() => {
        setLoadingStep("3. Meramu cerita stimulus humanis bertema empati dan moral lingkungan...");
      }, 5500);

      setTimeout(() => {
        setLoadingStep("4. Menyinkronkan kisi-kisi pemetaan kriteria penilaian dan rubrik...");
      }, 9000);

      const response = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          jenjang,
          namaGuru,
          namaSekolah,
          kelas,
          mapel,
          kurikulum,
          mainInput,
          proportionHotsLots,
          dominantLevel,
          stimulusBased,
          interdisciplinary,
          customDistribution: totalQuestionsRequested > 0 ? customDistribution : null
        })
      });

      if (!response.ok) {
        const errJson = await response.json().catch(() => ({}));
        throw new Error(errJson.error || "Gagal menghubungi API Guru Companion. Cek terminal.");
      }

      const generatedPackage: ExamPackage = await response.json();
      setExamData(generatedPackage);
      setActiveTab("kisi");
      setLoadingStep("");
    } catch (err: any) {
      console.error(err);
      setErrorText(err.message || "Terjadi kesalahan koneksi server.");
    } finally {
      setLoading(false);
    }
  };

  // Export spreadsheet using XLSX (highly structured sheet)
  const handleExportXLS = () => {
    if (!examData) return;

    // Create Metadata summary page
    const metaData = [
      ["DOKUMEN KISI-KISI & BLUEPRINT ASESMEN RESMI"],
      ["Digenerate otomatis oleh SAHABAT GURU - AI-Exam Architect"],
      [""],
      ["Nama Sekolah", examData.headerInfo.sekolah],
      ["Mata Pelajaran", examData.headerInfo.mapel],
      ["Kelas / Semester", `Kelas ${examData.headerInfo.kelas} / ${examData.headerInfo.semester}`],
      ["Kurikulum", examData.headerInfo.kurikulum],
      ["Tahun Pelajaran", examData.headerInfo.tahunAjaran],
      ["Guru Pengampu", examData.headerInfo.guru],
      ["Tanggal Cetak", new Date().toLocaleString("id-ID")],
      [""],
      ["Proporsi Kognitif", `HOTS: ${examData.analisisHotsLots.totalHots} soal, LOTS/MOTS: ${examData.analisisHotsLots.totalLots} soal`],
      ["Ringkasan Analisis", examData.analisisHotsLots.ringkasan]
    ];

    // Create Kisi Kisi sheet data
    const kisiRows = examData.kisiKisi.map(k => ({
      "No.": k.no,
      "Materi Pembelajaran": k.materi,
      "Capaian Pembelajaran (CP) / KD": k.atpOrKd,
      "Indikator Pencapaian Kompetensi / Soal": k.indikator,
      "Level Kognitif": k.level,
      "Bentuk Soal": k.bentuk,
      "Kunci Jawaban Singkat": k.kunci,
      "Bobot Skor": k.bobot
    }));

    // Create Questions list sheet data
    const soalRows = examData.soalList.map(s => ({
      "Butir Soal": s.no,
      "Tingkat Kognitif": s.level,
      "Format Tipe": s.tipe,
      "Teks Pertanyaan Stimulus": s.pertanyaan,
      "Pilihan Opsi (Jika PG)": s.opsi ? s.opsi.join(" | ") : "-",
      "Kunci Jawaban Lengkap / Esai": s.kunci,
      "Analisis Pedagogis": s.analisis,
      "Rubrik Penilaian": s.rubrikPenilaian || "-"
    }));

    const wb = XLSX.utils.book_new();

    const wsMeta = XLSX.utils.aoa_to_sheet(metaData);
    const wsKisi = XLSX.utils.json_to_sheet(kisiRows);
    const wsSoal = XLSX.utils.json_to_sheet(soalRows);

    XLSX.utils.book_append_sheet(wb, wsMeta, "Identitas Ujian");
    XLSX.utils.book_append_sheet(wb, wsKisi, "Kisi-kisi");
    XLSX.utils.book_append_sheet(wb, wsSoal, "Naskah Soal & Kunci");

    XLSX.writeFile(wb, `Sahabat_Guru_Asesmen_${examData.headerInfo.mapel.replace(/[^a-zA-Z0-9]/g, "_")}.xlsx`);
  };

  // Export to MS Word (.doc) with gorgeous table and document structures
  const handleExportWord = () => {
    if (!examData) return;
    
    // Construct HTML string formatted for Microsoft Word
    const mapelEscaped = examData.headerInfo.mapel;
    const filename = `Paket_Asesmen_SahabatGuru_${mapelEscaped.replace(/[^a-zA-Z0-9]/g, "_")}.doc`;

    let kisiTableRows = "";
    examData.kisiKisi.forEach(k => {
      kisiTableRows += `
        <tr>
          <td style="border: 1px solid #666; padding: 6px; text-align: center;">${k.no}</td>
          <td style="border: 1px solid #666; padding: 6px;"><b>${k.materi}</b></td>
          <td style="border: 1px solid #666; padding: 6px; font-size: 9pt;">${k.atpOrKd}</td>
          <td style="border: 1px solid #666; padding: 6px; font-size: 9pt;">${k.indikator}</td>
          <td style="border: 1px solid #666; padding: 6px; text-align: center;"><span style="background-color:#e0f2fe; padding:2px 4px; border-radius:3px;">${k.level}</span></td>
          <td style="border: 1px solid #666; padding: 6px; text-align: center;">${k.bentuk}</td>
          <td style="border: 1px solid #666; padding: 6px; text-align: center;"><b>${k.kunci}</b></td>
          <td style="border: 1px solid #666; padding: 6px; text-align: center;">${k.bobot}</td>
        </tr>`;
    });

    let soalContent = "";
    examData.soalList.forEach(s => {
      let opsiMarkup = "";
      if (s.tipe === "PG" && s.opsi) {
        opsiMarkup = `<table style="width: 100%; margin-top: 6px; border:none;">`;
        s.opsi.forEach((o, index) => {
          const letter = String.fromCharCode(65 + index);
          opsiMarkup += `
            <tr style="border:none;">
              <td style="width: 25px; vertical-align: top; border:none; padding: 4px;"><b>${letter}.</b></td>
              <td style="border:none; padding:4px;">${o}</td>
            </tr>`;
        });
        opsiMarkup += `</table>`;
      } else if (s.tipe === "PGK" && s.opsi) {
        opsiMarkup = `<p style="margin-top:4px; font-size:9pt; font-style:italic;">[Berilah tanda centang (&bull;) pada pilihan jawaban yang menurutmu benar!]</p>`;
        opsiMarkup += `<table style="width: 100%; margin-top: 6px; border:none;">`;
        s.opsi.forEach((o, index) => {
          opsiMarkup += `
            <tr style="border:none;">
              <td style="width: 30px; vertical-align: top; border:none; padding:4px;">[  ]</td>
              <td style="border:none; padding:4px;">${o}</td>
            </tr>`;
        });
        opsiMarkup += `</table>`;
      } else if (s.tipe === "ISIAN") {
        opsiMarkup = `<p style="border-bottom: 2px dotted #999; height: 30px; margin-top: 15px;"></p>`;
      } else {
        opsiMarkup = `
          <p style="margin-top: 12px; font-size:9pt; color:#666;">Lembar Jawaban Siswa:</p>
          <p style="border-bottom: 1px dotted #ccc; height: 25px; margin-top: 4px;"></p>
          <p style="border-bottom: 1px dotted #ccc; height: 25px; margin-top: 4px;"></p>
          <p style="border-bottom: 1px dotted #ccc; height: 25px; margin-top: 4px;"></p>
          <p style="border-bottom: 1px dotted #ccc; height: 25px; margin-top: 4px;"></p>`;
      }

      let imgMarkup = "";
      if (s.gambar) {
        imgMarkup = `
          <div style="margin: 10px 0; text-align: center;">
            <img src="${s.gambar}" style="max-height: 250px; width: auto; border: 1px solid #ddd; padding: 4px; border-radius: 4px;" alt="Stimulus" />
            <p style="font-size: 8pt; color: #777; font-style: italic;">Sumber: Pollinations AI Stimulus Studio</p>
          </div>`;
      }

      soalContent += `
        <div style="margin-bottom: 25px; page-break-inside: avoid;">
          <table style="width: 100%; border:none; margin-bottom: 6px;">
            <tr style="border:none;">
              <td style="background-color: #2563eb; color: #ffffff; padding: 4px 10px; border-radius: 4px; width: 80px; font-weight: bold; font-size: 9pt; text-align:center; border:none;">BUTIR ${s.no}</td>
              <td style="text-align: right; font-size: 8pt; color: #555; border:none;">Level: <b>${s.level}</b> | Tipe: <b>${s.tipe}</b></td>
            </tr>
          </table>
          <p style="margin-top: 6px; font-weight: 500; font-size: 11pt; line-height: 1.5; color: #1e293b;">${s.pertanyaan}</p>
          ${imgMarkup}
          ${opsiMarkup}
        </div>
        <hr style="border:none; border-top: 1px solid #e2e8f0; margin: 20px 0;" />`;
    });

    let kunciMarkup = "";
    examData.soalList.forEach(s => {
      kunciMarkup += `
        <div style="margin-bottom: 18px; padding: 10px; background-color: #f8fafc; border-left: 4px solid #f59e0b;">
          <p style="margin: 0 0 4px 0; font-size: 10pt; font-weight: bold;">Butir Soal No. ${s.no} (${s.level} - ${s.tipe})</p>
          <p style="margin: 0 0 4px 0; font-size: 10pt;">Kunci Utama: <b style="color: #2563eb;">${s.kunci}</b></p>
          <p style="margin: 0 0 4px 0; font-size: 9pt; color: #475569; font-style: italic;"><b>Analisis Konseptual:</b> ${s.analisis}</p>
          ${s.rubrikPenilaian ? `<p style="margin:0; font-size: 9pt; color:#1e293b;"><b>Rubrik Kriteria Penilaian:</b> ${s.rubrikPenilaian}</p>` : ""}
        </div>`;
    });

    const docHtml = `
      <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
      <head>
        <title>Identitas Paket Ujian</title>
        <!--[if gte mso 9]>
        <xml>
          <w:WordDocument>
            <w:View>Print</w:View>
            <w:Zoom>100</w:Zoom>
            <w:DoNotOptimizeForBrowser/>
          </w:WordDocument>
        </xml>
        <![endif]-->
        <style>
          body { font-family: 'Arial', sans-serif; font-size: 11pt; line-height: 1.5; color: #333333; }
          .header-box { border: 2px solid #333333; padding: 12px; margin-bottom: 20px; }
          .kop-sekolah { text-align: center; font-weight: bold; font-size: 14pt; margin-bottom: 5px; text-transform: uppercase; }
          .sub-kop { text-align: center; font-size: 10pt; margin-bottom: 15px; border-bottom: 3px double #333; padding-bottom: 8px; }
          .meta-table { width: 100%; border-collapse: collapse; margin-bottom: 20px; }
          .meta-table td { border: none; padding: 4px; font-size: 10pt; vertical-align: top; }
          .h-section { font-size: 12pt; font-weight: bold; background-color: #f1f5f9; padding: 6px; border-left: 5px solid #1e3a8a; margin-top: 30px; margin-bottom: 15px; text-transform: uppercase; }
          table { border-collapse: collapse; width: 100%; margin-top: 10px; }
          th { background-color: #f2f2f2; font-weight: bold; padding: 8px; border: 1px solid #666; font-size: 10pt; text-align: center; }
          td { border: 1px solid #666; padding: 6px; font-size: 10pt; }
        </style>
      </head>
      <body>
        <div class="kop-sekolah">YAYASAN PENDIDIKAN NASIONAL GURU INDONESIA</div>
        <div class="kop-sekolah" style="font-size: 16pt;">${examData.headerInfo.sekolah}</div>
        <div class="sub-kop">Alamat Dokumen: Cetak Otomatis Sahabat Guru Assessment Suite v2.0</div>

        <div class="header-box">
          <table class="meta-table">
            <tr>
              <td style="width: 15%;">Mata Pelajaran</td>
              <td style="width: 2%;">:</td>
              <td style="width: 33%;"><b>${examData.headerInfo.mapel}</b></td>
              <td style="width: 15%;">Hari / Tanggal</td>
              <td style="width: 2%;">:</td>
              <td style="width: 33%;">............................</td>
            </tr>
            <tr>
              <td>Kelas / Semester</td>
              <td>:</td>
              <td>Kelas <b>${examData.headerInfo.kelas}</b> / <b>${examData.headerInfo.semester}</b></td>
              <td>Alokasi Waktu</td>
              <td>:</td>
              <td>90 Menit</td>
            </tr>
            <tr>
              <td>Kurikulum</td>
              <td>:</td>
              <td><b>${examData.headerInfo.kurikulum}</b></td>
              <td>Guru Pengampu</td>
              <td>:</td>
              <td><b>${examData.headerInfo.guru}</b></td>
            </tr>
          </table>
        </div>

        <div class="h-section">BAGIAN I. KISI-KISI & BLUEPRINT UTAMA ASESMEN</div>
        <table style="width:100%; border-collapse:collapse;">
          <thead>
            <tr>
              <th style="width: 5%;">No</th>
              <th style="width: 15%;">Materi</th>
              <th style="width: 25%;">Capaian Pembelajaran (CP)</th>
              <th style="width: 30%;">Indikator Butir Soal</th>
              <th style="width: 5%;">Lvl</th>
              <th style="width: 8%;">Bentuk</th>
              <th style="width: 7%;">Kunci</th>
              <th style="width: 5%;">Bobot</th>
            </tr>
          </thead>
          <tbody>
            ${kisiTableRows}
          </tbody>
        </table>

        <div style="page-break-before: always;"></div>

        <div class="h-section">BAGIAN II. LEMBAR SOAL RESMI SISWA</div>
        <p style="font-size: 9pt; font-style: italic; margin-bottom: 20px;">
          <b>PETUNJUK UMUM:</b> Bacalah dengan saksama seluruh stimulus bacaan atau gambar sebelum menentukan pilihan jawaban terbaikmu. Kerjakan soal yang lebih mudah terlebih dahulu dengan penuh integritas dan cinta kasih terhadap ilmu pengetahuan.
        </p>
        
        ${soalContent}

        <div style="page-break-before: always;"></div>

        <div class="h-section">BAGIAN III. KUNCI JAWABAN & PEDAGOGIS JALUR GURU</div>
        <p style="font-size: 10pt; margin-bottom: 12px;"><b>Ringkasan Distribusi Beban:</b> ${examData.analisisHotsLots.ringkasan}</p>
        ${kunciMarkup}
      </body>
      </html>
    `;

    const blob = new Blob(["\ufeff" + docHtml], { type: "application/msword;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // Pre-calculate stats datasets for stunning interactive figures
  const getLevelsChartData = () => {
    if (!examData) return [];
    
    // Count questions per level (C1 to C6)
    const counts: Record<string, number> = { C1: 0, C2: 0, C3: 0, C4: 0, C5: 0, C6: 0 };
    examData.soalList.forEach(s => {
      const lvl = s.level.toUpperCase();
      if (counts[lvl] !== undefined) {
        counts[lvl]++;
      }
    });

    return COGNITIVE_LEVELS.map(lvl => ({
      name: lvl.id,
      FullName: lvl.name,
      Jumlah: counts[lvl.id] || 0,
      color: lvl.color
    }));
  };

  const getHotsLotsChartData = () => {
    if (!examData) return [];
    let hots = 0;
    let lots = 0;

    examData.soalList.forEach(s => {
      if (["C4", "C5", "C6"].includes(s.level.toUpperCase())) {
        hots++;
      } else {
        lots++;
      }
    });

    return [
      { name: "HOTS (C4-C6)", value: hots, color: "#f43f5e" },
      { name: "LOTS/MOTS (C1-C3)", value: lots, color: "#10b981" }
    ];
  };

  const levelsData = getLevelsChartData();
  const hotsLotsData = getHotsLotsChartData();

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 flex flex-col selection:bg-blue-600 selection:text-white">
      {/* Visual Navigation Bar */}
      <nav className="bg-gradient-to-r from-blue-900 to-indigo-800 text-white shadow-lg sticky top-0 z-50 no-print">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex justify-between h-16 items-center">
            {/* Logo */}
            <div className="flex items-center gap-3">
              <div className="p-2.5 bg-blue-600/30 rounded-xl border border-blue-400/30 flex items-center justify-center shadow-inner">
                <Sparkles className="w-6 h-6 text-yellow-300 animate-pulse" />
              </div>
              <div>
                <span className="text-lg font-extrabold tracking-tight block">SAHABAT GURU</span>
                <span className="text-[10px] uppercase text-blue-200 tracking-wider font-semibold block -mt-1">AI-Exam Architect</span>
              </div>
            </div>

            {/* Quick Presets */}
            <div className="hidden md:flex items-center gap-2 bg-blue-950/50 p-1.5 rounded-xl border border-blue-800/60">
              <span className="text-xs text-blue-300 px-2 font-bold">Coba Preset Asesmen:</span>
              <button
                onClick={() => applyPresetTemplate("air")}
                className="px-3 py-1 text-xs font-semibold rounded-lg bg-blue-800/60 hover:bg-blue-700 hover:text-white transition"
              >
                🌊 Siklus Air (SD)
              </button>
              <button
                onClick={() => applyPresetTemplate("pancasila")}
                className="px-3 py-1 text-xs font-semibold rounded-lg bg-blue-800/60 hover:bg-blue-700 hover:text-white transition"
              >
                🇮🇩 Pancasila (SMP)
              </button>
              <button
                onClick={() => applyPresetTemplate("matematika")}
                className="px-3 py-1 text-xs font-semibold rounded-lg bg-blue-800/60 hover:bg-blue-700 hover:text-white transition"
              >
                📐 Bangun Ruang (SMA)
              </button>
            </div>

            {/* Badge Indicator */}
            <div className="flex items-center gap-2">
              <span className="text-xs font-bold leading-none bg-emerald-600 text-white px-2.5 py-1.5 rounded-full inline-flex items-center gap-1.5">
                <span className="w-1.5 h-1.5 rounded-full bg-white animate-ping"></span>
                v2.1 Production
              </span>
            </div>
          </div>
        </div>
      </nav>

      {/* Main Content Layout */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* LEFT COLUMN: Configurations & Interactive Controls */}
          <aside className="lg:col-span-4 space-y-6 no-print">
            
            {/* SECTION 1: Base Configuration */}
            <section className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden transition hover:shadow-md">
              <div className="bg-slate-800 text-white p-4 flex items-center gap-2.5">
                <Settings className="w-5 h-5 text-blue-400" />
                <h2 className="font-bold text-xs uppercase tracking-wider text-slate-100">Konfigurasi Sekolah & Pengampu</h2>
              </div>
              <div className="p-5 space-y-4">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Jenjang Sekolah</label>
                    <select
                      value={jenjang}
                      onChange={(e) => setJenjang(e.target.value)}
                      className="w-full mt-1 p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm text-slate-700 font-semibold focus:outline-none focus:ring-2 focus:ring-blue-600"
                    >
                      <option value="SD/MI">SD / MI</option>
                      <option value="SMP/MTs">SMP / MTs</option>
                      <option value="SMA/MA">SMA / MA</option>
                      <option value="SMK">SMK Republik</option>
                    </select>
                  </div>
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Tingkat Kelas</label>
                    <input
                      type="text"
                      value={kelas}
                      onChange={(e) => setKelas(e.target.value)}
                      className="w-full mt-1 p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-blue-600"
                      placeholder="Misal: IV, IX, XII"
                    />
                  </div>
                  <div className="col-span-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Nama Sekolah / Madrasah</label>
                    <div className="relative mt-1">
                      <School className="absolute left-2.5 top-2.5 w-4 h-4 text-slate-400" />
                      <input
                        type="text"
                        value={namaSekolah}
                        onChange={(e) => setNamaSekolah(e.target.value)}
                        className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold focus:outline-none focus:ring-2 focus:ring-blue-600"
                        placeholder="Contoh: MI Congko"
                      />
                    </div>
                  </div>
                  <div className="col-span-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Nama Guru Penyusun</label>
                    <div className="relative mt-1">
                      <User className="absolute left-2.5 top-2.5 w-4 h-4 text-slate-400" />
                      <input
                        type="text"
                        value={namaGuru}
                        onChange={(e) => setNamaGuru(e.target.value)}
                        className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold focus:outline-none focus:ring-2 focus:ring-blue-600"
                      />
                    </div>
                  </div>
                  <div className="col-span-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Mata Pelajaran</label>
                    <input
                      type="text"
                      value={mapel}
                      onChange={(e) => setMapel(e.target.value)}
                      className="w-full mt-1 p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-blue-600"
                      placeholder="Contoh: IPAS"
                    />
                  </div>
                </div>
              </div>
            </section>

            {/* SECTION 2: Curriculum Configuration */}
            <section className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden transition hover:shadow-md">
              <div className="bg-slate-800 text-white p-4 flex items-center gap-2.5">
                <BookOpen className="w-5 h-5 text-emerald-400" />
                <h2 className="font-bold text-xs uppercase tracking-wider text-slate-100">Identitas Capaian / Kurikulum</h2>
              </div>
              <div className="p-5 space-y-4">
                <div>
                  <label className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Jenis Kurikulum</label>
                  <select
                    value={kurikulum}
                    onChange={(e) => setKurikulum(e.target.value)}
                    className="w-full mt-1 p-2.5 bg-blue-50 border border-blue-200 rounded-lg text-sm font-bold text-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
                  >
                    <option value="merdeka">Kurikulum Merdeka (Capaian Pembelajaran)</option>
                    <option value="k13">Kurikulum 2013 / K-13 (KI & Kompetensi Dasar)</option>
                    <option value="KBC">Kurikulum KBC (Berbasis Kompetensi)</option>
                    <option value="Hybrid">Kurikulum Hybrid (Merdeka & K-13 Kombinasi)</option>
                  </select>
                </div>
                <div>
                  <span className="text-[11px] font-extrabold text-blue-600 uppercase tracking-tight block">
                    {kurikulum === "merdeka" ? "Input Teks Capaian Pembelajaran (CP)" : "Input Teks Kompetensi Dasar (KD)"}
                  </span>
                  <textarea
                    value={mainInput}
                    onChange={(e) => setMainInput(e.target.value)}
                    className="w-full mt-1.5 p-3 bg-white border border-slate-200 rounded-xl h-28 text-sm placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 font-medium"
                    placeholder="Tuliskan kompetensi dasar pelajaran atau salin materi dari modul ajar Anda di sini..."
                  />
                  <div className="flex gap-2 items-start mt-2 text-[10px] text-slate-400 bg-slate-50 p-2.5 rounded-lg border border-slate-100">
                    <Info className="w-3.5 h-3.5 text-blue-500 shrink-0 mt-0.5" />
                    <p className="italic">AI Sahabat Guru akan menyaring esensi materi untuk menyusun stimulus soal secara profesional.</p>
                  </div>
                </div>
              </div>
            </section>

            {/* SECTION 3: Cognitive & Question Matrix */}
            <section className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden transition hover:shadow-md">
              <div className="bg-slate-800 text-white p-4 flex items-center gap-2.5">
                <Layers className="w-5 h-5 text-rose-400" />
                <h2 className="font-bold text-xs uppercase tracking-wider text-slate-100">Atur Sebaran Tingkat Kognitif</h2>
              </div>
              <div className="p-5 space-y-6">
                {/* Lots vs Hots weight slider */}
                <div>
                  <div className="flex justify-between items-center mb-1.5 text-[10.5px]">
                    <span className="font-bold text-slate-500 uppercase tracking-wider">Proporsi Kesulitan</span>
                    <span className="font-bold text-blue-600 bg-blue-50 px-2 py-0.5 rounded-full border border-blue-100">
                      {proportionHotsLots < 40 ? "LOTS DOMINAN" : proportionHotsLots > 65 ? "HOTS DOMINAN" : "MEDIUM (BERIMBANG)"} ({proportionHotsLots}% : {100 - proportionHotsLots}%)
                    </span>
                  </div>
                  <input
                    type="range"
                    min="10"
                    max="90"
                    step="5"
                    value={proportionHotsLots}
                    onChange={(e) => setProportionHotsLots(Number(e.target.value))}
                    className="w-full h-2 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-blue-600"
                  />
                  <div className="flex justify-between mt-1 text-[9px] text-slate-400 font-bold">
                    <span>SEDIKIT SOAL HOTS</span>
                    <span>BANYAK SOAL HOTS</span>
                  </div>
                </div>

                {/* Dominant Select */}
                <div>
                  <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Level Dominan yang Diharapkan</label>
                  <select
                    value={dominantLevel}
                    onChange={(e) => setDominantLevel(e.target.value)}
                    className="w-full mt-1 p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-semibold text-slate-700"
                  >
                    <option value="C1">C1: Mengingat (LOTS)</option>
                    <option value="C2">C2: Memahami (LOTS)</option>
                    <option value="C3">C3: Mengaplikasikan (MOTS)</option>
                    <option value="C4">C4: Menganalisis (HOTS)</option>
                    <option value="C5">C5: Mengevaluasi (HOTS)</option>
                    <option value="C6">C6: Mencipta (HOTS)</option>
                  </select>
                </div>

                {/* Stylized Settings */}
                <div className="space-y-2">
                  <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Pendekatan Penyusunan Soal</span>
                  
                  <label className="flex items-start gap-3 p-3 rounded-xl border border-slate-100 hover:bg-slate-50 cursor-pointer transition">
                    <input
                      type="checkbox"
                      checked={stimulusBased}
                      onChange={(e) => setStimulusBased(e.target.checked)}
                      className="w-4 h-4 rounded mt-1 text-blue-600 focus:ring-blue-500 border-slate-300"
                    />
                    <div className="flex-1">
                      <span className="block text-xs font-bold text-slate-700">Berbasis Konteks & Stimulus</span>
                      <span className="block text-[10px] text-slate-400 italic">Setiap butir soal diawali narasi studi kasus, data tabel rujukan, atau infografis.</span>
                    </div>
                  </label>

                  <label className="flex items-start gap-3 p-3 rounded-xl border border-slate-100 hover:bg-slate-50 cursor-pointer transition">
                    <input
                      type="checkbox"
                      checked={interdisciplinary}
                      onChange={(e) => setInterdisciplinary(e.target.checked)}
                      className="w-4 h-4 rounded mt-1 text-blue-600 focus:ring-blue-500 border-slate-300"
                    />
                    <div className="flex-1">
                      <span className="block text-xs font-bold text-slate-700">Kembalikan Kasih & Empati Sosial</span>
                      <span className="block text-[10px] text-slate-400 italic">Bimbing moral akhlak siswa dengan narasi kepedulian sesama & kelestarian alam nusantara.</span>
                    </div>
                  </label>
                </div>

                {/* ADVANCED COUNTER CARDS: Sebaran Soal Mandiri */}
                <div className="space-y-3">
                  <div className="flex justify-between items-center pb-2 border-b border-slate-100">
                    <span className="text-[11px] font-bold text-slate-700 uppercase tracking-wider">Pengaturan Jumlah Butir (C1 - C6)</span>
                    <span className="text-[9.5px] font-extrabold text-blue-600 bg-blue-50 px-2 py-0.5 rounded">
                      {totalQuestionsRequested > 0 ? `${totalQuestionsRequested} Butir Diatur` : "AI Auto (5 Butir)"}
                    </span>
                  </div>
                  
                  <p className="text-[10px] text-slate-400 leading-normal">
                    *Isi angka pada tipe soal jika Anda menghendaki modul custom. Jika dibiarkan 0 semua, AI akan merancang paket seimbang default sebanyak <b>tepat 5 soal</b>.
                  </p>

                  <div className="space-y-2 max-h-96 overflow-y-auto pr-1">
                    {COGNITIVE_LEVELS.map(lvl => (
                      <div key={lvl.id} className="bg-slate-50 rounded-xl p-3 border border-slate-200">
                        <div className="flex justify-between items-center mb-2">
                          <span className="text-[10px] font-bold text-slate-700 uppercase tracking-widest inline-flex items-center gap-1">
                            <span className="w-1.5 h-1.5 rounded-full" style={{ backgroundColor: lvl.color }}></span>
                            {lvl.name}
                          </span>
                          <span className="text-[9px] font-semibold text-slate-400 italic">{lvl.desc.replace(/,.*/, "")}</span>
                        </div>
                        
                        {/* 4 Interactive Type Counters */}
                        <div className="grid grid-cols-4 gap-1.5">
                          {["pg", "pgk", "isian", "uraian"].map(type => {
                            const currentVal = customDistribution[lvl.id]?.[type] || 0;
                            return (
                              <div key={type} className="bg-white p-1.5 rounded-lg border border-slate-200 flex flex-col items-center">
                                <span className="text-[8px] font-extrabold text-slate-400 uppercase tracking-wider mb-1">{type}</span>
                                <div className="flex items-center gap-1.5 w-full justify-between px-0.5">
                                  <button
                                    type="button"
                                    onClick={() => modifyCounter(lvl.id, type, -1)}
                                    className="p-1 rounded bg-slate-100 hover:bg-slate-200 text-slate-600 transition"
                                  >
                                    <Minus className="w-2.5 h-2.5" />
                                  </button>
                                  <span className="text-xs font-bold text-blue-900">{currentVal}</span>
                                  <button
                                    type="button"
                                    onClick={() => modifyCounter(lvl.id, type, 1)}
                                    className="p-1 rounded bg-slate-100 hover:bg-slate-200 text-slate-600 transition"
                                  >
                                    <Plus className="w-2.5 h-2.5" />
                                  </button>
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </div>
                    ))}
                  </div>

                  {totalQuestionsRequested > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        const reseted: Record<string, Record<string, number>> = {};
                        COGNITIVE_LEVELS.forEach(lvl => {
                          reseted[lvl.id] = { pg: 0, pgk: 0, isian: 0, uraian: 0 };
                        });
                        setCustomDistribution(reseted);
                      }}
                      className="text-xs text-red-600 font-bold flex items-center gap-1 hover:underline pt-1"
                    >
                      <RotateCcw className="w-3.5 h-3.5" /> Reset Sebaran Kustom
                    </button>
                  )}
                </div>

              </div>
            </section>

            {/* PROCESS GENERATE TRIGGER */}
            <button
              onClick={handleGenerateExam}
              disabled={loading}
              className={`w-full text-white font-bold py-5 rounded-2xl shadow-lg transition-all duration-300 transform active:scale-95 flex flex-col items-center gap-1 cursor-pointer ${
                loading
                  ? "bg-slate-400 cursor-not-allowed"
                  : "bg-gradient-to-r from-blue-600 to-indigo-700 hover:from-blue-700 hover:to-indigo-800 hover:-translate-y-0.5"
              }`}
            >
              <div className="flex items-center gap-2">
                <Wand2 className={`w-5.5 h-5.5 ${loading ? "animate-spin text-yellow-200" : "text-yellow-300"}`} />
                <span className="text-base tracking-wide uppercase">Generasi Paket Modul</span>
              </div>
              <span className="text-[10px] opacity-80 font-normal uppercase tracking-widest text-blue-100">
                {totalQuestionsRequested > 0 ? `Buat ${totalQuestionsRequested} Soal Pilihan Anda` : "Kisi-kisi + Soal + Kunci (Isi 5)"}
              </span>
            </button>

            {/* Display loading block or error text */}
            {loading && (
              <div className="bg-blue-50 border border-blue-200 rounded-2xl p-4 space-y-3 animate-pulse">
                <div className="flex items-center gap-2 text-blue-700">
                  <Wand2 className="w-4 h-4 animate-spin text-blue-600" />
                  <span className="text-xs font-bold uppercase tracking-wider">Mesin AI Merancang Asesmen...</span>
                </div>
                <p className="text-xs font-medium text-blue-600">{loadingStep}</p>
                <div className="w-full bg-slate-200 rounded-full h-1.5 overflow-hidden">
                  <div className="bg-blue-600 h-1.5 rounded-full" style={{ width: "75%", transition: "width 3s ease" }}></div>
                </div>
              </div>
            )}

            {errorText && (
              <div className="bg-red-50 border border-red-200 text-red-800 rounded-2xl p-4 flex gap-2.5 items-start">
                <AlertCircle className="w-5 h-5 text-red-500 shrink-0 mt-0.5" />
                <div className="text-xs">
                  <span className="font-bold uppercase tracking-wider block mb-0.5">Koreksi Diperlukan:</span>
                  <p className="font-medium text-red-700">{errorText}</p>
                </div>
              </div>
            )}

          </aside>

          {/* RIGHT COLUMN: Output Tabs View with Exports */}
          <div className="lg:col-span-8 space-y-6">
            
            {/* Elegant Tabs Controller */}
            <div className="flex gap-1.5 p-1 bg-slate-200/60 rounded-xl border border-slate-300/40 no-print">
              <button
                onClick={() => setActiveTab("kisi")}
                className={`flex-1 py-3 text-xs font-bold rounded-lg transition-all flex items-center justify-center gap-1.5 ${
                  activeTab === "kisi" ? "bg-white text-blue-700 shadow-sm" : "text-slate-500 hover:text-slate-800"
                }`}
              >
                <Layers className="w-4 h-4" />
                Kisi-kisi Blueprint
              </button>
              <button
                onClick={() => setActiveTab("rumusan")}
                className={`flex-1 py-3 text-xs font-bold rounded-lg transition-all flex items-center justify-center gap-1.5 ${
                  activeTab === "rumusan" ? "bg-white text-blue-700 shadow-sm" : "text-slate-500 hover:text-slate-800"
                }`}
              >
                <FileText className="w-4 h-4" />
                Daftar Soal Siswa
              </button>
              <button
                onClick={() => setActiveTab("analisis")}
                className={`flex-1 py-3 text-xs font-bold rounded-lg transition-all flex items-center justify-center gap-1.5 ${
                  activeTab === "analisis" ? "bg-white text-blue-700 shadow-sm" : "text-slate-500 hover:text-slate-800"
                }`}
              >
                <KeyRound className="w-4 h-4" />
                Kunci & Analisis HOTS
              </button>
            </div>

            {/* TAB CONTENT: KISI-KISI / BLUEPRINT */}
            {activeTab === "kisi" && (
              <div className="bg-white rounded-2xl p-6 md:p-8 border border-slate-200 shadow-sm space-y-6">
                
                {/* Header widget */}
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 pb-4 border-b border-slate-100 no-print">
                  <div>
                    <h3 className="text-slate-800 text-lg font-bold flex items-center gap-2">
                      <Layers className="text-blue-600 w-5 h-5" />
                      Kisi-kisi & Blueprint Ujian
                    </h3>
                    <p className="text-xs text-slate-400 mt-0.5">Pemetaan sistematis materi, alur pencapaian, kognitif, indikator, dan rubrik skor.</p>
                  </div>
                  
                  {examData && (
                    <div className="flex items-center gap-2 text-[10.5px]">
                      <button
                        onClick={handleExportXLS}
                        className="font-bold bg-emerald-50 text-emerald-700 border border-emerald-200 px-3.5 py-2 rounded-xl hover:bg-emerald-100 transition inline-flex items-center gap-1.5 cursor-pointer"
                      >
                        <FileSpreadsheet className="w-4 h-4" />
                        Unduh XLS
                      </button>
                      <button
                        onClick={handleExportWord}
                        className="font-bold bg-blue-50 text-blue-700 border border-blue-200 px-3.5 py-2 rounded-xl hover:bg-blue-100 transition inline-flex items-center gap-1.5 cursor-pointer"
                      >
                        <Download className="w-4 h-4" />
                        Unduh MS Word
                      </button>
                      <button
                        onClick={() => window.print()}
                        className="font-bold bg-slate-100 text-slate-700 border border-slate-200 px-3.5 py-2 rounded-xl hover:bg-slate-200 transition inline-flex items-center gap-1.5 cursor-pointer"
                      >
                        <Printer className="w-4 h-4" />
                        Cetak Kertas
                      </button>
                    </div>
                  )}
                </div>

                {examData ? (
                  <div className="space-y-6">
                    {/* Identification Header block */}
                    <div className="bg-slate-50 rounded-xl p-4 border border-slate-200/70 text-xs text-slate-600 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 font-medium">
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Sekolah / Madrasah</span>
                        <span className="font-bold text-slate-800 text-sm block">{examData.headerInfo.sekolah}</span>
                      </div>
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Tingkat Kelas & Semester</span>
                        <span className="font-bold text-slate-800 text-sm block">Kelas {examData.headerInfo.kelas} / Ganjil</span>
                      </div>
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Kurikulum Pengacu</span>
                        <span className="font-bold text-slate-800 text-sm block">{examData.headerInfo.kurikulum}</span>
                      </div>
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Mata Pelajaran Utama</span>
                        <span className="font-bold text-slate-800 text-sm block">{examData.headerInfo.mapel}</span>
                      </div>
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Guru Pengampu</span>
                        <span className="font-bold text-slate-800 text-sm block">{examData.headerInfo.guru}</span>
                      </div>
                      <div>
                        <span className="text-[9px] text-slate-400 uppercase tracking-wider block">Tahun Pelajaran</span>
                        <span className="font-bold text-slate-800 text-sm block">{examData.headerInfo.tahunAjaran}</span>
                      </div>
                    </div>

                    {/* Blueprint Table */}
                    <div className="overflow-x-auto rounded-xl border border-slate-200">
                      <table className="w-full text-left border-collapse text-xs md:text-sm">
                        <thead>
                          <tr className="bg-slate-100 border-b border-slate-200 text-slate-500 uppercase tracking-wider text-[10px] font-bold">
                            <th className="p-3 text-center border-r border-slate-200 w-12">No</th>
                            <th className="p-3 w-40 border-r border-slate-200">Materi</th>
                            <th className="p-3 w-64 border-r border-slate-200">Kompetensi CP / KD</th>
                            <th className="p-3 w-72 border-r border-slate-200">Indikator Soal</th>
                            <th className="p-3 text-center border-r border-slate-200">Level</th>
                            <th className="p-3 text-center border-r border-slate-200">Bentuk</th>
                            <th className="p-3 text-center border-r border-slate-200">Bobot</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200 text-slate-700 font-medium">
                          {examData.kisiKisi.map((k: KisiKisiItem) => {
                            const isHotsVal = ["C4", "C5", "C6"].includes(k.level.toUpperCase());
                            return (
                              <tr key={k.no} className="hover:bg-slate-50 transition-colors">
                                <td className="p-3 text-center border-r border-slate-100 font-bold bg-slate-50 w-12">{k.no}</td>
                                <td className="p-3 border-r border-slate-100 font-bold text-slate-800">{k.materi}</td>
                                <td className="p-3 border-r border-slate-100 text-[11px] leading-relaxed font-normal text-slate-600">{k.atpOrKd}</td>
                                <td className="p-3 border-r border-slate-100 text-[11px] leading-relaxed font-normal text-slate-500 italic">{k.indikator}</td>
                                <td className="p-3 text-center border-r border-slate-100">
                                  <span className={`inline-block px-2.5 py-1 rounded-md text-[10px] font-black ${
                                    isHotsVal
                                      ? "bg-rose-50 text-rose-600 border border-rose-100"
                                      : "bg-emerald-50 text-emerald-600 border border-emerald-100"
                                  }`}>
                                    {k.level}
                                  </span>
                                </td>
                                <td className="p-3 text-center border-r border-slate-100 uppercase tracking-wider font-extrabold text-[10.5px] text-indigo-700 bg-indigo-50/20">{k.bentuk}</td>
                                <td className="p-3 text-center font-bold text-slate-600 bg-slate-50/40">{k.bobot}</td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : (
                  <div className="py-24 text-center">
                    <Layers className="w-16 h-16 mx-auto text-slate-300 stroke-1 mb-3 animate-bounce" />
                    <p className="text-slate-400 text-sm font-semibold max-w-sm mx-auto">
                      Belum ada draf naskah asesmen. Masukkan Capaian Pembelajaran di panel kiri lalu klik GENERATE PACK.
                    </p>
                  </div>
                )}

              </div>
            )}

            {/* TAB CONTENT: THE EXAM QUESTIONS */}
            {activeTab === "rumusan" && (
              <div className="bg-white rounded-2xl p-6 md:p-8 border border-slate-200 shadow-sm space-y-6">
                
                {/* Header controls with exports */}
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 pb-4 border-b border-slate-100 no-print">
                  <div>
                    <h3 className="text-slate-800 text-lg font-bold flex items-center gap-2">
                      <FileText className="text-blue-600 w-5 h-5" />
                      Lembar Naskah Ujian Resmi
                    </h3>
                    <p className="text-xs text-slate-400 mt-0.5">Naskah soal lengkap siswa pendukung stimulus gambar, deskripsi prompt, dan opsi.</p>
                  </div>
                  
                  {examData && (
                    <div className="flex items-center gap-2 text-[10.5px]">
                      <button
                        onClick={handleExportWord}
                        className="font-bold bg-blue-50 text-blue-700 border border-blue-200 px-3.5 py-2 rounded-xl hover:bg-blue-100 transition inline-flex items-center gap-1.5 cursor-pointer"
                      >
                        <Download className="w-4 h-4" />
                        Ekspor ke MS Word (.doc)
                      </button>
                      <button
                        onClick={() => window.print()}
                        className="font-bold bg-slate-100 text-slate-700 border border-slate-200 px-3.5 py-2 rounded-xl hover:bg-slate-200 transition inline-flex items-center gap-1.5 cursor-pointer"
                      >
                        <Printer className="w-4 h-4" />
                        Cetak Paket Kertas
                      </button>
                    </div>
                  )}
                </div>

                {examData ? (
                  <div className="space-y-6">
                    
                    {/* Standard Indonesian School Header style (Kop Ujian) */}
                    <div className="border-4 border-slate-800 bg-slate-50/50 p-6 rounded-2xl relative space-y-4">
                      <div className="text-center font-extrabold pb-3 border-b-2 border-slate-300">
                        <span className="text-[10px] tracking-widest text-slate-400 block uppercase font-bold">Dokumen Evaluasi Belajar Resmi</span>
                        <span className="text-base text-slate-800 uppercase block">{examData.headerInfo.sekolah}</span>
                        <span className="text-[10px] italic text-slate-500 font-normal">Sistem Bank Evaluasi & Asesmen Pintar Indonesia — Sahabat Guru</span>
                      </div>

                      {/* Info grid in standard paper look */}
                      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 text-xs font-semibold text-slate-600">
                        <div>
                          <span className="text-[9px] text-slate-400 uppercase font-bold block">Ujian</span>
                          <span className="text-slate-800 block text-xs">{examData.headerInfo.mapel}</span>
                        </div>
                        <div>
                          <span className="text-[9px] text-slate-400 uppercase font-bold block">Kelas / Tingkat</span>
                          <span className="text-slate-800 block text-xs">Kelas {examData.headerInfo.kelas}</span>
                        </div>
                        <div>
                          <span className="text-[9px] text-slate-400 uppercase font-bold block">Tahun Ajaran</span>
                          <span className="text-slate-800 block text-xs">{examData.headerInfo.tahunAjaran}</span>
                        </div>
                        <div>
                          <span className="text-[9px] text-slate-400 uppercase font-bold block">Kurikulum</span>
                          <span className="text-indigo-700 font-bold block text-xs">{examData.headerInfo.kurikulum}</span>
                        </div>
                      </div>

                      {/* Student fill indicators */}
                      <div className="bg-white p-3 rounded-lg border border-slate-200 text-xs flex justify-between gap-4 font-bold text-slate-500">
                        <div>Nama Siswa : ...................................</div>
                        <div>No. Absen : .............</div>
                        <div>Nilai : ................</div>
                      </div>
                    </div>

                    {/* Instruction Box */}
                    <div className="bg-slate-50 rounded-xl p-4 border border-slate-200">
                      <h4 className="font-bold text-slate-700 text-xs uppercase tracking-wide mb-1.5 flex items-center gap-1.5">
                        <Info className="w-4 h-4 text-blue-600" /> Patokan Pengerjaan Soal:
                      </h4>
                      <p className="text-xs text-slate-500 leading-relaxed font-medium">
                        Bacalah dengan cermat setiap stimulus (bacaan/studi kasus/gambar) sebelum menentukan jawaban. Kerjakan soal-soal ini secara mendiri dengan menjunjung nilai integritas (jujur) dan penuh dedikasi cinta kasih.
                      </p>
                    </div>

                    {/* Questions Array Render */}
                    <div className="space-y-6">
                      {examData.soalList.map((s: SoalItem) => (
                        <div key={s.no} className="border border-slate-200 rounded-xl p-6 bg-white shadow-sm space-y-4 hover:shadow transition relative break-inside-avoid">
                          
                          {/* Top pill badge */}
                          <div className="flex justify-between items-center pb-2 border-b border-slate-100">
                            <span className="bg-blue-600 text-white text-[10px] font-black px-3 py-1 rounded-full uppercase tracking-wider">
                              Butir {s.no}
                            </span>
                            <div className="flex items-center gap-1.5 text-[9px] font-extrabold text-slate-400 uppercase">
                              <span className="bg-slate-100 text-slate-500 px-2 py-0.5 rounded border border-slate-200">{s.level}</span>
                              <span className="bg-slate-100 text-slate-500 px-2 py-0.5 rounded border border-slate-200">{s.tipe}</span>
                            </div>
                          </div>

                          {/* Pertanyaan teks */}
                          <p className="text-slate-800 font-semibold text-sm leading-relaxed whitespace-pre-line">
                            {s.pertanyaan}
                          </p>

                          {/* Optional visual stimulus (Pollinations AI) */}
                          {s.gambar && (
                            <div className="bg-slate-50 p-2.5 rounded-xl border border-slate-150 flex flex-col items-center">
                              <img
                                src={s.gambar}
                                alt={`Stimulus visual no ${s.no}`}
                                className="max-h-60 rounded-lg object-cover shadow-sm transition hover:scale-101 hover:shadow-md cursor-zoom-in"
                                onError={(e) => {
                                  // Fallback layout when offline or error
                                  (e.target as HTMLElement).style.display = "none";
                                }}
                              />
                              {s.promptManualAi && (
                                <p className="text-[10px] text-slate-400 text-center italic mt-2 max-w-lg">
                                  <b>Prompt Detail Cetak Tinggi:</b> &ldquo;{s.promptManualAi}&rdquo;
                                </p>
                              )}
                            </div>
                          )}

                          {/* Options Block logic */}
                          {s.tipe === "PG" && s.opsi && (
                            <div className="grid grid-cols-1 md:grid-cols-2 gap-3 pt-2 text-xs">
                              {s.opsi.map((o, optIdx) => (
                                <div
                                  key={optIdx}
                                  className="p-3 border border-slate-200 rounded-xl flex items-start gap-2.5 hover:bg-slate-50 transition cursor-pointer font-medium"
                                >
                                  <span className="font-extrabold text-blue-600 shrink-0">
                                    {String.fromCharCode(65 + optIdx)}.
                                  </span>
                                  <span className="text-slate-700">{o}</span>
                                </div>
                              ))}
                            </div>
                          )}

                          {s.tipe === "PGK" && s.opsi && (
                            <div className="space-y-2.5 pt-2 text-xs">
                              <p className="text-[10.5px] text-slate-500 italic mb-2 font-medium">
                                *Pilihlah seluruh alternatif pernyataan yang akurat di bawah ini dengan mencentang kotak:
                              </p>
                              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                                {s.opsi.map((o, optIdx) => (
                                  <div
                                    key={optIdx}
                                    className="p-3 border border-slate-200 rounded-xl flex items-start gap-3 hover:bg-slate-50 transition cursor-pointer font-semibold text-slate-700"
                                  >
                                    <input
                                      type="checkbox"
                                      disabled
                                      className="w-4 h-4 mt-0.5 rounded text-blue-600 border-slate-300"
                                    />
                                    <span>{o}</span>
                                  </div>
                                ))}
                              </div>
                            </div>
                          )}

                          {s.tipe === "ISIAN" && (
                            <div className="pt-2">
                              <span className="text-[10px] text-slate-400 font-bold uppercase">Lembar Isian Singkat</span>
                              <div className="w-full mt-1.5 border-b-2 border-dotted border-slate-300 h-10"></div>
                            </div>
                          )}

                          {s.tipe === "URAIAN" && (
                            <div className="pt-2">
                              <span className="text-[10px] text-slate-400 font-bold uppercase">Lembar Jawaban Esai Siswa (Jelaskan secara logis)</span>
                              <div className="space-y-3 mt-1.5">
                                <div className="border-b border-dotted border-slate-300 h-8"></div>
                                <div className="border-b border-dotted border-slate-300 h-8"></div>
                                <div className="border-b border-dotted border-slate-300 h-8"></div>
                                <div className="border-b border-dotted border-slate-300 h-8"></div>
                              </div>
                            </div>
                          )}

                          {/* Rubrik detail preview in exam but highlighted for prints */}
                          {s.rubrikPenilaian && (
                            <div className="bg-amber-50/50 p-3 rounded-lg border border-amber-200/50 text-xs m-1 rounded-xl">
                              <span className="font-extrabold text-amber-700 block text-[10px] uppercase">Rujukan Penskoran Guru:</span>
                              <p className="text-slate-600 font-medium">{s.rubrikPenilaian}</p>
                            </div>
                          )}

                        </div>
                      ))}
                    </div>

                  </div>
                ) : (
                  <div className="py-24 text-center">
                    <FileText className="w-16 h-16 mx-auto text-slate-300 stroke-1 mb-3 animate-bounce" />
                    <p className="text-slate-400 text-sm font-semibold max-w-sm mx-auto">
                      Belum ada naskah soal. Silakan masukkan parameter di bagian kiri dan klik GENERATE FULL PACK.
                    </p>
                  </div>
                )}

              </div>
            )}

            {/* TAB CONTENT: ANSWER KEYS & PEDAGOGICAL ANALYTICS */}
            {activeTab === "analisis" && (
              <div className="space-y-6">
                
                {/* Official Keys Section */}
                <div className="bg-slate-900 text-white rounded-2xl p-6 md:p-8 shadow-xl space-y-6">
                  <div className="flex justify-between items-center border-b border-slate-800 pb-4">
                    <div>
                      <h3 className="text-yellow-400 text-lg font-extrabold flex items-center gap-2">
                        <KeyRound className="w-5 h-5 text-yellow-400" />
                        Kunci Jawaban Resmi & Rubrik Eksklusif
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">Pegangan rahasia Guru dalam mengoreksi pengerjaan lembar ujian siswa.</p>
                    </div>
                  </div>

                  {examData ? (
                    <div className="divide-y divide-slate-800">
                      {examData.soalList.map((sOnKey: SoalItem) => (
                        <div key={sOnKey.no} className="py-4 space-y-2">
                          <div className="flex justify-between items-center text-xs font-bold text-slate-400">
                            <span>No. {sOnKey.no} ({sOnKey.level} - {sOnKey.tipe})</span>
                            <span className="text-[10px] text-yellow-300 bg-yellow-400/10 px-2 py-0.5 rounded border border-yellow-400/20">{sOnKey.tipe === "PG" ? "PG TUNGGAL" : sOnKey.tipe}</span>
                          </div>
                          
                          {/* Correct Key statement */}
                          <div className="text-sm font-semibold text-slate-100 flex items-start gap-1">
                            <span className="text-slate-400 font-bold">Kunci:</span>
                            <span className="text-yellow-300 font-extrabold block pl-1 bg-yellow-400/5 px-2 py-1 rounded border border-yellow-400/20">{sOnKey.kunci}</span>
                          </div>

                          <div className="text-[11.5px] text-slate-300 leading-relaxed font-normal bg-slate-950/40 p-3 rounded-xl border border-slate-800">
                            <span className="font-extrabold text-blue-400 block text-[9.5px] uppercase tracking-wider mb-0.5">Analisis Pedagogis Keilmuan:</span>
                            {sOnKey.analisis}
                          </div>

                          {sOnKey.rubrikPenilaian && (
                            <div className="text-[11.5px] text-slate-300 leading-relaxed font-normal bg-amber-950/20 p-3 rounded-xl border border-amber-900/40">
                              <span className="font-extrabold text-amber-400 block text-[9.5px] uppercase tracking-wider mb-0.5">Rubrik Nilai/Kriteria Esai:</span>
                              {sOnKey.rubrikPenilaian}
                            </div>
                          )}
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="text-slate-500 text-sm font-medium italic">Tidak ada rincian data kunci. Silakan jalankan generate terlebih dahulu.</p>
                  )}
                </div>

                {/* Cognitive Distribution Charts with RECHARTS */}
                {examData && (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6 no-print">
                    
                    {/* CHART 1: SEBARAN COGNITIVE (C1 - C6) BAR */}
                    <div className="bg-white rounded-2xl p-6 border border-slate-200 shadow-sm flex flex-col justify-between">
                      <div>
                        <h4 className="font-bold text-slate-800 text-xs uppercase tracking-wider flex items-center gap-1.5">
                          <BarChart3 className="w-4 h-4 text-blue-600" /> Sebaran Kognitif Taksonomi (C1 - C6)
                        </h4>
                        <p className="text-[11.5px] text-slate-400 mt-1">Representasi visual frekuensi butir pertanyaan di setiap tingkatan.</p>
                      </div>

                      <div className="h-64 my-4 w-full">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={levelsData} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                            <XAxis dataKey="name" stroke="#64748b" fontSize={11} tickLine={false} />
                            <YAxis stroke="#64748b" fontSize={11} allowDecimals={false} />
                            <Tooltip
                              contentStyle={{ background: "#0f172a", border: "none", borderRadius: "8px", color: "#fff", fontSize: "11px" }}
                              formatter={(value: any, name: any, props: any) => [`${value} Soal`, `Level`]}
                            />
                            <Bar dataKey="Jumlah" radius={[4, 4, 0, 0]}>
                              {levelsData.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      </div>

                      <div className="text-[10px] text-slate-400 italic">
                        *Direkomendasikan level dominan menyentuh minimal 2 butir untuk keleluasaan model kognitif.
                      </div>
                    </div>

                    {/* CHART 2: SEBARAN LOTS VS HOTS PIE */}
                    <div className="bg-white rounded-2xl p-6 border border-slate-200 shadow-sm flex flex-col justify-between">
                      <div>
                        <h4 className="font-bold text-slate-800 text-xs uppercase tracking-wider flex items-center gap-1.5">
                          <BarChart3 className="w-4 h-4 text-rose-500" /> Rasio Berpikir Rendah vs Tinggi (LOTS : HOTS)
                        </h4>
                        <p className="text-[11.5px] text-slate-400 mt-1">Komparasi berpikir teoritis dasar dengan kompetensi kritis analitis.</p>
                      </div>

                      <div className="h-64 my-4 w-full flex items-center justify-center relative">
                        <ResponsiveContainer width="100%" height="100%">
                          <PieChart>
                            <Pie
                              data={hotsLotsData}
                              cx="50%"
                              cy="50%"
                              innerRadius={60}
                              outerRadius={85}
                              paddingAngle={4}
                              dataKey="value"
                            >
                              {hotsLotsData.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Pie>
                            <Tooltip
                              contentStyle={{ background: "#0f172a", border: "none", borderRadius: "8px", color: "#fff", fontSize: "11px" }}
                              formatter={(value) => `${value} Butir`}
                            />
                            <Legend verticalAlign="bottom" height={36} iconSize={10} iconType="circle" wrapperStyle={{ fontSize: "10.5px" }} />
                          </PieChart>
                        </ResponsiveContainer>
                      </div>

                      <div className="bg-slate-50 p-2.5 rounded-xl border border-slate-100 text-[10.5px] text-slate-500 text-center font-medium leading-relaxed">
                        <b>Analisis Pembagian:</b> HOTS: {examData.analisisHotsLots.totalHots} Soal | LOTS-MOTS: {examData.analisisHotsLots.totalLots} Soal
                      </div>
                    </div>

                    {/* Pedagogy summary text response review */}
                    <div className="bg-blue-50/60 border border-blue-100 rounded-2xl p-5 col-span-1 md:col-span-2 space-y-2">
                      <h4 className="font-extrabold text-blue-900 text-xs uppercase tracking-wider flex items-center gap-1">
                        <Sparkles className="w-4 h-4 text-blue-600 animate-spin" />
                        Tinjauan Rekomendasi Pedagogis Sahabat Guru:
                      </h4>
                      <p className="text-xs text-blue-800 font-semibold leading-relaxed">
                        {examData.analisisHotsLots.ringkasan}
                      </p>
                    </div>

                  </div>
                )}

              </div>
            )}

          </div>
        </div>
      </main>

      {/* PRINT-ONLY PACKET LAYER (Strictly applied on native CTRL+P / Window Print) */}
      {examData && (
        <div className="hidden print:block print-only space-y-12 bg-white text-black p-4">
          
          {/* Page 1: Kisi Kisi Table */}
          <div className="space-y-6">
            <div className="text-center pb-2 border-b-2 border-black">
              <h2 className="text-lg font-bold uppercase">KISI-KISI & BLUEPRINT ASESMEN UTAMA</h2>
              <p className="text-xs">{examData.headerInfo.sekolah} &bull; TA {examData.headerInfo.tahunAjaran} &bull; Guru: {examData.headerInfo.guru}</p>
            </div>

            <table className="w-full text-xs border border-collapse border-black">
              <thead>
                <tr className="bg-gray-100 text-black uppercase font-bold">
                  <th className="p-2 border border-black text-center">No</th>
                  <th className="p-2 border border-black">Materi</th>
                  <th className="p-2 border border-black">Capaian (CP)/KD</th>
                  <th className="p-2 border border-black">Indikator Soal</th>
                  <th className="p-2 border border-black text-center">Lvl</th>
                  <th className="p-2 border border-black text-center">Bentuk</th>
                  <th className="p-2 border border-black text-center">Bobot</th>
                </tr>
              </thead>
              <tbody>
                {examData.kisiKisi.map((k) => (
                  <tr key={k.no}>
                    <td className="p-2 border border-black text-center font-bold">{k.no}</td>
                    <td className="p-2 border border-black"><b>{k.materi}</b></td>
                    <td className="p-2 border border-black text-[10px]">{k.atpOrKd}</td>
                    <td className="p-2 border border-black text-[10px] italic">{k.indikator}</td>
                    <td className="p-2 border border-black text-center font-bold">{k.level}</td>
                    <td className="p-2 border border-black text-center uppercase font-bold">{k.bentuk}</td>
                    <td className="p-2 border border-black text-center font-bold">{k.bobot}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="page-break" style={{ pageBreakBefore: "always" }}></div>

          {/* Page 2: Student Examination Paper */}
          <div className="space-y-6">
            <div className="text-center font-bold pb-2 border-b-4 double border-black">
              <span className="text-sm tracking-wide block">NASKAH SOAL ASESMEN BELAJAR MANDIRI</span>
              <span className="text-lg uppercase block">{examData.headerInfo.sekolah}</span>
              <span className="text-xs block">Mata Pelajaran: {examData.headerInfo.mapel} / Kelas: {examData.headerInfo.kelas} / TA: {examData.headerInfo.tahunAjaran}</span>
            </div>

            <div className="border border-black p-3 text-xs flex justify-between gap-4 font-bold">
              <div>Nama Lengkap : ..............................................................</div>
              <div>Kelas : {examData.headerInfo.kelas}</div>
              <div>No : ...............</div>
            </div>

            <p className="text-[10px] italic font-bold">Petunjuk: Selesaikan butir-butir soal di bawah secara teliti, jujur, dan optimis.</p>

            <div className="space-y-8 mt-6">
              {examData.soalList.map((s) => (
                <div key={s.no} className="space-y-3" style={{ pageBreakInside: "avoid" }}>
                  <div className="flex justify-between font-bold border-b border-gray-300 pb-1 text-xs">
                    <span>BUTIR SOAL NO. {s.no}</span>
                    <span>Level: {s.level} | Bentuk: {s.tipe}</span>
                  </div>
                  <p className="text-xs leading-relaxed font-semibold">{s.pertanyaan}</p>

                  {s.gambar && (
                    <div className="text-center my-2">
                      <img src={s.gambar} alt="Stimulus" className="max-h-52 mx-auto rounded border border-gray-300" />
                    </div>
                  )}

                  {s.tipe === "PG" && s.opsi && (
                    <table className="w-full text-xs border-none">
                      <tbody>
                        {s.opsi.map((o, idx) => (
                          <tr key={idx}>
                            <td className="w-5 font-bold py-1">{String.fromCharCode(65 + idx)}.</td>
                            <td className="py-1">{o}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}

                  {s.tipe === "PGK" && s.opsi && (
                    <table className="w-full text-xs border-none">
                      <tbody>
                        {s.opsi.map((o, idx) => (
                          <tr key={idx}>
                            <td className="w-10 text-center py-1">[  ]</td>
                            <td className="py-1">{o}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}

                  {s.tipe === "ISIAN" && (
                    <div className="pt-1">
                      <div className="border-b border-black h-8 w-1/2"></div>
                    </div>
                  )}

                  {s.tipe === "URAIAN" && (
                    <div className="space-y-4 pt-1">
                      <div className="border-b border-gray-400 h-6"></div>
                      <div className="border-b border-gray-400 h-6"></div>
                      <div className="border-b border-gray-400 h-6"></div>
                      <div className="border-b border-gray-400 h-6"></div>
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>

          <div className="page-break" style={{ pageBreakBefore: "always" }}></div>

          {/* Page 3: Guru Keys */}
          <div className="space-y-6">
            <div className="text-center pb-2 border-b-2 border-black font-bold">
              <h2 className="text-base uppercase">DOKUMEN KUNCI JAWABAN GURU & RUBRIK</h2>
              <p className="text-xs">Dilarang Diperbanyak / Dipegang Siswa Selama Proses Berlangsung</p>
            </div>

            <div className="space-y-6">
              {examData.soalList.map((s) => (
                <div key={s.no} className="space-y-1.5 p-3 bg-gray-50 border border-gray-300 rounded text-xs">
                  <p className="font-bold">Butir {s.no} ({s.level} - {s.tipe})</p>
                  <p className="text-blue-800"><span className="font-bold text-black">Kunci:</span> {s.kunci}</p>
                  <p className="text-gray-600"><span className="font-bold text-black">Analisis Rasional:</span> {s.analisis}</p>
                  {s.rubrikPenilaian && <p className="text-amber-800"><span className="font-bold text-black">Kriteria Isian:</span> {s.rubrikPenilaian}</p>}
                </div>
              ))}
            </div>
          </div>

        </div>
      )}

      {/* Humble Footer info block */}
      <footer className="bg-slate-900 text-slate-400 py-6 border-t border-slate-800 text-center text-xs mt-auto no-print">
        <p>&copy; {new Date().getFullYear()} Sahabat Guru Assessment Architect v2.1. Memajukan evaluasi pengajaran demi budi pekerti luhur bangsa.</p>
      </footer>
    </div>
  );
}
