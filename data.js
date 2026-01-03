// Data awal dari Excel
const initialHilalData = [
  {
    id: 1,
    awalBulan: "RABIUL AWAL",
    tahun: 1442,
    tanggalPengamatan: "2020-10-17",
    jamTerlihat: "17:53:00",
    lokasi: "PONOROGO",
    tinggiHilal: 1.35263,
    elongasi: 8.9273,
    depresi: -7.76113,
    lt: -7.9311,
    bt: 111.5091667,
  },
  {
    id: 2,
    awalBulan: "JUMADIL AWAL",
    tahun: 1442,
    tanggalPengamatan: "2020-12-15",
    jamTerlihat: "17:40:00",
    lokasi: "JAYAPURA",
    tinggiHilal: 7.7373,
    elongasi: 8.3318,
    depresi: 0.0587,
    lt: -2.6051,
    bt: 140.6299,
  },
  {
    id: 3,
    awalBulan: "DZULHIJJAH",
    tahun: 1442,
    tanggalPengamatan: "2021-07-10",
    jamTerlihat: null,
    lokasi: "SAMARINDA",
    tinggiHilal: 3.2188,
    elongasi: 4.7955,
    depresi: -0.2159,
    lt: -0.482558333,
    bt: 117.1563694,
  },
  {
    id: 4,
    awalBulan: "RAMADHAN",
    tahun: 1444,
    tanggalPengamatan: "2023-03-22",
    jamTerlihat: "19:11:00",
    lokasi: "ACEH BESAR",
    tinggiHilal: 3.5449,
    elongasi: 9.7208,
    depresi: 6.2986,
    lt: 5.458303,
    bt: 95.244,
  },
  {
    id: 5,
    awalBulan: "RAMADHAN",
    tahun: 1444,
    tanggalPengamatan: "2023-03-22",
    jamTerlihat: "18:33:00",
    lokasi: "PALU",
    tinggiHilal: 0.5778,
    elongasi: 8.8565,
    depresi: 6.3115,
    lt: -0.5786,
    bt: 119.7907,
  },
  {
    id: 6,
    awalBulan: "SYAWAL",
    tahun: 1445,
    tanggalPengamatan: "2024-04-09",
    jamTerlihat: "17:43:00",
    lokasi: "MANADO",
    tinggiHilal: 6.96591,
    elongasi: 8.15085,
    depresi: 0.4131,
    lt: 1.4798,
    bt: 124.8344,
  },
  {
    id: 7,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "19:00:00",
    lokasi: "TAPANULI TENGAH",
    tinggiHilal: 4.2119,
    elongasi: 12.4248,
    depresi: 7.3641,
    lt: 1.9009,
    bt: 98.549,
  },
  {
    id: 8,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "18:16:00",
    lokasi: "GORONTALO",
    tinggiHilal: 3.9074,
    elongasi: 11.6008,
    depresi: 6.5982,
    lt: 0.4746,
    bt: 123.1011,
  },
  {
    id: 9,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "18:56:00",
    lokasi: "TERNATE",
    tinggiHilal: 4.5766,
    elongasi: 11.4422,
    depresi: 5.7275,
    lt: 0.79615,
    bt: 127.29142,
  },
  {
    id: 10,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "19:13:00",
    lokasi: "ACEH BESAR",
    tinggiHilal: 6.0098,
    elongasi: 12.5135,
    depresi: 5.8943,
    lt: 5.458303,
    bt: 95.244,
  },
  {
    id: 11,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "18:17:00",
    lokasi: "GOWA",
    tinggiHilal: 4.1394,
    elongasi: 11.6656,
    depresi: 5.6798,
    lt: -5.21472222,
    bt: 119.46944444,
  },
  {
    id: 12,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "17:33:00",
    lokasi: "JAYAPURA",
    tinggiHilal: 8.65075,
    elongasi: 10.8483,
    depresi: 0.287,
    lt: -8.5065,
    bt: 140.3757,
  },
  {
    id: 13,
    awalBulan: "DZULHIJJAH",
    tahun: 1445,
    tanggalPengamatan: "2024-06-07",
    jamTerlihat: "18:17:00",
    lokasi: "MAKASSAR",
    tinggiHilal: 1.1292,
    elongasi: 6.8171,
    depresi: -4.2187,
    lt: -5.16915556,
    bt: 119.3903278,
  },
  {
    id: 14,
    awalBulan: "DZULHIJJAH",
    tahun: 1446,
    tanggalPengamatan: "2025-05-27",
    jamTerlihat: "18:47:00",
    lokasi: "ACEH JAYA",
    tinggiHilal: 2.7828,
    elongasi: 6.46736,
    depresi: -0.530305,
    lt: 4.70763611,
    bt: 95.50971389,
  },
];

// Fungsi untuk menghitung status berdasarkan kriteria
function calculateStatus(elongasi, depresi) {
  if (elongasi < 10.8) {
    return {
      status: "negative",
      text: "Tidak Terlihat",
      description: "Elongasi < 10.8°",
      icon: "fa-eye-slash",
      color: "danger",
    };
  } else if (elongasi > 25) {
    return {
      status: "positive",
      text: "Terlihat",
      description: "Elongasi > 25°",
      icon: "fa-eye",
      color: "success",
    };
  } else if (elongasi >= 10.8 && elongasi <= 25) {
    if (depresi >= 11.1) {
      return {
        status: "positive",
        text: "Terlihat",
        description: "10.8° ≤ Elongasi ≤ 25° dan Depresi ≥ 11.1°",
        icon: "fa-eye",
        color: "success",
      };
    } else {
      return {
        status: "calculate",
        text: "Perlu Hitung",
        description: "10.8° ≤ Elongasi ≤ 25° dan Depresi < 11.1°",
        icon: "fa-calculator",
        color: "warning",
      };
    }
  }

  // Default fallback
  return {
    status: "calculate",
    text: "Perlu Hitung",
    description: "Kondisi tidak terdefinisi",
    icon: "fa-question-circle",
    color: "warning",
  };
}

// Fungsi untuk memformat tanggal
function formatDate(dateString) {
  const date = new Date(dateString);
  return date.toLocaleDateString("id-ID", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
  });
}

// Fungsi untuk memformat angka
function formatNumber(num, decimals = 4) {
  return Number(num).toFixed(decimals);
}
