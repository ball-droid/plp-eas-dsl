interface BatasObat {
    int MAKS_DOSIS = 3;
    void catatDosis();
}
enum StatusPasien { BARU, DALAM_PERAWATAN, selesai }
class RuangKlinik {
    static final int BATAS_PASIEN = 20, batasHarian = 5;
    int nomorRuang, NomorAntrean;
    class Catatan {
        int jumlahKunjungan, JumlahObat;
        void simpanCatatan() {}
    }
    void periksaPasien(java.util.List<String> antrean) {
        for (int i = 0; i < 3; i++) { }
        for (String namaPasien : antrean) { }
        try (java.io.StringReader pembaca = new java.io.StringReader("x")) {
            int total_obat = 0;
        } catch (RuntimeException e) { }
        java.util.function.Function<String, Integer> panjang_nama = teks -> teks.length();
        java.util.function.BiFunction<Integer, Integer, Integer> jumlah_dua = (a, b) -> a + b;
        java.util.function.Function<String, Integer> ubah = (String data) -> data.length();
        class RekamLokal { int kodeRekam; }
    }
}
