"""Memuat fungsi tertentu dari App.py TANPA menjalankan halaman Streamlit.

App.py adalah skrip Streamlit: meng-import-nya langsung akan menggambar halaman dan membuka Google Sheets.
Di sini hanya definisi yang diminta, beserta definisi tingkat atas yang dirujuknya, yang dijalankan.
Fungsi yang diuji tetap kode asli App.py, bukan salinan.
"""
import ast
import datetime as _datetime
import symtable
import types
from pathlib import Path

APP = Path(__file__).resolve().parent.parent / "App.py"


class StreamlitTiruan(types.ModuleType):
    def __init__(self):
        super().__init__("streamlit")
        self.session_state = {}
        self.secrets = {}

    @staticmethod
    def _cache(fn=None, **_kw):
        """Pengganti st.cache_resource / st.cache_data: simpan hasil per argumen, punya .clear()."""
        def bungkus(f):
            simpanan = {}

            def dalam(*args):
                if args not in simpanan:
                    simpanan[args] = f(*args)
                return simpanan[args]
            dalam.clear = simpanan.clear
            return dalam
        return bungkus(fn) if fn else bungkus

    cache_resource = cache_data = _cache


def _nama_didefinisikan(stmt):
    if isinstance(stmt, (ast.FunctionDef, ast.ClassDef)):
        return {stmt.name}
    if isinstance(stmt, (ast.Import, ast.ImportFrom)):
        return {a.asname or a.name.split(".")[0] for a in stmt.names}
    if isinstance(stmt, ast.Assign):
        return {n.id for t in stmt.targets for n in ast.walk(t) if isinstance(n, ast.Name)}
    return set()


def _nama_global_dirujuk(kode):
    hasil = set()

    def telusuri(tabel, puncak):
        for s in tabel.get_symbols():
            if s.is_referenced() and (puncak or s.is_global()):
                hasil.add(s.get_name())
        for anak in tabel.get_children():
            telusuri(anak, False)
    telusuri(symtable.symtable(kode, "App.py", "exec"), True)
    return hasil


def jam_tiruan(sekarang):
    """Modul datetime tiruan yang now()/today()-nya selalu `sekarang`."""
    class DateTime(_datetime.datetime):
        @classmethod
        def now(cls, tz=None):
            return cls(*sekarang.timetuple()[:6])

    mod = types.ModuleType("datetime")
    mod.__dict__.update({k: v for k, v in vars(_datetime).items() if not k.startswith("__")})
    mod.datetime = DateTime
    return mod


class PemuatApp:
    def __init__(self, akar):
        sumber = APP.read_text(encoding="utf-8")
        pohon = ast.parse(sumber)
        peta = {}
        for i, stmt in enumerate(pohon.body):
            for nama in _nama_didefinisikan(stmt):
                peta.setdefault(nama, []).append(i)
        hilang = [n for n in akar if n not in peta]
        if hilang:
            raise LookupError(f"Tidak ada lagi di App.py: {', '.join(hilang)}. Sesuaikan daftar di tests/conftest.py.")
        antre, dipakai = list(akar), set()
        while antre:
            for i in peta.get(antre.pop(), []):
                if i not in dipakai:
                    dipakai.add(i)
                    antre += _nama_global_dirujuk(ast.unparse(pohon.body[i]))
        self._kode = compile(ast.Module([pohon.body[i] for i in sorted(dipakai)
                                         if "st" not in _nama_didefinisikan(pohon.body[i])], []), str(APP), "exec")

    def buat(self, sekarang):
        """Ruang nama baru (status bersih) dengan jam dibekukan pada `sekarang`."""
        ns = types.ModuleType("app_uji")
        ns.st = StreamlitTiruan()
        exec(self._kode, ns.__dict__)
        ns.datetime = jam_tiruan(sekarang)
        return ns
