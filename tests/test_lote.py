"""Testes do processamento em lote (sem Windows: módulos de GUI simulados)."""
import argparse
import ctypes
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

# --- simula o ambiente Windows/GUI para poder importar main.py em qualquer SO
if not hasattr(ctypes, "windll"):
    ctypes.windll = mock.MagicMock()
if not hasattr(ctypes, "WINFUNCTYPE"):
    ctypes.WINFUNCTYPE = ctypes.CFUNCTYPE
for nome in ("pyautogui", "pyperclip", "pywinauto", "pywinauto.timings"):
    sys.modules.setdefault(nome, mock.MagicMock())

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import main as m  # noqa: E402


def vinc(*itens):
    return [(mat, i, f) for mat, i, f in itens]


class FakeListBox:
    def __init__(self, itens):
        self._itens = itens

    def texts(self):
        return ["", *self._itens]


class FakeJanela:
    def __init__(self, itens):
        self.itens = itens

    def descendants(self, class_name=None):
        return [FakeListBox(self.itens)] if class_name == "TListBox" else []


class Agrupamento(unittest.TestCase):
    def test_consolidacao(self):
        r = m.consolidar_vinculos(vinc(
            ("1234", 2017, 2020), ("1234", 2019, 2022), ("5678", 2021, 2023)))
        self.assertEqual(r, {"1234": list(range(2017, 2023)),
                             "5678": [2021, 2022, 2023]})

    def test_exemplo1_um_grupo(self):
        c = m.consolidar_vinculos(vinc(
            ("1234", 2017, 2020), ("5678", 2017, 2020), ("9012", 2017, 2020)))
        g = m.agrupar_por_matriculas(c)
        self.assertEqual(g, [(["1234", "5678", "9012"], [2017, 2018, 2019, 2020])])

    def test_exemplo2_dois_grupos(self):
        c = m.consolidar_vinculos(vinc(
            ("1234", 2017, 2020), ("5678", 2017, 2020),
            ("9012", 2021, 2023), ("3456", 2021, 2023)))
        g = m.agrupar_por_matriculas(c)
        self.assertEqual(g, [(["1234", "5678"], [2017, 2018, 2019, 2020]),
                             (["9012", "3456"], [2021, 2022, 2023])])
        self.assertFalse(m.anos_se_sobrepoem(g))

    def test_exemplo3_sobreposicao(self):
        c = m.consolidar_vinculos(vinc(
            ("1234", 2017, 2020), ("5678", 2018, 2021), ("9012", 2017, 2020)))
        g = m.agrupar_por_matriculas(c)
        self.assertEqual(g, [(["1234", "9012"], [2017, 2018, 2019, 2020]),
                             (["5678"], [2018, 2019, 2020, 2021])])
        self.assertTrue(m.anos_se_sobrepoem(g))

    def test_formatar_anos(self):
        self.assertEqual(m.formatar_anos([2017, 2018, 2019, 2022]), "2017-2019, 2022")


class Destinos(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        p = mock.patch.object(m, "DIRETORIO_SERVIDORES", self.tmp / "Servidores")
        p.start()
        self.addCleanup(p.stop)

    def args(self, pasta=None):
        return argparse.Namespace(pasta=pasta)

    def test_pasta_obrigatoria_multiplas_matriculas(self):
        anos = {"1": [2020], "2": [2020]}
        with self.assertRaises(m.ErroEntrada):
            m.validar_destinos(self.args(), m.MODO_JSON, anos, None)

    def test_duplicadas_da_mesma_matricula_nao_exigem_pasta(self):
        anos = m.consolidar_vinculos(vinc(("1", 2020, 2021), ("1", 2021, 2022)))
        self.assertIsNone(m.validar_destinos(self.args(), m.MODO_JSON, anos, None))

    def test_pasta_explicita_criada(self):
        alvo = self.tmp / "novo" / "Fichas"
        anos = {"1": [2020], "2": [2020]}
        r = m.validar_destinos(self.args(alvo), m.MODO_JSON, anos, None)
        self.assertEqual(r, alvo.resolve())
        self.assertTrue(alvo.is_dir())

    def test_pasta_e_arquivo_falha(self):
        arq = self.tmp / "x.txt"
        arq.write_text("a")
        with self.assertRaises(m.ErroEntrada):
            m.validar_destinos(self.args(arq), m.MODO_ANOS, {"1": [2020]}, None)

    def test_planilha_usa_pasta_da_planilha(self):
        plan = self.tmp / "Proc" / "v.xlsx"
        plan.parent.mkdir()
        r = m.definir_pasta_grupo(m.MODO_PLANILHA, ["1", "2"], plan, None, 2)
        self.assertEqual(r, plan.parent.resolve())

    def test_pasta_tem_prioridade(self):
        plan = self.tmp / "v.xlsx"
        r = m.definir_pasta_grupo(m.MODO_PLANILHA, ["1"], plan, self.tmp / "X", 1)
        self.assertEqual(r, (self.tmp / "X").resolve())

    def test_subpasta_por_grupo(self):
        r = m.definir_pasta_grupo(m.MODO_JSON, ["1"], None, self.tmp, 2,
                                  numero_grupo=2, usar_subpastas=True)
        self.assertEqual(r, (self.tmp / "Grupo 2").resolve())

    def test_servidor_unico(self):
        alvo = self.tmp / "Servidores" / "MARIA"
        with mock.patch.object(m, "_pasta_do_servidor_selecionado", return_value=alvo):
            r = m.definir_pasta_grupo(m.MODO_ANOS, ["1"], None, None, 1)
        self.assertEqual(r, alvo.resolve())

    def test_nome_pasta_servidor_sanitizado(self):
        self.assertEqual(m.obter_pasta_servidor('A:B/C*?"D. ').name, "A_B_C___D")


class Selecao(unittest.TestCase):
    def test_confirma_ok(self):
        m.confirmar_selecao(FakeJanela(["01234 - ANA", "5678 - BIA"]), ["1234", "5678"])

    def test_faltante(self):
        with self.assertRaisesRegex(RuntimeError, "5678"):
            m.confirmar_selecao(FakeJanela(["1234 - ANA"]), ["1234", "5678"])

    def test_extra(self):
        with self.assertRaisesRegex(RuntimeError, "fora do grupo"):
            m.confirmar_selecao(FakeJanela(["1 - A", "2 - B"]), ["1"])

    def test_selecao_vazia(self):
        m.verificar_selecao_vazia(FakeJanela([]))
        with self.assertRaises(RuntimeError):
            m.verificar_selecao_vazia(FakeJanela(["1 - A"]))


class Execucao(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.aberturas = 0
        self.selecoes = []
        self.falha_selecao = set()

    def rodar(self, grupos, pasta, retorno=None, falha_abrir=False):
        reg = m.RegistroRetorno()

        def ligar():
            self.aberturas += 1
            if falha_abrir:
                raise RuntimeError("sem sistema")
            return FakeJanela([])

        def confirmar(_j, mats):
            self.selecoes.append(list(mats))
            if set(mats) & self.falha_selecao:
                raise RuntimeError("Matrícula(s) não localizada(s)")

        def fake_anos(pasta_saida, anos, cod, registro=None, contexto=""):
            feitos = []
            for ano in anos:
                pdf = pasta_saida / f"FALTAS {cod} {ano}.pdf"
                pdf.write_bytes(b"%PDF")
                if registro.registrar_pdf(pdf):
                    feitos.append(ano)
            return feitos

        with mock.patch.object(m, "ligar_janela_ficha", ligar), \
             mock.patch.object(m, "verificar_selecao_vazia"), \
             mock.patch.object(m, "selecionar_funcionarios"), \
             mock.patch.object(m, "confirmar_selecao", confirmar), \
             mock.patch.object(m, "processar_anos", fake_anos):
            m.executar_grupos(grupos, m.MODO_JSON, None, pasta,
                              sum(len(g[0]) for g in grupos), reg, retorno)
        return reg

    def test_uma_abertura_para_todo_o_lote(self):
        reg = self.rodar([(["1", "2", "3"], [2017, 2018])], self.tmp)
        self.assertEqual(self.aberturas, 1)
        self.assertEqual(self.selecoes, [["1", "2", "3"]])
        d = reg.para_dict(True)
        self.assertEqual(d["status"], "sucesso")
        self.assertEqual(d["total_fichas_salvas"], 4)   # 2 anos x 2 lançamentos
        self.assertEqual(reg.combinacoes_concluidas, 6)  # 3 matrículas x 2 anos

    def test_uma_abertura_por_grupo_e_subpastas(self):
        grupos = [(["1"], [2018, 2019]), (["2"], [2019, 2020])]
        reg = self.rodar(grupos, self.tmp)
        self.assertEqual(self.aberturas, 2)
        d = reg.para_dict(True)
        self.assertEqual(d["total_fichas_salvas"], 8)
        self.assertEqual(sorted(Path(p).name for p in d["pastas_processadas"]),
                         ["Grupo 1", "Grupo 2"])

    def test_falha_parcial_continua_proximo_grupo(self):
        self.falha_selecao = {"1"}
        reg = self.rodar([(["1"], [2017]), (["2"], [2018])], self.tmp)
        d = reg.para_dict(True)
        self.assertEqual(d["status"], "parcial")
        self.assertFalse(d["sucesso"])
        self.assertEqual(d["total_fichas_salvas"], 2)
        self.assertEqual(len(d["falhas"]), 1)
        self.assertIn("Grupo 1/2", d["falhas"][0]["motivo"])
        self.assertEqual(reg.grupos_processados, 1)

    def test_falha_ao_abrir_aborta_restantes(self):
        reg = self.rodar([(["1"], [2017]), (["2"], [2018])], self.tmp,
                         falha_abrir=True)
        self.assertEqual(self.aberturas, 1)
        d = reg.para_dict(True)
        self.assertEqual(d["status"], "falha")
        self.assertEqual(len(d["falhas"]), 2)

    def test_retorno_json_compativel(self):
        ret = self.tmp / "ret.json"
        reg = self.rodar([(["1"], [2017])], self.tmp, retorno=ret)
        m.gravar_retorno(ret, reg, True)
        dados = json.loads(ret.read_text(encoding="utf-8"))
        self.assertEqual(set(dados), {
            "status", "sucesso", "pastas_processadas", "total_pastas",
            "total_fichas_salvas", "falhas", "erro"})
        self.assertFalse(list(self.tmp.glob("*.tmp")))


class Contabilizacao(unittest.TestCase):
    def test_pdf_antigo_nao_conta(self):
        tmp = Path(tempfile.mkdtemp()) / "a.pdf"
        tmp.write_bytes(b"x")
        antes = m._assinatura_arquivo(tmp)
        self.assertFalse(m._pdf_novo(tmp, antes))      # não regravado
        tmp.write_bytes(b"xyz")
        self.assertTrue(m._pdf_novo(tmp, antes))       # regravado
        self.assertTrue(m._pdf_novo(tmp, None))        # novo
        tmp.write_bytes(b"")
        self.assertFalse(m._pdf_novo(tmp, None))       # vazio

    def test_registro_ignora_vazio_e_inexistente(self):
        d = Path(tempfile.mkdtemp())
        (d / "v.pdf").write_bytes(b"")
        r = m.RegistroRetorno()
        self.assertFalse(r.registrar_pdf(d / "v.pdf"))
        self.assertFalse(r.registrar_pdf(d / "nao.pdf"))
        self.assertEqual(r.para_dict(True)["status"], "falha")


if __name__ == "__main__":
    unittest.main(verbosity=2)
