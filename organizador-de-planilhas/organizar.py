#!/usr/bin/env python3
"""Organizador de planilhas de clientes (projeto de demonstração do portfólio).

Lê uma planilha bagunçada (.xlsx ou .csv) e entrega:
  - nomes com maiúsculas corretas
  - telefones no padrão (DD) 9XXXX-XXXX
  - CPF validado e formatado, e-mails em minúsculas e checados
  - datas em DD/MM/AAAA, cidades e UFs padronizadas
  - clientes duplicados unidos (mesmo CPF, e-mail ou telefone)
  - uma aba "Problemas" listando o que precisa de revisão humana

Uso: python organizar.py entrada.xlsx saida.xlsx
"""
import re
import sys
import unicodedata

import pandas as pd

MINUSCULAS = {"da", "de", "do", "das", "dos", "e"}


def sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def achar_coluna(colunas, *chaves):
    for c in colunas:
        n = sem_acento(str(c)).lower()
        if any(k in n for k in chaves):
            return c
    return None


def nome(v):
    if pd.isna(v) or not str(v).strip():
        return None
    partes = re.sub(r"\s+", " ", str(v)).strip().lower().split(" ")
    return " ".join(p if (p in MINUSCULAS and i) else p.capitalize() for i, p in enumerate(partes))


def telefone(v, ddd_padrao="32"):
    if pd.isna(v):
        return None, None
    d = re.sub(r"\D", "", str(v).split(".")[0] if isinstance(v, float) else str(v))
    if d.startswith("55") and len(d) in (12, 13):
        d = d[2:]
    if d.startswith("0"):
        d = d.lstrip("0")
    if len(d) in (8, 9):
        d = ddd_padrao + d
    if len(d) == 10 and d[2] in "6789":
        d = d[:2] + "9" + d[2:]
    if len(d) == 11:
        return f"({d[:2]}) {d[2:7]}-{d[7:]}", None
    if len(d) == 10:
        return f"({d[:2]}) {d[2:6]}-{d[6:]}", None
    return str(v), "telefone inválido"


def cpf(v):
    if pd.isna(v):
        return None, None
    d = re.sub(r"\D", "", str(v).split(".")[0] if isinstance(v, float) else str(v)).zfill(11)
    if len(d) != 11 or d == d[0] * 11:
        return str(v), "CPF inválido"
    for n in (9, 10):
        soma = sum(int(d[i]) * (n + 1 - i) for i in range(n))
        dig = (soma * 10 % 11) % 10
        if dig != int(d[n]):
            return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}", "CPF com dígito errado"
    return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}", None


def email(v):
    if pd.isna(v) or not str(v).strip():
        return None, None
    e = str(v).strip().lower().replace(" ", "").replace(",", ".")
    if re.fullmatch(r"[\w.+-]+@[\w-]+(\.[\w-]+)+", e):
        return e, None
    return e, "e-mail inválido"


def data(v):
    if pd.isna(v) or not str(v).strip():
        return None, None
    if isinstance(v, pd.Timestamp):
        return v.strftime("%d/%m/%Y"), None
    s = str(v).strip()
    t = pd.to_datetime(s, dayfirst=not re.match(r"^\d{4}-", s), errors="coerce")
    if pd.isna(t):
        return str(v), "data inválida"
    return t.strftime("%d/%m/%Y"), None


def uf(v):
    if pd.isna(v):
        return None
    s = sem_acento(str(v)).strip().upper()
    nomes = {"MINAS GERAIS": "MG", "SAO PAULO": "SP", "RIO DE JANEIRO": "RJ", "ESPIRITO SANTO": "ES",
             "BAHIA": "BA", "PARANA": "PR", "SANTA CATARINA": "SC", "RIO GRANDE DO SUL": "RS",
             "GOIAS": "GO", "DISTRITO FEDERAL": "DF"}
    return nomes.get(s, s[:2])


def organizar(entrada, saida):
    df = pd.read_csv(entrada, dtype=str) if entrada.endswith(".csv") else pd.read_excel(entrada)
    cols = df.columns
    mapa = {
        "Nome": achar_coluna(cols, "nome", "cliente"),
        "Telefone": achar_coluna(cols, "tel", "cel", "whats", "fone"),
        "CPF": achar_coluna(cols, "cpf", "documento"),
        "E-mail": achar_coluna(cols, "mail"),
        "Nascimento": achar_coluna(cols, "nasc", "data"),
        "Cidade": achar_coluna(cols, "cidade", "municipio"),
        "UF": achar_coluna(cols, "uf", "estado"),
    }
    limpo, problemas = [], []
    for i, linha in df.iterrows():
        reg, avisos = {}, []
        reg["Nome"] = nome(linha.get(mapa["Nome"])) if mapa["Nome"] else None
        for campo, func in [("Telefone", telefone), ("CPF", cpf), ("E-mail", email), ("Nascimento", data)]:
            val, aviso = func(linha.get(mapa[campo])) if mapa[campo] else (None, None)
            reg[campo] = val
            if aviso:
                avisos.append(aviso)
        reg["Cidade"] = nome(linha.get(mapa["Cidade"])) if mapa["Cidade"] else None
        reg["UF"] = uf(linha.get(mapa["UF"])) if mapa["UF"] else None
        if not reg["Nome"]:
            avisos.append("sem nome")
        reg["_linha"] = i + 2
        limpo.append(reg)
        for a in avisos:
            problemas.append({"Linha original": i + 2, "Cliente": reg["Nome"], "Problema": a})

    out = pd.DataFrame(limpo)
    antes = len(out)
    # Junta duplicados: mesma pessoa por CPF, e-mail ou telefone (mantém o registro mais completo)
    out["_completo"] = out.notna().sum(axis=1)
    out = out.sort_values("_completo", ascending=False)
    vistos, manter = {}, []
    for idx, r in out.iterrows():
        chaves = [(k, r[k]) for k in ("CPF", "E-mail", "Telefone") if pd.notna(r[k])]
        dono = next((vistos[c] for c in chaves if c in vistos), None)
        if dono is None:
            manter.append(idx)
            for c in chaves:
                vistos[c] = idx
        else:
            for k in out.columns:
                if pd.isna(out.at[dono, k]) and pd.notna(r[k]):
                    out.at[dono, k] = r[k]
            problemas.append({"Linha original": r["_linha"], "Cliente": r["Nome"],
                              "Problema": f"duplicado (unido à linha {out.at[dono, '_linha']})"})
    out = out.loc[manter].sort_values("Nome", na_position="last").drop(columns=["_completo", "_linha"])

    resumo = pd.DataFrame({"Item": ["Linhas recebidas", "Clientes únicos", "Duplicados unidos", "Itens para revisar"],
                           "Quantidade": [antes, len(out), antes - len(out), len(problemas)]})
    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        out.to_excel(w, sheet_name="Clientes", index=False)
        pd.DataFrame(problemas).to_excel(w, sheet_name="Problemas", index=False)
        resumo.to_excel(w, sheet_name="Resumo", index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                largura = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(largura, 45)
    print(resumo.to_string(index=False))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    organizar(sys.argv[1], sys.argv[2])
