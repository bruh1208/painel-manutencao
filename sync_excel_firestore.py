import os
import re
import unicodedata
from datetime import datetime, timezone

import firebase_admin
import pandas as pd
from firebase_admin import credentials, firestore

# --- CONFIGURAÇÕES ---
SERVICE_ACCOUNT_PATH = "painelmanutencao-firebase.json"
EXCEL_PATH = "dados_painel.xlsm"  # Ajuste para o nome exato do seu arquivo (.xlsm ou .xlsx)

# Mapeamento: "Nome exato da aba no Excel": "nome_da_colecao_no_firestore"
ABAS_PARA_COLECOES = {
    "Disponibilidade": "Disponibilidade",
    "Preventiva": "Preventivas",
    "Confiabilidade": "Confiabilidade",
}

# Campos usados para compor o ID único de cada documento por aba
CAMPOS_ID_POR_ABA = {
    "disponibilidade": ["data", "setor", "equipamento"],
    "preventiva": ["OS"],
    "confiabilidade": ["med", "setor", "equipamento"],
}


def inicializar_firestore(cred_path: str):
    if not os.path.exists(cred_path):
        raise FileNotFoundError(f"Arquivo de credencial não encontrado: {cred_path}")
    if not firebase_admin._apps:
        cred = credentials.Certificate(cred_path)
        firebase_admin.initialize_app(cred)
    return firestore.client()


def normalizar_chave(texto: str) -> str:
    texto = str(texto).strip()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = texto.lower().replace("%", "pct")
    texto = re.sub(r"[^a-z0-9]+", "_", texto).strip("_")
    return texto


def slug_id(valor) -> str:
    if pd.isna(valor) or str(valor).strip() == "":
        return ""
    if isinstance(valor, (pd.Timestamp, datetime)):
        valor = valor.strftime("%Y-%m-%d")
    texto = str(valor).strip()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = texto.lower()
    texto = re.sub(r"[^a-z0-9_-]+", "-", texto).strip("-")
    return texto


def limpar_valor(valor):
    if pd.isna(valor):
        return None
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.strftime("%Y-%m-%d")
    if hasattr(valor, "item"):
        return valor.item()
    if isinstance(valor, str):
        return valor.strip()
    return valor


def gerar_doc_id(linha_orig: dict, linha_norm: dict, campos_id: list[str], indice_fallback: int) -> str:
    partes = []
    for campo in campos_id:
        # Tenta achar pelo nome exato da coluna ou pelo nome normalizado
        valor = linha_orig.get(campo, linha_norm.get(normalizar_chave(campo)))
        parte = slug_id(valor)
        if parte:
            partes.append(parte)
    if partes:
        return "_".join(partes)
    return f"linha_{indice_fallback}"


def sincronizar_excel(db, excel_path: str):
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Planilha não encontrada: {excel_path}")

    for nome_aba, nome_colecao in ABAS_PARA_COLECOES.items():
        try:
            df = pd.read_excel(excel_path, sheet_name=nome_aba)
        except ValueError:
            print(f"[AVISO] Aba '{nome_aba}' não encontrada em '{excel_path}'. Pulando...")
            continue

        # Remove linhas onde todas as células estão vazias
        df = df.dropna(how="all")
        if df.empty:
            print(f"[INFO] Aba '{nome_aba}' sem dados preenchidos.")
            continue

        colunas_originais = [str(c).strip() for c in df.columns]
        mapa_colunas = {c: normalizar_chave(c) for c in colunas_originais}
        campos_id = CAMPOS_ID_POR_ABA.get(nome_aba, [])

        total_enviados = 0
        for idx, row in df.iterrows():
            linha_orig = {col: limpar_valor(row[col]) for col in colunas_originais}

            # Ignora linha se todos os valores limpos forem None ou string vazia
            if all(v is None or v == "" for v in linha_orig.values()):
                continue

            doc_data = {
                mapa_colunas[col]: linha_orig[col]
                for col in colunas_originais
                if mapa_colunas[col]
            }
            doc_data["atualizado_em"] = datetime.now(timezone.utc).isoformat()

            doc_id = gerar_doc_id(linha_orig, doc_data, campos_id, idx + 2)
            db.collection(nome_colecao).document(doc_id).set(doc_data, merge=True)
            total_enviados += 1

        print(f"[OK] Aba '{nome_aba}' -> coleção '{nome_colecao}': {total_enviados} documento(s) sincronizado(s).")


if __name__ == "__main__":
    firestore_client = inicializar_firestore(SERVICE_ACCOUNT_PATH)
    sincronizar_excel(firestore_client, EXCEL_PATH)
