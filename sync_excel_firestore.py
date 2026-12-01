import os
import re
from datetime import datetime, timezone
import pandas as pd
import firebase_admin
from firebase_admin import credentials, firestore

# --- CONFIGURAÇÕES ---
SERVICE_ACCOUNT_PATH = "painelmanutencao-firebase.json"  # Troque pelo nome exato do seu arquivo .json
EXCEL_PATH = "dados_teste.xlsx"               # Troque pelo nome/caminho da sua planilha .xlsx

# Mapeamento: "Nome da aba no Excel": "nome_da_colecao_no_firestore"
ABAS_PARA_COLECOES = {
    "Disponibilidade": "disponibilidade",
    "Preventivas": "preventivas",
    "Confiabilidade": "confiabilidade",
}


def inicializar_firestore(cred_path: str):
    if not os.path.exists(cred_path):
        raise FileNotFoundError(f"Arquivo de credencial não encontrado: {cred_path}")
    if not firebase_admin._apps:
        cred = credentials.Certificate(cred_path)
        firebase_admin.initialize_app(cred)
    return firestore.client()


def limpar_nome_coluna(col: str) -> str:
    col = str(col).strip().lower()
    col = re.sub(r"[^a-z0-9]+", "_", col)
    return col.strip("_") or "campo"


def normalizar_valor(valor):
    if pd.isna(valor):
        return None
    if isinstance(valor, pd.Timestamp):
        return valor.isoformat()
    if hasattr(valor, "item"):  # Tipos numéricos do numpy/pandas (int64, float64)
        return valor.item()
    return valor


def sincronizar_planilha(db, excel_path: str, mapeamento_abas: dict):
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Planilha não encontrada: {excel_path}")

    xl = pd.ExcelFile(excel_path, engine="openpyxl")
    abas_disponiveis = xl.sheet_names

    for nome_aba, nome_colecao in mapeamento_abas.items():
        if nome_aba not in abas_disponiveis:
            print(f"[AVISO] Aba '{nome_aba}' não encontrada na planilha. Abas existentes: {abas_disponiveis}")
            continue

        df = pd.read_excel(xl, sheet_name=nome_aba)
        df = df.dropna(how="all")  # Remove linhas totalmente vazias

        if df.empty:
            print(f"[INFO] Aba '{nome_aba}' sem linhas preenchidas.")
            continue

        df.columns = [limpar_nome_coluna(c) for c in df.columns]

        batch = db.batch()
        contador = 0

        for idx, row in df.iterrows():
            registro = {limpar_nome_coluna(k): normalizar_valor(v) for k, v in row.items()}
            registro["atualizado_em"] = datetime.now(timezone.utc).isoformat()
            registro["origem_aba"] = nome_aba

            # ID previsível por linha para atualizar em vez de duplicar tudo a cada execução
            doc_id = f"linha_{idx + 1:04d}"
            doc_ref = db.collection(nome_colecao).document(doc_id)
            batch.set(doc_ref, registro, merge=True)
            contador += 1

            # Limite seguro por batch no Firestore
            if contador % 400 == 0:
                batch.commit()
                batch = db.batch()

        if contador % 400 != 0:
            batch.commit()

        print(f"[OK] Aba '{nome_aba}' -> coleção '{nome_colecao}': {contador} registro(s) sincronizado(s).")


if __name__ == "__main__":
    print("Iniciando sincronização com o Firestore...")
    db_client = inicializar_firestore(SERVICE_ACCOUNT_PATH)
    sincronizar_planilha(db_client, EXCEL_PATH, ABAS_PARA_COLECOES)
    print("Processo concluído.")