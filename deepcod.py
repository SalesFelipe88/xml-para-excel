import xmltodict
import os
import pandas as pd

def extrair_infos_nota(nome_arquivo, valores):
    try:
        caminho_arquivo = os.path.join("nfs", nome_arquivo)

        with open(caminho_arquivo, "rb") as arquivo_xml:
            dic_arquivo = xmltodict.parse(arquivo_xml)

            if "NFe" in dic_arquivo:
                infos_nf = dic_arquivo["NFe"]['infNFe']
            else:
                infos_nf = dic_arquivo.get('nfeProc', {}).get("NFe", {}).get('infNFe', {})

            if not infos_nf:
                print(f"Arquivo {nome_arquivo}: estrutura XML inválida ou 'infNFe' não encontrada.")
                return

            numero_nota = infos_nf.get("@Id", "Não informado")
            empresa_emissora = infos_nf.get('emit', {}).get('xNome', 'Não informado')
            nome_cliente = infos_nf.get('dest', {}).get('xNome', 'Não informado')

            endereco_dest = infos_nf.get('dest', {}).get('enderDest', {})
            endereco_formatado = (
                f"{endereco_dest.get('xLgr', '')}, {endereco_dest.get('nro', '')} - "
                f"{endereco_dest.get('xBairro', '')}, {endereco_dest.get('xMun', '')}/"
                f"{endereco_dest.get('UF', '')}"
            ).strip(', -/')  # Remove caracteres extras se campos estiverem vazios

            peso = "Não informado"
            if "transp" in infos_nf and "vol" in infos_nf["transp"]:
                peso = infos_nf["transp"]["vol"].get("pesoB", "Não informado")

            valores.append([numero_nota, empresa_emissora, nome_cliente, endereco_formatado, peso])

    except Exception as e:
        print(f"Erro ao processar o arquivo {nome_arquivo}: {e}")

if __name__ == "__main__":
    if not os.path.exists("nfs"):
        print("Pasta 'nfs' não encontrada! Crie a pasta e adicione os arquivos XML.")
        exit()

    lista_arquivos = [f for f in os.listdir("nfs") if f.lower().endswith(".xml")]

    if not lista_arquivos:
        print("Nenhum arquivo XML encontrado na pasta 'nfs'.")
        exit()

    colunas = ["Número da Nota", "Empresa Emissora", "Cliente", "Endereço", "Peso (kg)"]
    dados = []

    for i, arquivo in enumerate(lista_arquivos, 1):
        extrair_infos_nota(arquivo, dados)
        if i % 10 == 0:
            print(f"{i} arquivos processados...")

    # Cria DataFrame
    df = pd.DataFrame(dados, columns=colunas)

    # Tenta ordenar pelo número extraído do ID
    try:
        df["Número"] = df["Número da Nota"].str.extract(r'(\d+)').astype(int)
        df = df.sort_values("Número").drop("Número", axis=1)
    except Exception:
        pass  # Se falhar, deixa a ordem original

    try:
        df.to_excel("NotasFiscais.xlsx", index=False)
        print(f"Arquivo 'NotasFiscais.xlsx' gerado com sucesso com {len(df)} registros!")
    except Exception as e:
        print(f"Erro ao exportar para Excel: {e}")
