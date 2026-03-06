import pandas as pd
import re
import os

# =============================================================================
# CONFIGURAÇÕES MANUAIS (Edite os valores abaixo conforme sua necessidade)
# =============================================================================
CONFIG = {
    'AnoExercicio': '2026',
    'Entidade': '1',
    'Municipio': '6181',
    'DataCriacaoXML': '2026-03-06',
    'TipoProcessoSelecao': '1',
    'numeroProcessoSelecao': '01',
    'anoProcessoSelecao': '2025',
    'CodigoEntidadePrevista': '1',
    'CodigoMunicipioEntidadePrevista': '6181',
    'codigoFuncao': '137',
    'dataPublicacaoListaClassificacao': '2026-02-25',
    'dataAtoHomologacaoConcurso': '2026-02-25',
    'dataValidadeInicial': '2026-02-25',
    'dataPublicacaoHomologacao': '2026-02-25',
    'cpfResponsavelHomologacao': '30616412894',
    'codigoCargoResponsavelHomologacao': '500'
}

FILE_CSV = 'candidatos.xlsx - candidatos.csv'
FILE_XML_TEMPLATE = 'se_ListaClassificação-2026.xml'
FILE_OUTPUT = 'ListaClassificacao_PREENCHIDA.xml'

def gerar_xml_audesp():
    if not os.path.exists(FILE_XML_TEMPLATE):
        print(f"Erro: Arquivo template '{FILE_XML_TEMPLATE}' não encontrado.")
        return

    # 1. Carregar dados dos candidatos
    print("Lendo planilha de candidatos...")
    try:
        # O encoding 'utf-8-sig' remove automaticamente o 'ï»¿' do início do arquivo
        df = pd.read_csv(FILE_CSV, encoding='utf-8-sig', sep=None, engine='python')
    except Exception as e:
        # Caso o arquivo ainda esteja em formato antigo (ANSI), tenta latin-1
        df = pd.read_csv(FILE_CSV, encoding='latin-1', sep=None, engine='python')

    # Limpa espaços e caracteres especiais dos nomes das colunas
    df.columns = df.columns.str.strip().str.replace('ï»¿', '')

    # Verifica se a coluna existe
    if 'cpfClassificado' not in df.columns:
        print(f"Erro: A coluna 'cpfClassificado' não foi encontrada.")
        print(f"Colunas detectadas: {df.columns.tolist()}")
        return
    
    # 2. Carregar o XML original para preservar a estrutura exata
    with open(FILE_XML_TEMPLATE, 'r', encoding='ISO-8859-1') as f:
        xml_content = f.read()

    # 3. Gerar blocos de candidatos (lcl:Classificado)
    print(f"Processando {len(df)} candidatos...")
    lista_classificados = []
    
    for _, row in df.iterrows():
        # Formatação do CPF (garante 11 dígitos com zeros à esquerda)
        cpf = str(int(row['cpfClassificado'])).zfill(11)
        nome = str(row['nomeClassificado']).strip()
        ordem = str(int(row['ordemClassificacao']))
        
        # Montagem do bloco mantendo a indentação original (tabs \t)
        bloco = f"""\t\t\t<lcl:Classificado>
\t\t\t\t<lcl:cpfClassificado Tipo="02">
\t\t\t\t\t<gen:Numero>{cpf}</gen:Numero>
\t\t\t\t</lcl:cpfClassificado>
\t\t\t\t<lcl:nomeClassificado>{nome}</lcl:nomeClassificado>
\t\t\t\t<lcl:ordemClassificacao>{ordem}</lcl:ordemClassificacao>"""
        
        # Adiciona código de grupo especial se existir na planilha
        if not pd.isna(row['codigoTipoGrupoEspecial']):
            grupo = str(int(row['codigoTipoGrupoEspecial']))
            bloco += f"\n\t\t\t\t<lcl:codigoTipoGrupoEspecial>{grupo}</lcl:codigoTipoGrupoEspecial>"
            
        bloco += "\n\t\t\t</lcl:Classificado>"
        lista_classificados.append(bloco)

    xml_classificados = "\n".join(lista_classificados)

    # 4. Substituição dos campos editáveis no XML usando Regex (para não perder formatação)
    print("Atualizando campos do XML...")
    
    # Descritor e Identificação
    xml_content = re.sub(r'<gen:AnoExercicio>.*?</gen:AnoExercicio>', f'<gen:AnoExercicio>{CONFIG["AnoExercicio"]}</gen:AnoExercicio>', xml_content)
    xml_content = re.sub(r'<gen:Entidade>.*?</gen:Entidade>', f'<gen:Entidade>{CONFIG["Entidade"]}</gen:Entidade>', xml_content)
    xml_content = re.sub(r'<gen:Municipio>.*?</gen:Municipio>', f'<gen:Municipio>{CONFIG["Municipio"]}</gen:Municipio>', xml_content)
    xml_content = re.sub(r'<gen:DataCriacaoXML>.*?</gen:DataCriacaoXML>', f'<gen:DataCriacaoXML>{CONFIG["DataCriacaoXML"]}</gen:DataCriacaoXML>', xml_content)
    xml_content = re.sub(r'<lcl:TipoProcessoSelecao>.*?</lcl:TipoProcessoSelecao>', f'<lcl:TipoProcessoSelecao>{CONFIG["TipoProcessoSelecao"]}</lcl:TipoProcessoSelecao>', xml_content)
    xml_content = re.sub(r'<ap:numeroProcessoSelecao>.*?</ap:numeroProcessoSelecao>', f'<ap:numeroProcessoSelecao>{CONFIG["numeroProcessoSelecao"]}</ap:numeroProcessoSelecao>', xml_content)
    xml_content = re.sub(r'<ap:anoProcessoSelecao>.*?</ap:anoProcessoSelecao>', f'<ap:anoProcessoSelecao>{CONFIG["anoProcessoSelecao"]}</ap:anoProcessoSelecao>', xml_content)

    # Dados de Classificação e Datas
    xml_content = re.sub(r'<ap:CodigoEntidadePrevista>.*?</ap:CodigoEntidadePrevista>', f'<ap:CodigoEntidadePrevista>{CONFIG["CodigoEntidadePrevista"]}</ap:CodigoEntidadePrevista>', xml_content)
    xml_content = re.sub(r'<ap:CodigoMunicipioEntidadePrevista>.*?</ap:CodigoMunicipioEntidadePrevista>', f'<ap:CodigoMunicipioEntidadePrevista>{CONFIG["CodigoMunicipioEntidadePrevista"]}</ap:CodigoMunicipioEntidadePrevista>', xml_content)
    xml_content = re.sub(r'<ap:codigoFuncao>.*?</ap:codigoFuncao>', f'<ap:codigoFuncao>{CONFIG["codigoFuncao"]}</ap:codigoFuncao>', xml_content)
    xml_content = re.sub(r'<lcl:dataPublicacaoListaClassificacao>.*?</lcl:dataPublicacaoListaClassificacao>', f'<lcl:dataPublicacaoListaClassificacao>{CONFIG["dataPublicacaoListaClassificacao"]}</lcl:dataPublicacaoListaClassificacao>', xml_content)
    xml_content = re.sub(r'<lcl:dataAtoHomologacaoConcurso>.*?</lcl:dataAtoHomologacaoConcurso>', f'<lcl:dataAtoHomologacaoConcurso>{CONFIG["dataAtoHomologacaoConcurso"]}</lcl:dataAtoHomologacaoConcurso>', xml_content)
    xml_content = re.sub(r'<lcl:dataValidadeInicial>.*?</lcl:dataValidadeInicial>', f'<lcl:dataValidadeInicial>{CONFIG["dataValidadeInicial"]}</lcl:dataValidadeInicial>', xml_content)
    xml_content = re.sub(r'<lcl:dataPublicacaoHomologacao>.*?</lcl:dataPublicacaoHomologacao>', f'<lcl:dataPublicacaoHomologacao>{CONFIG["dataPublicacaoHomologacao"]}</lcl:dataPublicacaoHomologacao>', xml_content)
    
    # Responsável pela Homologação
    xml_content = re.sub(
        r'<lcl:cpfResponsavelHomologacao Tipo="02">.*?</lcl:cpfResponsavelHomologacao>', 
        f'<lcl:cpfResponsavelHomologacao Tipo="02">\n\t\t\t\t<gen:Numero>{CONFIG["cpfResponsavelHomologacao"]}</gen:Numero>\n\t\t\t</lcl:cpfResponsavelHomologacao>', 
        xml_content, flags=re.DOTALL
    )
    xml_content = re.sub(r'<lcl:codigoCargoResponsavelHomologacao>.*?</lcl:codigoCargoResponsavelHomologacao>', f'<lcl:codigoCargoResponsavelHomologacao>{CONFIG["codigoCargoResponsavelHomologacao"]}</lcl:codigoCargoResponsavelHomologacao>', xml_content)

    # 5. Substituir toda a lista de candidatos
    xml_content = re.sub(
        r'<lcl:Classificados>.*?</lcl:Classificados>', 
        f'<lcl:Classificados>\n{xml_classificados}\n\t\t</lcl:Classificados>', 
        xml_content, flags=re.DOTALL
    )

    # 6. Salvar mantendo o encoding ISO-8859-1
    with open(FILE_OUTPUT, 'w', encoding='ISO-8859-1') as f:
        f.write(xml_content)

    print(f"\nSucesso! Arquivo '{FILE_OUTPUT}' gerado com {len(df)} candidatos.")

if __name__ == "__main__":
    gerar_xml_audesp()