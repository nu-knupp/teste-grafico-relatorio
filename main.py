import csv
import xlsxwriter
import sys
import numpy as np
import pandas as pd
import glob
from tqdm import tqdm, tnrange
import matplotlib.pyplot as plt
from datetime import timedelta
import seaborn as sns
import logging
from tabulate import tabulate
from datetime import datetime
import matplotlib.patheffects as pe
sns.set_style("darkgrid")

def generate_chart_4(df_observations, teamNames, df_defect_managment, df_preliminary_defect):
    # 4. Gráfico - Observações fechadas (OK/NOK) por funcionario da coordenação
    print('')
    print(f'Gerando gráfico - Observações fechadas (OK/NOK) por funcionario da coordenação')
    
    observations_quality = pd.read_csv('observations-quality.csv', sep=';', encoding='latin-1')
    wabtec_responsibility = pd.read_csv('wabtec-responsibility.csv', sep=';', encoding='latin-1')

    def is_wabtec(row):
        # verifica se observação é de responsabilidade wabtec
        if (row['Assignee'] in wabtec_responsibility.columns):
            for v in wabtec_responsibility[row['Assignee']].dropna():
                if (str(v).lower() == row['Responsible Segment'].lower()):
                    return True
            return False
        return False

    def update_status_wabtec_responsibility(row):
        if (row['IsWabtec']):
        # verifica related issue com as tabelas de defeito e pré-defeito
            related_issues = row['Related issues'].lower()
            related_issues = related_issues.split(",")
            related_issues_list = []
            for issue in related_issues:
                issue = issue.strip()
                if(issue.startswith("related to")):
                    issue = issue.strip('related to #')
                    related_issues_list.append(issue)
            
            if (len(related_issues_list) == 0):
                # NOK - sem defeito ou pré-defeito associado
                return False
            else:
                # verificar tabelas defeito e pré-defeito
                for related_issue in related_issues_list:
                    if not(df_defect_managment[df_defect_managment['#']==int(related_issue)].shape[0] > 0 or df_preliminary_defect[df_preliminary_defect['#']==int(related_issue)].shape[0] > 0):
                        #print(f'{row["#"]} - Wabtec - {related_issues_list}, related issues não encontrados nas tabelas de defeito ou pré-defeito')
                        return False
                return row['IsOK']
        else:
            return row['IsOK']

    def check_status(row):  
        if (pd.notna(row['Conciliação Técnica'])):
            # observação NOK devido a conciliação técnica
            print('NOK por Conciliação Técnica')
            return False
        else:
            # avalia qualidade da observação pelo assignee corresponde ao responsible segment
            if (row['Assignee'] in observations_quality.columns):
                for v in observations_quality[row['Assignee']].dropna():
                    if (str(v).lower() == row['Responsible Segment'].lower()):
                        return True
                return False
            else:
                return False

    #Verifica qualidade das observações com base na tabela observations-quality
    df_observations['IsOK'] = df_observations.apply(check_status, axis=1)
    # Verifica quais observações são de responsabilidade da Wabtec com base na tabela wabtec-responsibility
    df_observations['IsWabtec'] = df_observations.apply(is_wabtec, axis=1)
    df_observations['IsOK'] = df_observations.apply(update_status_wabtec_responsibility, axis=1)
    #df_observations[df_observations['IsOK']==False][['#', 'Analista Final']]
    #df_observations[df_observations['IsOK']==False].groupby(['Analista Final'])['#'].count()

    #Preparação do DataFrame para construção do gráfico de observações fechadas e aproveitamento
    #novo dataframe com a contagem de observações fechadas OK(True) e NOK(False) para cada analista
    df_observations_closed_isok_grouped = df_observations.groupby(['Analista Final', 'IsOK'])['IsOK'].count().unstack()
    #muda a ordem das colunas
    df_observations_closed_isok_grouped = df_observations_closed_isok_grouped.reindex(columns=[True, False])
    df_observations_closed_isok_grouped_team = df_observations_closed_isok_grouped.copy()
    indexes = df_observations_closed_isok_grouped_team.index
    
    for idx in indexes:
        if(idx.lower() not in [n.lower() for n in teamNames]):
            df_observations_closed_isok_grouped_team.drop(idx, inplace=True)

    count_team = df_observations_closed_isok_grouped_team.sum()
    count_all = df_observations_closed_isok_grouped.sum()
    count_others = count_all-count_team
    df_observations_closed_isok_grouped_team.loc['Outros'] = count_others

    ax = df_observations_closed_isok_grouped_team.plot(kind='bar', stacked=True, figsize=(15,7))
    ax.legend(labels=["OK", "NOK"], loc='center left', bbox_to_anchor=(1, 0.5))
    ax.set_title("QUALIDADE DAS OBSERVAÇÕES FECHADAS POR FUNCIONÁRIO DA COORDENAÇÃO")

    for p in ax.patches:
        height = p.get_height()
        if (height != 0):
            x = p.get_x() + p.get_width() / 2
            y = p.get_y() + height / 2
            ax.text(x,y, '{:.0f}'.format(height), ha='center', fontsize=16, color='black', rotation=30, path_effects=[pe.withStroke(linewidth=3, foreground="white")])

    # Save chart in output folder
    plt.savefig(f'output/Qualidade das observações fechadas por funcionário da coordenação.png', bbox_inches = "tight")

    #create a Pandas dataframe from some data.
    #teste1 = df_observations.groupby(['Analista Final']).count()
    #teste2 = teste1.copy()
    #indexes = teste2.index
    #for idx in indexes:
    #    if(idx.lower() not in [n.lower() for n in teamNames]):
    #        teste2 = teste2.drop(idx)

    #teste2 = teste2.sum()
    #df_observations['Analista Final'] = teste2['Analista Final']
    #df_observations[['Analista Final']] = df_observations_closed_responsible_grouped_team[['Analista Final']]

    df_observations_closed_isok_grouped = df_observations[['Analista Final','#','IsOK','Start date',]]
    logging.info('Observações fechadas por Assignee e funcionário da coordenação \n' + tabulate(df_observations_closed_isok_grouped, headers='keys', tablefmt='psql'))
    today = datetime.today()
    today = today.strftime("%d-%m-%YT%H-%M-%S")
    # Create a Pandas Excel writer using XlsxWriter as the engine.
    writer = pd.ExcelWriter('help-desk/Observações fechadas por Assignee e funcionário da coordenação.xlsx', engine='xlsxwriter')
    # Convert the dataframe to an XlsxWriter Excel object.
    df_observations_closed_isok_grouped.to_excel(writer, sheet_name='Analisadas por Assignee')
    # Close the Pandas Excel writer and output the Excel file.
    writer.save()

def main():
    logging.basicConfig(filename=f"relatório-{datetime.now().strftime('%d-%m-%YT%H%M%S')}.log",
                        filemode='w',
                        level=logging.INFO,
                        format='%(asctime)s - %(levelname)s - %(message)s',
                        datefmt='%d/%m/%Y %H:%M:%S')


    logging.info('###########################################')
    logging.info('## Relatório - Indicadores de Desempenho ##')
    logging.info('###########################################')

    logging.info("Configuração e verificação de dados")

    # salva o caminho de todos os arquivos *.csv da pasta inputs
    all_files_path = glob.glob("input/*.csv")
    df_list = []
    projectsFound = []

    # ler arquivos
    for file_path in tqdm(all_files_path, desc='Processando'):
        try:
            df = pd.read_csv(file_path, sep=',', encoding='latin-1')
            df_list.append(df)
        except FileNotFoundError as fnf_error:
            logging.info(f"Erro ao abrir o arquivo: {file_path}")
            logging.error(f'{fnf_error}')

    # print('Total de arquivos carregados:', len(df_list))
    logging.info(f'=> Total de arquivos carregados: {len(df_list)}')

    defect_managment = 'MSA Defect Management'
    field_trouble_report = 'MSA Field Trouble Report (FTR)'
    observations = 'MSA Observations'
    preliminary_defect = 'MSA Preliminary Defect'
    requiredProjects = [defect_managment, field_trouble_report, observations, preliminary_defect]
    logging.info('')
    logging.info(f'Projetos obrigatórios: {len(requiredProjects)}')

    logging.info(f'=> Projetos obrigatórios ({len(all_files_path)}): {requiredProjects}')

    logging.info('')
    logging.info(f'Projetos encontrados ({len(df_list)}):')
    print('')
    print(f'Projetos encontrados ({len(df_list)}):')
    
    df_defect_managment = None
    df_field_trouble_report = None
    df_observations = None
    df_preliminary_defect = None

    for df in df_list:
        projectsFound.append(str(df.Project[0]))
        if (df['Project'][0] == defect_managment):
            df_defect_managment = df
        elif (df['Project'][0] == field_trouble_report):
            df_field_trouble_report = df
        elif (df['Project'][0] == observations):
            df_observations = df
        elif (df['Project'][0] == preliminary_defect):
            df_preliminary_defect = df
        else:
            print(f"Projeto desconhecido: {df['Project']}")

        print(f'- {df.Project[0]}: {df.shape[0]} registros')

    print('')
    print('Projetos obrigatórios faltantes:')
    missing_projects = []
    if all(p in projectsFound for p in requiredProjects):
        print('- Nenhum')
        logging.info(f'=> Projetos obrigatórios faltantes (0): Nenhum')
    else:
        for p in requiredProjects:
            if p not in projectsFound:
                missing_projects.append(p)
                print(f'- {p}')
        logging.info(f'=> Projetos obrigatórios faltantes ({len(missing_projects)}): {missing_projects}')

    if (len(missing_projects) > 0):
        input("Arquivos obrigatórios faltantes, pressione enter para terminar")
        sys.exit()

    try:
        file = open('teams/confiabilidade.txt', 'r')
        teamNames = list(map(lambda x: x.strip(), file.readlines()))

        file = open('teams/helpdesk.txt', 'r')
        help_desk_team = list(map(lambda x: x.strip(), file.readlines()))

        print('')
        print(f'Equipe de confiabilidade ({len(teamNames)}):')
        logging.info(f'=> Equipe de Confiabilidade configurada ({len(teamNames)}): {teamNames}')
        for i, n in enumerate(teamNames):
            print(f'- {n}')

        print('')
        print(f'Equipe de Help Desk ({len(help_desk_team)}):')
        logging.info(f'=> Equipe de Help Desk configurada ({len(help_desk_team)}): {help_desk_team}')
        for i, n in enumerate(help_desk_team):
            print(f'- {n}')
    except:
        input("Problema ao carregar os arquivos das equipes (confiabilidade.txt e helpdesk.txt), pressione enter para terminar")
        sys.exit()                 

    # Busca pelo último analista de cada observação e alimenta os campos: Analista Final, Data Analista Final e Nivel Analista Final
    #define analista responsável pelo fechamento da observação
    def lastAnalist(row):
        for i, analist in enumerate([row[['Analista 4', 'Data Analista 4']],
                                    row[['Analista 3', 'Data Analista 3']],
                                    row[['Analista 2', 'Data Analista 2']],
                                    row[['Analista 1', 'Data Analista 1']]]):
            if(type(analist[1]) == str):
                return pd.Series([analist[0], analist[1], int(4-i)])

    df_observations[['Analista Final', 'Data Analista Final', 'Nivel Analista Final']] = df_observations.apply(lastAnalist, axis=1)

    # 8. Gráfico - Observações analisadas por Assignee e funcionário da coordenação
    try:
        generate_chart_4(df_observations, teamNames, df_defect_managment, df_preliminary_defect)
    except:
        logging.exception('Tempo de atendimento')
        logging.DEBUG
    
if __name__ == "__main__":
    main()

