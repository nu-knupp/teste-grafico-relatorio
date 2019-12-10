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

def generate_chart_5(df_observations, teamNames):
    # 5. Gráfico - Observações abertas por Assignee e funcionário do Help Desk
    print('')
    print(f'Gerando gráfico - Observações abertas por Assignee e funcionário do Help Desk')

    df_observations_opened_assignee_grouped = df_observations.groupby(['Author','Assignee'])['Assignee'].count()
    df_observations_opened_assignee_grouped = df_observations_opened_assignee_grouped.unstack()

    sns.set(context='poster')
    ax = df_observations_opened_assignee_grouped.plot(kind='bar', stacked=True, figsize=(15,7))
    ax.legend(loc='center left', bbox_to_anchor=(1, 0.5))
    ax.set_title("OBSERVAÇÕES ABERTAS POR ASSIGNEE E FUNCIONÁRIO DO HELP DESK")

    for p in ax.patches:
        height = p.get_height()
        if (height != 0):
            x = p.get_x() + p.get_width() / 2
            y = p.get_y() + height / 2
            ax.text(x,y, '{:.0f}'.format(height), ha='center', fontsize=16, color='black', rotation=30, path_effects=[pe.withStroke(linewidth=3, foreground="white")])

    author_sum_total = df_observations_opened_assignee_grouped.sum(axis=1)
    for i, count in enumerate(author_sum_total):
        if (count != 0):
            x = i
            y = count + 3
            ax.text(x,y, '{:.0f}'.format(count), ha='center', fontsize=18, color='black', rotation=0, path_effects=[pe.withStroke(linewidth=3, foreground="white")])

    # Save chart in output folder
    plt.savefig(f'output/Gráficos/HelpDesk - 01 - Observações abertas por Assignee e funcionário do Help Desk.png', bbox_inches = "tight")

    # Create a Pandas dataframe from some data.
    df_observations_opened_assignee_grouped = df_observations[['Author','#','Assignee','Start date']]
    ###logging.info('Observações abertas por Assignee e funcionário do Help Desk \n' + tabulate(df_observations_opened_assignee_grouped, headers='keys', tablefmt='psql'))
    today = datetime.today()
    today = today.strftime("%d-%m-%YT%H-%M-%S")
    # Create a Pandas Excel writer using XlsxWriter as the engine.
    writer = pd.ExcelWriter('output/Relatórios/HelpDesk - 01 - Observações abertas por Assignee e funcionário do Help Desk.xlsx', engine='xlsxwriter')
    # Convert the dataframe to an XlsxWriter Excel object.
    df_observations_opened_assignee_grouped.to_excel(writer, sheet_name='Abertas por Assigne')
    # Close the Pandas Excel writer and output the Excel file.
    writer.save()

    #relatório com a razão do número de obs abertas por dias trabalhados por cada colaborador
    df_observations_opened_grouped = df_observations[['Author','Start date']]
    df_observations_opened_grouped = df_observations_opened_grouped.groupby(['Author','Start date'])['Author'].count()
    df_observations_opened_grouped = df_observations_opened_grouped.unstack()
    df_observations_opened_grouped['Total'] = df_observations_opened_grouped.sum(axis=1)
    num_of_days = df_observations_opened_grouped.groupby(['Author']).count()
    df_observations_opened_grouped['Dias'] = num_of_days.sum(axis=1)
    df_observations_opened_grouped['Razão'] = df_observations_opened_grouped['Total']/df_observations_opened_grouped['Dias']
    logging.info('Quantidade de observações fechadas por assignee, por funcionário da coordenação \n' + tabulate(df_observations_opened_grouped, headers='keys', tablefmt='psql'))
    today = datetime.today()
    today = today.strftime("%d-%m-%YT%H-%M-%S")
    writer = pd.ExcelWriter('output/Relatórios/HelpDesk - 01 - Relatório com a razão do número de obs abertas por dias trabalhados por cada colaborador.xlsx', engine='xlsxwriter')
    df_observations_opened_grouped.to_excel(writer, sheet_name='Fechadas por Assignee')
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
        generate_chart_5(df_observations, teamNames)
    except:
        logging.exception('Fechadas por Assignee')
        logging.DEBUG
    
if __name__ == "__main__":
    main()

