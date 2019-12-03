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

def generate_chart_8(df_observations, teamNames):
    # 8. Gráfico - Tempo de atendimento
    print('')
    print(f'Gerando gráfico - Tempo de atendimento')

    def is_solution_lower_than_activation(activation_time, solution_time):
        if(solution_time[0] < activation_time[0]):
            return True      
        elif(solution_time[0] == activation_time[0]):
            if (solution_time[1] < activation_time[1]):
                True
        else:
            return False

    def duration_time(row):
        if (row['Atendido por Wabtec?'] == 'Yes'):
            if (row['Horário de Acionamento (hh:mm)'].find(':') != -1 and row['Horário de Solução (hh:mm)'].find(':') != -1):    
                activation_time = list(map(int, row['Horário de Acionamento (hh:mm)'].split(':')))
                solution_time = list(map(int, row['Horário de Solução (hh:mm)'].split(':')))
            
                activation_hours = activation_time[0] 
                activation_minutes = activation_time[1]
                solution_hours = 24 if activation_time[0] != solution_time[0] and solution_time[0] == 0 else solution_time[0]
                solution_minutes = solution_time[1]
            
                if (activation_hours != solution_hours and solution_hours == 0):
                        solution_hours = 24 
            
                t1 = timedelta(hours = activation_hours, minutes = activation_minutes)
                t2 = timedelta(hours = solution_hours, minutes = solution_minutes)
                duration = abs(t2-t1)
            
                return duration.total_seconds()/60
            else:
                return np.nan
        else:
            return -1        

    df_observations['Duration Time'] = df_observations.apply(duration_time, axis=1)
    # gerar relatório com essas observações onde o horários de acionamento e solução são inválidos
    df_observations_no_missing_duration = df_observations[df_observations['Atendido por Wabtec?']=='Yes'].dropna(subset=['Duration Time'])
    
    df_duration_opened_grouped = df_observations_no_missing_duration.groupby('Author').agg({'Duration Time':['min','max','mean']})

    ax = df_duration_opened_grouped.plot(kind='bar', stacked=False, figsize=(15,7))
    ax.legend(labels=['Mínimo', 'Máximo', 'Médio'],loc='center left', bbox_to_anchor=(1, 0.5))
    ax.set_title("TEMPO DE ATENDIMENTO")

    for p in ax.patches:
        height = p.get_height()
        if (height != 0):
            x = p.get_x() + p.get_width() / 2
            y = p.get_y() + height / 2
            ax.text(x,y, '{:.0f}'.format(height), ha='center', fontsize=16, color='black', rotation=30, path_effects=[pe.withStroke(linewidth=3, foreground="white")])

    # Save chart in output folder
    plt.savefig(f'output/Gráficos/HelpDesk - 04 - Tempo de atendimento.png', bbox_inches = "tight")


    # Create a Pandas dataframe from some data.
    df_observations = df_observations[df_observations['Atendido por Wabtec?']=='Yes']
    df_observations_no_missing_duration = df_observations[['Author','#','Start date','Atendido por Wabtec?','Horário de Acionamento (hh:mm)','Horário de Solução (hh:mm)', 'Duration Time']]
    logging.info('Tempo de atendimento \n' + tabulate(df_observations_no_missing_duration, headers='keys', tablefmt='psql'))
    today = datetime.today()
    today = today.strftime("%d-%m-%YT%H-%M-%S")
    # Create a Pandas Excel writer using XlsxWriter as the engine.
    writer = pd.ExcelWriter('output/Relatórios/HelpDesk - 04 -Tempo de atendimento.xlsx', engine='xlsxwriter')
    # Convert the dataframe to an XlsxWriter Excel object.
    df_observations_no_missing_duration.to_excel(writer, sheet_name='Tempo de atendimento')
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
        generate_chart_8(df_observations, teamNames)
    except:
        logging.exception('Tempo de atendimento')
        logging.DEBUG
    
if __name__ == "__main__":
    main()

