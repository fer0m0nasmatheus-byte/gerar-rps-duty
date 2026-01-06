*** Settings ***
Documentation       Gera RPS para realizar o cancelamento dos CNPJ's desejados
Library             RPA.Excel.Files
Library             RPA.Excel.Application
Library             RPA.Browser.Selenium
Library             RPA.FileSystem
Library             Converter.py
Library             DateTime
Library             OperatingSystem
Library             String
Library             Collections
Library             RPA.Robocorp.Vault
Library             RPA.Email.ImapSmtp   smtp_server=smtp.gmail.com  smtp_port=587
Task Setup  Authorize SMTP  account=${GMAIL_ACCOUNT}  password=${GMAIL_PASSWORD}

*** Variables ***
${caminho_downloads}   C:/Users/Matheus/Downloads/
#Arquivo SSW
${parte_fixa_1}  CSVTSU
${parte_fixa_2}  TSU[1]
${PASTA_DESTINO}  C:/Users/Matheus/Desktop/Relatorio-Duty/
#E-mails para a plataforma TSimples
${e-mails}  reembolso@broslogistica.com.br, robot.bros@broslogistica.com.br
#CNPJ do cliente
${cnpj_scz}  C:/Users/Matheus/Desktop/CNPJ-Duty/cnpj.xlsx
#Conta Gmail
${GMAIL_ACCOUNT}        robot.bros@broslogistica.com.br
${GMAIL_PASSWORD}       xzzh pvvv jluk vdnc
${RECIPIENT_ADDRESS}    ti@broslogistica.com.br,anapaula.ramos@broslogistica.com.br,faturamento.mtz@broslogistica.com.br
*** Tasks ***
Acessar SSW e Baixar Relatorio na 455
    RPA.Excel.Files.Open Workbook  ${cnpj_scz}
    ${dado_planilha_cnpj}=  Read Worksheet As Table  header=True
    Log  Dados Extraidos da planilha: ${dado_planilha_cnpj}
    FOR  ${cnpj}  IN  @{dado_planilha_cnpj}
        Open Available Browser    https://sistema.ssw.inf.br/bin/ssw0422  
        Set Window Size  1920    1080
        Sleep    3s
        Digitar Login SSW
        # Acessar a 455
        Sleep    3s
        Wait Until Element Is Visible  xpath=//*[@id="3"]  timeout=60s
        Input Text  xpath=//*[@id="3"]  455
        Sleep  2s
        Switch Window    NEW
        #Pega hora atual para colocar no nome do arquivo
        ${data_atual}=  Get Current Date  result_format=%d%m%y 
        ${subtrair_dias}=  Get Current Date  result_format=%d  increment=-1d
        ${data_inicio}=  Get Current Date  result_format=%d%m%y  increment=-${subtrair_dias}d
        #Gerar Relatorio#
        #Cliente ( CNPJ )
        Wait Until Element Is Visible  xpath=//*[@id="7"]  timeout=60s
        Input Text    xpath=//*[@id="7"]    ${cnpj["CNPJ"]}
        Input Text  xpath=//*[@id="8"]  t
        #Período de autorização
        Clear Element Text  xpath=//*[@id="11"]
        Input Text    xpath=//*[@id="11"]   ${data_inicio}${data_atual}
        #Tipo de documento
        Input Text    xpath=//*[@id="18"]    p
        #Liquidação ( P-pendente de faturamento, L-liquidado, F-faturado não liquidado, C-cancelado, B-bloq. financeiro,  R-repassados para agencia, D-descontos financeiros, T-todos [menos cancelados, anulados ou substituidos], X-todos )
        Input Text    xpath=//*[@id="21"]    t
        #Arquivo  ( R-relatório, E-Excel, C-Batchgeo coleta, B-Batchgeo entrega )
        Input Text    xpath=//*[@id="35"]    e
        #Dados complementares: ( A-Manifesto/Romaneio, B-Ocorrências, C-Comprov Entregas, D-Parceria, E-Fatura, F-Notas Fiscais, G-Resultado H-Vendedor, I-Averbação, J-Contabilidade, K-Outros, N-Sem dados complementares )
        Click Element    xpath=//*[@id="frm"]/div[54]/a[12]
        Click Element  xpath=//*[@id="frm"]/div[54]/a[6]
        #Confirmar?
        Click Element  xpath=//*[@id="40"]
        #ir para a 156
        Wait Until Element Is Visible  xpath=//*[@id="-1"]  timeout=60s
        Click Element  xpath=//*[@id="-1"]
        Sleep    5s
        #Verificar usuario na linha para baixar o relatorio
        Switch Window  NEW
        Sleep  3s
        #Pegar Usuario do campo do SSW
        ${index}=  Set Variable  2
        ${cont}=  Set Variable   0
        ${hora_atual}=  Get Current Date  result_format=%H%M%S  increment=-00:05:00
        Set Global Variable    ${hora_atual}
        WHILE  True
            ${user_line}=  RPA.Browser.Selenium.Get Text  xpath=/html/body/form/div[2]/div[2]/table[1]/tbody/tr[${index}]/td[4]/div
            ${download_validation}=  RPA.Browser.Selenium.Get Text  xpath=/html/body/form/div[2]/div[2]/table[1]/tbody/tr[${index}]/td[9]/div
            #Pega a Data atual
            Log  Usuario: ${user_line} da linha ${cont}
            #Validação do Usuario da linha atual
            IF  '${user_line}' != 'roboteas'  
                ${index}=  Evaluate  ${index} + 1
                Log  Trocando de linha, proxima: ${index}
            END

            #Validaçao do Status para download
            IF  '${download_validation}' != 'Baixar'
                Click Element  xpath=//*[@id="2"]
            ELSE
                #Pegar a data Dinamica
                #${hora_atual}=  Add Time To Date   ${hora_atual}    1 hours    date_format=%H%M%S
                ${data_para_pesquisa}=  Evaluate    "${hora_atual}".replace("1900-01-01 ", "").replace(".000", "").replace(":", "")
                Click Element  xpath=/html/body/form/div[2]/div[2]/table[1]/tbody/tr[${index}]/td[9]/div/a/u
                #Pega a sequencia do arquivo no SSW
                ${sequencia_arquivo_download}=  RPA.Browser.Selenium.Get Text  xpath=/html/body/form/div[2]/div[2]/table[1]/tbody/tr[${index}]/td[1]/div
                ${sequencia_arquivo_download}=  Verificar Arquivos  ${sequencia_arquivo_download}
                Set Global Variable    ${sequencia_arquivo_download}
                ${nome_arquivo}=  Set Variable  ${parte_fixa_1}${sequencia_arquivo_download}${parte_fixa_2}${data_para_pesquisa}.sswweb
                ${nome_arquivo_destino}=  Set Variable  ${parte_fixa_1}${sequencia_arquivo_download}${parte_fixa_2}${data_para_pesquisa}.csv
                Sleep  2s
                Click Element  xpath=/html/body/form/div[2]/div[2]/table[2]/tbody/tr/td[2]/a
                #Prepara para enviar o relatorio por e-mail
                Sleep  4s
                #Fim Prepara para enviar o relatorio por e-mail
                Exit For Loop
            END
            IF  '${download_validation}' == 'ERRO: NENHUM REGISTRO ENCONTRADO PARA OS PARÂMETROS INFORMADOS.' or '${download_validation}' == 'ERRO: NÃO HÁ MOVIMENTO PARA PERÍODO INFORMADO.'
                Exit For Loop
            ELSE
                Sleep  4s
                Continue For Loop
            END
            Sleep  5s
        END
        IF  '${download_validation}' == 'ERRO: NENHUM REGISTRO ENCONTRADO PARA OS PARÂMETROS INFORMADOS.' or '${download_validation}' == 'ERRO: NÃO HÁ MOVIMENTO PARA PERÍODO INFORMADO.'
            ${data_email}  Get Current Date  result_format=%d/%m/%Y  increment=-1 days
            log  CNPJ atual não teve nenhum relatorio a ser exibido.
            Log  CNPJ Atual: ${cnpj["CNPJ"]}
            Enviar arquivo Por E-mail - Sem Registro ou Movimentacao  ${cnpj["CNPJ"]}  ${data_email}
            Close Browser
        ELSE
        #Enviar arquivo para Pasta destino
            Mudar arquivo de Pasta Com Validacao  ${nome_arquivo}  ${nome_arquivo_destino}  ${pasta_destino}  ${data_para_pesquisa}  ${sequencia_arquivo_download}  ${cnpj["CNPJ"]}
            Sleep  4s
            Close Browser
        #Encontrar e tratar planilha
            Encontrar Planilha e Tratar  ${cnpj["CNPJ"]}
        END
        
    END
*** Keywords ***
Digitar Login SSW  
    ${secret_ssw}=  Get Secret  credenciais  
    # Acessar SSW
    Wait Until Element Is Visible    xpath=//*[@id="1"]  timeout=60s
    Input Text    xpath=//*[@id="1"]  ${secret_ssw}[dominio-ssw]
    Input Text    xpath=//*[@id="2"]  ${secret_ssw}[cpf-ssw]
    Input Text    xpath=//*[@id="3"]  ${secret_ssw}[user-ssw]
    Input Text    xpath=//*[@id="4"]  ${secret_ssw}[pass-ssw]
    Click Element    xpath=//*[@id="5"]
    #Caso de Erro ao efetuar Login ( o unico erro valido é o de bloqueio de acesso, de forma aleatoria o SSW bloqueia o acesso, o codigo abaixo contorna isso ).#
    Sleep  5s
    ${erro_login}=  Run Keyword And Return Status  Page Should Contain Element  xpath=//*[@id="errormsglabel"]/b
    IF  '${erro_login}' == 'True'
        Close Browser   
        Open Available Browser    https://sistema.ssw.inf.br/bin/ssw0422  
        Set Window Size  1920    1080
        Sleep    3s
        Digitar Login SSW
    END  
Verificar Arquivos
   [Arguments]  ${sequencia_arquivo_download}
    ${hora}=  Get Current Date  result_format=%H%M%S
    ${list}=  Convert To List  ${sequencia_arquivo_download}
    ${length_list}=  Get Length  ${list}  
    ${length_list}=  Convert To Integer  ${length_list}
    Log  ${length_list}
    #Quantas vezes vai ser adicionado 0 no nome do arquivo.
    ${repeat}=  Evaluate  8 - ${length_list}
    Log  Quantos digitos tem ${length_list}, quantos zeros precisa adicionar ${repeat}.
    ${count}=  Set Variable  1
    ${list_zero}=  Create List
    WHILE  ${count} <= ${repeat}
        Append To List  ${list_zero}  0
        ${count}=  Evaluate    ${count} + 1
    END
    ${list_zero}=  Convert To String  ${list_zero}
    ${list_zero}=  Evaluate    "${list_zero}".replace("[", "").replace("]", "").replace(" ", "").replace("'", "").replace(",", "")
    ${sequencia_arquivo_download}=  Catenate  ${list_zero}${sequencia_arquivo_download}
    Log  ${sequencia_arquivo_download}
    [Return]  ${sequencia_arquivo_download}

Mudar arquivo de Pasta Com Validacao
    [Arguments]  ${nome_arquivo}  ${nome_arquivo_destino}  ${pasta_destino}  ${data_para_pesquisa}  ${nome_controle}  ${cnpj}
    
    ${dia_atual}=   Get Current Date    result_format=%d%m%y
    ${novo_nome_arquivo}=  Set Variable  ${dia_atual}-${nome_controle}-${nome_arquivo_destino}
    ${pasta_destino_nome}=  Set Variable   ${pasta_destino}${nome_arquivo_destino}
    ${nome_completo_arquivo}=  Set Variable

    Log   Tentando mover arquivo: ${pasta_destino}${nome_arquivo_destino}

    # Definindo um contador para limitar as tentativas
    ${tentativas} =  Set Variable  0
    # Loop para tentar encontrar e mover o arquivo, ajustando os segundos
    WHILE   ${tentativas} < 999
        ${arquivo_existe} =  Run Keyword And Return Status  File Should Exist  ${caminho_downloads}${nome_completo_arquivo}
        Run Keyword If    '${arquivo_existe}' == 'True'    OperatingSystem.Move File    ${caminho_downloads}${nome_completo_arquivo}  ${pasta_destino}${nome_arquivo_destino}
        Run Keyword If    '${arquivo_existe}' == 'True'    Log    Arquivo encontrado e movido com sucesso para ${pasta_destino_nome}!
        Run Keyword If    '${arquivo_existe}' == 'True'    Exit For Loop
        # Se não encontrou, incrementa os segundos e tenta novamente
        Log  Arquivo não encontrado, ajustando nome e tentando novamente...
        ${data_para_pesquisa}=  Add Time to Date  ${data_para_pesquisa}  1 seconds  date_format=%H%M%S
        ${data_para_pesquisa}=  Evaluate  '${data_para_pesquisa}'.replace("1900-01-01 ","").replace(".000","").replace(":","")  
        ${nome_completo_arquivo}=  Set Variable  ${parte_fixa_1}${sequencia_arquivo_download}${parte_fixa_2}${data_para_pesquisa}.sswweb
        ${nome_arquivo_destino}=  Set Variable  ${parte_fixa_1}${sequencia_arquivo_download}${parte_fixa_2}${data_para_pesquisa}.csv
        ${nome_arquivo_destino_xlsx}=  Set Variable  ${parte_fixa_1}${sequencia_arquivo_download}${parte_fixa_2}${data_para_pesquisa}.xlsx
        ${caminho_completo_com_nome}=  Set Variable  ${CAMINHO_DOWNLOADS}${nome_completo_arquivo}
        Log  Tentando com o novo nome de arquivo: ${caminho_completo_com_nome}
        ${tentativas} =  Evaluate  ${tentativas} + 1
    END
    # Se o arquivo não for encontrado após todas as tentativas
    Set Global Variable   ${nome_arquivo_destino_xlsx}
    Set Global Variable  ${nome_arquivo_destino}
    Run Keyword If    ${tentativas} == 999    Log    Arquivo não foi encontrado após 999 tentativas.

Encontrar Planilha e Tratar
    [Arguments]  ${cnpj} 
    ${verificação_csv}=  Run Keyword And Return Status  File Should Exist   ${PASTA_DESTINO}${nome_arquivo_destino}
    #Criar nome XLSX
    ${data}=  Get Current Date  result_format=%d%m%Y-%H%M%S
    ${nome_xlsx}=  Set Variable  RPS-${data}-${cnpj}.xlsx
    #Abro a planilha com o aplicativo do Excel, salvo como um arquivo XLSX para que a manipulação seja 100% eficaz e manipulo com a biblioteca RPA.Excel.Files
    Converter CSV Para XLSX  ${nome_arquivo_destino}  ${nome_arquivo_destino}
    #OperatingSystem.Move File  ${caminho_downloads}${nome_arquivo_destino_xlsx}  ${PASTA_DESTINO}${nome_xlsx}
    RPA.Excel.Files.Open Workbook    ${PASTA_DESTINO}${nome_arquivo_destino_xlsx}
    Delete Columns    A
    Delete Columns    DQ  DS
    Delete Columns    DO
    Delete Columns    BQ  DM
    Delete Columns    BO
    Delete Columns    BI  BL
    Delete Columns    BF
    Delete Columns    BD
    Delete Columns    AJ  AZ
    Delete Columns    AB  AG
    Delete Columns    X  Y
    Delete Columns    P  V
    Delete Columns    K  L
    Delete Columns    G
    Delete Columns    D  E
    Save Workbook
    Close Workbook
    #Cancelar RPS 
    Cancelar RPS 450  ${PASTA_DESTINO}  ${nome_arquivo_destino_xlsx}
    Sleep  5s
    Enviar arquivo Por E-mail  ${cnpj}  ${nome_arquivo_destino_xlsx}

Enviar arquivo Por E-mail  
    [Arguments]  ${cnpj}  ${nome_arquivo_destino_xlsx}
    # Enviar e-mail com o anexo
    Send Message  sender=Robot Bros ${GMAIL_ACCOUNT}
    ...           recipients=${RECIPIENT_ADDRESS}
    ...           subject=Relatório de RPS cancelados que devem ser substituidos por CTes – autorização via planilha - CNPJ ${cnpj}
    ...           body=Bom dia,<br> Ana Paula, Em anexo segue as RPS<br><br><br><br>Agradeço por usar meus serviços.<br><b>Atenciosamente, Hórus</b>.
    ...           html=True
    ...           attachments=${PASTA_DESTINO}${nome_arquivo_destino_xlsx}

Enviar arquivo Por E-mail - Sem Registro ou Movimentacao
    [Arguments]  ${cnpj}  ${data_email}
    # Enviar e-mail de alerta
    Send Message  sender=Robot Bros ${GMAIL_ACCOUNT}
    ...           recipients=matheus.souza@broslogistica.com.br
    ...           subject=Cliente sem paletização - CNPJ ${cnpj}
    ...           body=O cliente - CNPJ ${cnpj} na data ${data_email} não teve nenhuma paletização gerada.<br><br><br>Agradeço por usar meus serviços.<br><b>Atenciosamente, Hórus</b>.
    ...           html=True

Converter CSV Para XLSX
    [Arguments]  ${nome_arquivo_destino}  ${nome_arquivo_destino}

    ${output_path}=    Convert Csv To Xlsx  ${PASTA_DESTINO}${nome_arquivo_destino}  1  ;  latin1

Cancelar RPS 450
    [Arguments]  ${PASTA_DESTINO}  ${nome_xlsx}
    Open Available Browser    https://sistema.ssw.inf.br/bin/ssw0422  
    Set Window Size  1920    1080
    Sleep    3s
    Digitar Login SSW
    Wait Until Element Is Visible  xpath=//*[@id="3"]  timeout=60s
    Input Text    xpath=//*[@id="3"]    450
    Sleep  2s
    Switch Window  NEW
    RPA.Excel.Files.Open Workbook    ${PASTA_DESTINO}${nome_xlsx}
    ${dados_planilha}=  Read Worksheet As Table  header=True
    #tela inicial da 450 vai digitar a CTRC e cancelar
    FOR  ${dados}  IN  @{dados_planilha}
        ${length}=  Get Length  "${dados['Chave CT-e']}"
        ${ctrc}=  Evaluate  "${dados["Serie/Numero CTRC"]}".replace("-", "")
        IF  ${length} == 3
            Log  Campo Vazio: ${dados['Chave CT-e']}
            Log  Cancelando CTe
            Wait Until Element Is Visible    xpath=//*[@name="f1"]  timeout=540s
            Input Text    xpath=//*[@name="f1"]  ${ctrc}
            Sleep  3s
            ${check_erro}=  Run Keyword And Return Status  Page Should Contain Element  xpath=//*[@id="errormsglabel"]
            IF  "${check_erro}" == "True"
                ${text_erro}=  Get Text  xpath=//*[@id="errormsglabel"]
                Log  ${text_erro}
                Click Element  xpath=//*[@id="0"]
                Continue For Loop
            ELSE
                Wait Until Element Is Visible    xpath=//*[@id="2"]  timeout=540s
                Input Text    xpath=//*[@id="2"]    REALIZADA O CANCELAMENTO DA PALETIZAÇÃO.
                Click Element  xpath=//*[@id="3"]
                Sleep  3s
                ${check_erro}=  Run Keyword And Return Status  Page Should Contain Element  xpath=//*[@id="errormsglabel"]
                IF  "${check_erro}" == "True"
                    ${text_erro}=  Get Text  xpath=//*[@id="errormsglabel"]
                    Log  ${text_erro}
                    Click Element  xpath=//*[@id="0"]
                    Click Element  xpath=//*[@id="4"]
                    Sleep  2s
                END
            END
            Click Element  xpath=//*[@id="2"]
        ELSE
            Log  CTRC com chave de CTe. CTRC em questão não foi cancelada.
            Log  CTRC: ${ctrc} / Chave do CTe: ${dados['Chave CT-e']}
        END
    END
    Sleep  10s 
    Close All Browsers