import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from streamlit_autorefresh import st_autorefresh
#import win32com.client as win32
#import pythoncom
import time
import sqlite3

# Atualiza a cada 1 minuto
st_autorefresh(interval=60000, key="refresh")

# Caminho do BD
BANCO = r"dados.db"
IMWEG = r"weg.jpg"

# Leitura dos dados
conn = sqlite3.connect(BANCO)
df = pd.read_sql_query("SELECT * FROM ESTIRENO",conn)
df['DataHora'] = df["DATA"]+ ' ' + df["HORA"]
df['Nivel2'] = ((df['NIVEL']-40)*(50000/159)).round(0)
dfEmail = pd.read_sql_query("SELECT * FROM EMAIL",conn)
conn.close()

# Lista de valores para gráficos

temp_atual_pt01 = df['PT01'].iloc[-1] 
temp_atual_pt03 = df['PT03'].iloc[-1]

temp_max_pt01 = df['PT01'].max() 
temp_max_pt03 = df['PT03'].max() 

temp_min_pt01 = df['PT01'].min()
temp_min_pt03 = df['PT03'].min()

linha_temp_max_pt01 = df[df['PT01'] == temp_max_pt01]
linha_temp_max_pt03 = df[df['PT03'] == temp_max_pt03]

linha_temp_min_pt01 = df[df['PT01'] == temp_min_pt01]
linha_temp_min_pt03 = df[df['PT03'] == temp_min_pt03]
End_email = ";".join(dfEmail['ENDEMAIL'].astype(str))

###############################
### *** ENVIO DE ALERTA *** ###
###############################

#if temp_atual_pt01 >= 20:
#    try:
#        pythoncom.CoInitialize()
#        outlook = win32.Dispatch("Outlook.Application")
#        mail = outlook.CreateItem(0)
#        mail.To = End_email
#        mail.Subject = "Temperatura Estireno alta"
#        mail.Body = f"A temperatura liquida do estireno está em {temp_atual_pt01} ºC e a da superficie do tanque esta em {temp_atual_pt03} ºC"
#        mail.Send()
                   
#    finally:
#        pythoncom.CoUninitialize()

# Função gráfico gauge
def grafico_gauge(valor, titulo):
    grafico = go.Figure(go.Indicator(
        mode="gauge+number",
        value=valor,
        title={'text': titulo,
                'font': {
                'color':"black"}
        },
        gauge={
            'axis': {'range': [0, 40]},
            'bar': {'color': "darkblue"},
            'steps': [
                {'range': [0, 15], 'color': "lightgreen"},
                {'range': [15, 25], 'color': "yellow"},
                {'range': [25, 40], 'color': "red"}
            ]
        }
    ))
    
    grafico.update_layout(
        height=150,   # altura do velocímetro
        width=200,    # largura do velocímetro
        margin=dict(l=20, r=20, t=50, b=20)
    )
    
    return grafico


# Estrutura página principal

st.set_page_config(page_title="Monitoramento de Temperatura", layout="wide") 

pagina = st.sidebar.radio(
    "Menu principal",
    ["Dados atuais", "Temperatura estireno", "Temperatura superfície do tanque","Nível do tanque","Válvulas multivias", "Configurações"]
)

if pagina == "Dados atuais":
    
    #Colunas dos titulos
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
       st.image(IMWEG, width=100)

    with colcab2:   

        st.title("Dados atuais - Monômero de estireno", width=2000)

    
    st.subheader("Temperatura parte líquida do tanque")

    # Colunas dos graficos parte liquida

    col1, col2, col3 = st.columns(3)
    
    gaugetempatual = grafico_gauge(temp_atual_pt01, "Temperatura atual do tanque(ºC)")
    gaugetemphistoricamax = grafico_gauge(temp_max_pt01, "Temperatura histórica máxima do tanque(ºC)")
    gaugetemphistoricamin = grafico_gauge(temp_min_pt01, "Temperatura histórica mínima do tanque(ºC)")

    with col1:
        st.plotly_chart(gaugetempatual, width="stretch")
        
    with col2:
        st.plotly_chart(gaugetemphistoricamax, width="stretch")
        
    with col3:
        st.plotly_chart(gaugetemphistoricamin, width="stretch")
    
    #Colunas das tabelas com historicos de temperatura minima e maxima
    
    coltab1, coltab2 = st.columns(2)
    
    with coltab1:  
        st.markdown(
            "<h5 style='color:black'><strong>Histórico de temperatura máxima</strong></h5>",
            unsafe_allow_html=True
        )
        st.table(linha_temp_max_pt01[["DataHora","PT01"]])
        
    with coltab2:   
        st.markdown(
            "<h5 style='color:black'>Histórico de temperatura mínima</h5>",
            unsafe_allow_html=True
        )
        st.table(linha_temp_min_pt01[["DataHora","PT01"]])

    st.subheader("Temperatura superfície / gasosa do tanque")

    # Colunas dos graficos parte liquida

    colpt031, colpt032, colpt033 = st.columns(3)
    
    gaugetempatualpt03 = grafico_gauge(temp_atual_pt03, "Temperatura atual do tanque(ºC)")
    gaugetemphistoricamaxpt03 = grafico_gauge(temp_max_pt03, "Temperatura histórica máxima do tanque(ºC)")
    gaugetemphistoricaminpt03 = grafico_gauge(temp_min_pt03, "Temperatura histórica mínima do tanque(ºC)")
    
    with colpt031:
        st.plotly_chart(gaugetempatualpt03, width="stretch")

    with colpt032:
        st.plotly_chart(gaugetemphistoricamaxpt03, width="stretch")
        
    with colpt033:
        st.plotly_chart(gaugetemphistoricaminpt03, width="stretch")
    
    coltab1pt03, coltab2pt03 = st.columns(2)
    
    with coltab1pt03:  
        st.markdown(
            "<h5 style='color:black'><strong>Histórico de temperatura máxima</strong></h5>",
            unsafe_allow_html=True
        )
        st.table(linha_temp_max_pt03[["DataHora","PT03"]])
        
    with coltab2pt03:   
        st.markdown(
            "<h5 style='color:black'>Histórico de temperatura mínima</h5>",
            unsafe_allow_html=True
        )
        st.table(linha_temp_min_pt03[["DataHora","PT03"]])

elif pagina == "Temperatura estireno":
    
    #Cabeçalho página
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
       st.image(IMWEG, width=100)

    with colcab2:   

        st.title("Histórico temperatura - Monômero de estireno", width=2000)
        
    #Seleção de período
    ultimos24 = st.checkbox("Mostrar somente as últimas 24 horas")
    
    if ultimos24:
        dados_grafico = df.tail(24)
        
    else:
        dados_grafico = df
    
    # Gráfico PT100 -1 e PT100-2
    fig1 = px.line(
        dados_grafico,
        x='DataHora',
        y=['PT01','PT02'],
        markers=True,
        title='Temperatura líquida do estireno'
    )

    fig1.add_hline(
        y=20,
        line_color="red",
        annotation_text="Máximo"
    )

    fig1.add_hline(
        y=12,
        line_color="blue",
        annotation_text="Mínimo"
    )
    fig1.update_layout(
        xaxis_title="Data/Hora",
        yaxis_title="Temperatura (°C)",
        yaxis=dict(range=[5,25])
    )
    
    st.plotly_chart(fig1, width="stretch")
    
elif pagina == "Válvulas multivias":
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
       st.image(IMWEG, width=100)

    with colcab2:   

        st.title("Monitoramento de acionamento válvula de sentido", width=2000)
    
    dfVALV = pd.DataFrame({
        'DATA_HORA': [
        '2026-11-17 08:00',
        '2026-11-17 08:05',
        '2026-11-17 08:07',
        '2026-11-17 08:45',
        '2026-11-17 08:47'
        ],
        'VALVULA': [0, 1, 0, 1, 0]
    })

    dfVALV['DATA_HORA'] = pd.to_datetime(dfVALV['DATA_HORA'])

    fig = go.Figure()

    fig.add_trace(
        go.Scatter(
            x=dfVALV['DATA_HORA'],
            y=dfVALV['VALVULA'],
            mode='lines',
            line_shape='hv',  # degrau horizontal-vertical
            name='Estado da Válvula',
            line=dict(color='blue', width=1)
        )
    )

    fig.update_layout(
        title="Histórico de Acionamento da Válvula",
        xaxis_title="Data/Hora",
        yaxis_title="Estado",
        yaxis=dict(
            tickvals=[0, 1],
            ticktext=['Fechada', 'Aberta']
        ),
        height=300
    )

    st.plotly_chart(fig, width="stretch")

elif pagina == "Configurações":
    #Cabeçalho página
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
        st.image(r"c:/users/armandoj/documents/estireno/weg.jpg", width=100)

    with colcab2:   
        st.title("Configurações de alarme do tanque", width=2000)
    
    #Funções de banco de dados
    
    def listar_emails():
        conn = sqlite3.connect(BANCO)
        df = pd.read_sql_query(
            "SELECT * FROM EMAIL",
            conn
        )
        conn.close()
        return df
    
    def incluir_email(email):
        conn = sqlite3.connect(BANCO)
        cursor = conn.cursor()

        try:
            cursor.execute(
                "INSERT INTO EMAIL (ENDEMAIL) VALUES (?)",
                (email,)
            )
            conn.commit()
            resultado = True
        except:
            resultado = False

        conn.close()
        return resultado
        
    def excluir_email(id_email):
        conn = sqlite3.connect(BANCO)
        cursor = conn.cursor()

        cursor.execute(
            "DELETE FROM EMAIL WHERE ID = ?",
            (id_email,)
        )
        conn.commit()
        conn.close()
        
    st.subheader("Lista de e-mails")

    df = listar_emails()

    for _, row in df.iterrows():

        col1, col2 = st.columns([5,1])

        with col1:
            st.write(row["ENDEMAIL"])

        with col2:
            if st.button("🗑️",key=f"del_{row['ID']}"):
                excluir_email(row["ID"])
                st.rerun()
                
    st.subheader("Adicionar novo e-mail")

    novo_email = st.text_input(
        "E-mail",
        placeholder="usuario@empresa.com"
    )

    if st.button("Adicionar"):
        if novo_email:

            if incluir_email(novo_email):
                st.success("E-mail cadastrado com sucesso.")
                time.sleep(2)
                st.rerun()

            else:
                st.error("E-mail já cadastrado.")
                time.sleep(2)
                st.rerun()
        
elif pagina == "Nível do tanque":
    #Cabeçalho página
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
        st.image(IMWEG, width=100)

    with colcab2:   
        st.title("Nível do tanque", width=2000)
        
    #Seleção de período
    ultimos24 = st.checkbox("Mostrar somente as últimas 24 horas")
    
    if ultimos24:
        dados_grafico = df.tail(24)
        
    else:
        dados_grafico = df
    
    # Gráfico Nível
    fig1 = px.line(
        dados_grafico,
        x='DataHora',
        y=['Nivel2'],
        markers=True,
        title='Nivel do tanque de monômero de estireno'
    )

    fig1.add_hline(
        y=45000,
        line_color="red",
        annotation_text="Máximo"
    )

    fig1.add_hline(
        y=1000,
        line_color="red",
        annotation_text="Mínimo"
    )
    fig1.update_layout(
        xaxis_title="Data/Hora",
        yaxis_title="Nível (L)",
        yaxis=dict(range=[0,50000])
    )
    
    st.plotly_chart(fig1, width="stretch")

elif pagina == "Temperatura superfície do tanque":
    #Cabeçalho página
    colcab1, colcab2 = st.columns([1,5])

    with colcab1:
        st.image(IMWEG, width=100)

    with colcab2:   
        st.title("Temperatura superfície do tanque", width=2000)
    
    #Seleção de período
    ultimos24 = st.checkbox("Mostrar somente as últimas 24 horas")
    
    if ultimos24:
        dados_grafico = df.tail(24)
        
    else:
        dados_grafico = df
    
    # Gráfico PT100-3
    fig1 = px.line(
        dados_grafico,
        x='DataHora',
        y=['PT03'],
        markers=True,
        title='Temperatura superfície do tanque'
    )

    fig1.add_hline(
        y=40,
        line_color="red",
        annotation_text="Máximo"
    )

    fig1.add_hline(
        y=15,
        line_color="blue",
        annotation_text="Mínimo"
    )
    fig1.update_layout(
        xaxis_title="Data/Hora",
        yaxis_title="Temperatura (°C)",
        yaxis=dict(range=[5,50])
    )
    
    st.plotly_chart(fig1, width="stretch")
