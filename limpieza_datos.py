import pandas as pd
import streamlit as st

ruta = "https://github.com/sebastianvallejo650-lgtm/Fundamentos-de-programaci-n/raw/refs/heads/main/data_prueba.csv"

df = pd.read_csv(ruta)
print(df.head())

st.title("Limpieza de Datos")
st.write("Esta aplicacion permite limpiar y procesar datos")

st.dataframe(df.head())

st.subheader("1.Columnas del dataset")
st.write(df.columns)

st.subheader("2. Valores nulos por columna")
nulos = df.isnull().sum().reset_index()
nulos.columns = ["Columna", "Valores nulos"]

st.subheader("3. Dimensiones del dataset")
filas, columnas = df.shape
c1, c2 = st.columns(2)
c1.metric("Filas", filas)
c2.metric("Columnas", columnas)

df.columns = df.columns.str.strip().str.lower().str.replace(' ','_')

df.rename(columns = {"nombre": "nombre_mascota"}, inplace = True)

st.subheader("4.Columnas del dataset despues de la limpieza")
st.write(df.columns)

#Eliminar filas y columnas completamente nulas
df.dropna(axis = 0, how = "all", inplace = True) # Fila = 0
df.dropna(axis = 1, how = "all", inplace = True) # Columna = 1

st.subheader("5. Dimensiones del dataset")
filas, columnas = df.shape
c1, c2 = st.columns(2)
c1.metric("Filas", filas)
c2.metric("Columnas", columnas)

df.drop(columns = ["nombre_mascota"], inplace = True)

st.subheader("6. Dataset limpieza parcial")
st.write(df)
