# This is a sample Python script.
import numpy
#  QUESTO CODICE CONTIENE DATA READING DEI FILE CREATI CON PICKLE NEL MODELLO MeOH SYNTHESIS MODEL

import matplotlib as mpl
import matplotlib.pyplot as plt
import numpy as np
from scipy.integrate import solve_ivp
from scipy.optimize import fsolve
import os
import win32com.client as win32
import thermo
import pickle

 
###################################################################################
# STAMPA DEI RISULTATI

File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\1_CASO BASE\Input", 'rb')              # Legge File
Input = pickle.load(File1)                                                                                                                   # Legge i dati dal file
File1.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File2 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\1_CASO BASE\Output", 'rb')              # Legge File
Output = pickle.load(File2)                                                                                                                     # Legge i dati dal file
File2.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File3 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\1_CASO BASE\Trend", 'rb')                # Crea File
Trend = pickle.load(File3)                                                                                                                     # Legge i dati dal file
File3.close()                                                                                                                                   # Chiude il file (necessario per salvare)

print(Trend)
# np.savetxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",T_R1,delimiter=",")
# prova = np.loadtxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",delimiter=",")


###
# Valori di ingresso: Mass_Flow, Molar_Flow, Molar_Fraction, Mass_Fraction, SN, COR
# valori scalari: Eq_termodinamico_Prod, Eq_termo_Fraz, produzione, Fraz, Conv, T_max, T_end
# Trend: Temperatura, pressione,



################################################################
# Plotting
