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

File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_R1", 'rb')              # Legge File
M_R1 = pickle.load(File1)*3600                                                                                                                    # Legge i dati dal file
File1.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File2 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\N_R1", 'rb')              # Legge File
N_R1 = pickle.load(File2)                                                                                                                     # Legge i dati dal file
File2.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File3 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\SN", 'rb')                # Crea File
SN = pickle.load(File3)                                                                                                                     # Legge i dati dal file
File3.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File4 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\COR", 'rb')                # Crea File
COR = pickle.load(File4)                                                                                                                     # Legge i dati dal file
File4.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File5 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_th_MeOH", 'rb')                # Crea File
M_th_MeOH = pickle.load(File5)                                                                                                                     # Legge i dati dal file
File5.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File6 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_f1_MeOH", 'rb')                # Crea File
M_f1_MeOH = pickle.load(File6)                                                                                                                     # Legge i dati dal file
File6.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File7 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\Conv_R1", 'rb')                # Crea File
Conv_R1 = pickle.load(File7)                                                                                                                     # Legge i dati dal file
File7.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File8 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\Conv_R1_eq", 'rb')                # Crea File
Conv_R1_eq = pickle.load(File8)                                                                                                                     # Legge i dati dal file
File8.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File9 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\T_R1_max", 'rb')                # Crea File
T_R1_max = pickle.load(File9)                                                                                                                     # Legge i dati dal file
File9.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File10 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\T_R1_end", 'rb')                # Crea File
T_R1_end = pickle.load(File10)                                                                                                                     # Legge i dati dal file
File10.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File11 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\omega_eq_MeOH", 'rb')                # Crea File
omega_eq_MeOH = pickle.load(File11)                                                                                                                     # Legge i dati dal file
File11.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File12 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\omega_R1_MeOH", 'rb')                # Crea File
omega_R1_MeOH = pickle.load(File12)                                                                                                                     # Legge i dati dal file
File12.close()                                                                                                                                   # Chiude il file (necessario per salvare)


# np.savetxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",T_R1,delimiter=",")
# prova = np.loadtxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",delimiter=",")


## PUNTI STRANI [58,3] , [55,8] , [52,13] , [49,18] , [46,23] , [43,28]

for i in range(6):

    M_R1[43+i*3,28-i*5] = (M_R1[43+i*3-1,28-i*5] + M_R1[43+i*3+1,28-i*5])/2
    M_th_MeOH[43 + i * 3, 28 - i * 5] = (M_th_MeOH[43 + i * 3 - 1, 28 - i * 5] + M_th_MeOH[43 + i * 3 + 1, 28 - i * 5]) / 2
    M_f1_MeOH[43 + i * 3, 28 - i * 5] = (M_f1_MeOH[43 + i * 3 - 1, 28 - i * 5] + M_f1_MeOH[43 + i * 3 + 1, 28 - i * 5]) / 2
    Conv_R1[43 + i * 3, 28 - i * 5] = (Conv_R1[43 + i * 3 - 1, 28 - i * 5] + Conv_R1[43 + i * 3 + 1, 28 - i * 5]) / 2
    Conv_R1_eq[43 + i * 3, 28 - i * 5] = (Conv_R1_eq[43 + i * 3 - 1, 28 - i * 5] + Conv_R1_eq[43 + i * 3 + 1, 28 - i * 5]) / 2
    T_R1_max[43 + i * 3, 28 - i * 5] = (T_R1_max[43 + i * 3 - 1, 28 - i * 5] + T_R1_max[43 + i * 3 + 1, 28 - i * 5]) / 2
    T_R1_end[43 + i * 3, 28 - i * 5] = (T_R1_end[43 + i * 3 - 1, 28 - i * 5] + T_R1_end[43 + i * 3 + 1, 28 - i * 5]) / 2
    omega_eq_MeOH[43 + i * 3, 28 - i * 5] = (omega_eq_MeOH[43 + i * 3 - 1, 28 - i * 5] + omega_eq_MeOH[43 + i * 3 + 1, 28 - i * 5]) / 2
    omega_R1_MeOH[43 + i * 3, 28 - i * 5] = (omega_R1_MeOH[43 + i * 3 - 1, 28 - i * 5] + omega_R1_MeOH[43 + i * 3 + 1, 28 - i * 5]) / 2



print(M_R1)
###
# Valori di ingresso: Mass_Flow, Molar_Flow, Molar_Fraction, Mass_Fraction, SN, COR
# valori scalari: Eq_termodinamico_Prod, Eq_termo_Fraz, produzione, Fraz, Conv, T_max, T_end
# Trend: Temperatura, pressione,



################################################################
# Plotting
