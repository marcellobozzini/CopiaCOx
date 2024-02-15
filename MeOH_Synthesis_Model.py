# This is a sample Python script.
import numpy
#  QUESTO CODICE CONTIENE MODELLO COMPLETO DI 1 REATTORE METANOLO CON RAFFREDDAMENTO A BW
#  CINETICA Vanden Bussche–Froment (VBF), EOS: SRK

import matplotlib as mpl
import matplotlib.pyplot as plt
import numpy as np
from scipy.integrate import solve_ivp
from scipy.optimize import fsolve
import os
import win32com.client as win32
import thermo
import pickle


def GetStagnantThermalCond(x,Epsilon,B2,Kappa,K_gas):

    # x = Stagnant Thermal Conductivity

    Equation = - x/K_gas + (1-np.sqrt((1-Epsilon))) + 2*np.sqrt((1-Epsilon))*x/(1-B2*Kappa**-1)*(B2*(1-Kappa**-1)/(1-B2*Kappa**-1)**2*np.log(Kappa/B2)-(B2-1)/(1-B2*Kappa**-1)+(B2+1)/2)

    return Equation
def GetMolarFraction(x,SN,COR):

    #x[0:2] # CO, CO2, H2

    Equation = np.zeros(3)

    Equation[0] = SN-(x[2]-x[1])/(x[0]+x[1])
    Equation[1] = COR-x[1]/(x[0]+x[1])
    Equation[2] = 1-x[0]-x[1]-x[2]

    return Equation


def ThermoEq(x,Fi,nu,P,Teq,R,Tcs,Pcs,omegas):

    # x = [lambda1, lambda2]

    Ppa = P * 1E5                                                                                   # Pressure [Pa]

    z = (Fi + np.sum(x*np.transpose(nu),1))/np.sum(Fi + np.sum(x*np.transpose(nu),1))                                   # Molar Fraction Eq. Condition

    SRK_MIXV = thermo.eos_mix.SRKMIX(T=np.abs(Teq), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=z)

    if SRK_MIXV.phase == "g":
        f_i = SRK_MIXV.fugacities_g*10**-5                                                 # fugacity for each comp. in mixture [Bar]
    else:
        f_i = SRK_MIXV.fugacities_l*10**-5                                                 # fugacity for each comp. in mixture [Bar]

    Keq2 = np.prod(f_i**nu,1)

    A = np.array([-201860.000000000,     -111408.000000000,          -393437.687500000,          0,  -241215.796875000,          -77195.6328125000])
    B = np.array([125.416000366211,      -89.5086593627930,          -3.46147894859314,          0,   43.4085617065430,           87.7374801635742])
    C = np.array([2.03450005501509e-002,  9.74145019426942e-004,      1.02245097514242e-003,     0,   4.95832785964012e-003,      8.59465822577477e-003])

    DGof = A + B * Teq + C * Teq ** 2                                       # Molar Gibbs Free energy per component [kJ/kmol], DA HYSYS
    DGreact = np.sum(DGof * nu,1)                                           # Gibbs free energy of reaction [kJ/kmol]]

    Keq = np.exp(-DGreact/R/Teq)                                            # Equilibrium constant at Teq

    Equation = Keq2 - Keq

    return Equation

def TubularReactor(z,y,Epsilon,Dp,Hp,m,Aint,MW,nu,R,DHreact,DynVis,K_gas,dTube,Nt,DHvap,TShell,RhoC,Tcs,Pcs,omegas):

    omega = y[0:6]
    T = y[6]
    mvap = y[7]
    P = y[8]

    # Aux. Calculations

    mi = m*omega                                           # Mass flowrate per tube per component [kg/s tube]
    ni = np.divide(mi,MW)                                  # Molar flowrate per tube per component [kmol/s tube]
    ntot = np.sum(ni)                                       # Molar flowrate per tube [kmol/s tube]
    yi = ni/ntot                                            # Molar fraction

    Pi = P*yi                                               # Partial Pressure
    Ppa = P * 1E5                                           # Pressure [Pa]

    Eta = 1                                                 # Efficiency of reaction

    MWmix = np.sum(yi*MW)                                   # Mixture

    # EOS SRK for estimation of physical properties
    try:
        SRK_MIXV = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=yi)

        if SRK_MIXV.phase == "g":
            v_V = SRK_MIXV.rho_g                                                    # Gas molar density [mol/m3]
        else:
            v_V = SRK_MIXV.rho_l                                                    # Gas molar density [mol/m3] for critical Mixtures
    except:
        v_V = 1350

    RhoGas = v_V / 1000 * MWmix                                                 # Gas mass density [kg/m3]

    VolFlow_R1 = m / RhoGas                                                     # Volumetric flow per tube [m3/s]

    u = VolFlow_R1 / (Aint * Epsilon)                                           # Gas velocity in the tube [m/s]            (BASSA)
    Re = RhoGas * u * dTube / DynVis                                            # Reynolds number []

    # Mixture massive Specific Heat calculation (Shomate Equation)

    A = np.array([116.9,    25.568         ,24.997          ,7.903*4.184            ,30.092            ,-0.703      ])
    B = np.array([0,        6.096e-3      ,55.187e-3        ,-2.716*4.184e-3        ,6.832e-3          ,108.477e-3  ])
    C = np.array([0,        4.055e-6      ,-33.691e-6       ,2.733*4.184e-6         ,6.793e-6          ,-42.5223e-6  ])
    D = np.array([0,        -2.671e-9     ,7.948e-9         ,-0.6627*4.184e-9       ,-2.534e-9         ,5.8633e-9    ])
    E = np.array([0,        0.131e+6      ,-0.137e+6        ,-0.038*4.184e+6        ,0.082e+6          ,0.679e+6    ])

    Cp_mol = A+B*T+C*T**2+D*T**3+E/T**2                         # Molar specific heat per component [kJ/kmolK]
    Cp = Cp_mol/MW*1000                                         # Mass specific heat per component [J/kgK]

    Cpmix = np.sum(Cp*omega)                                    # Mixture specific heat [J/kgK]]

    DHreact_T = DHreact + np.sum(nu*(A*(T-298) + B*(T**2-298**2)/2 + C*(T**3-298**3)/3 + D*(T**4-298**4)/4 - E*(1/T-1/298)),1)

    # Heat Transfer Coefficient Calculation

    K_cat = 0.21 + 0.00015*T                                                        # Conductivity of solid catalyst pellet
    Kappa = K_cat/K_gas
    B2 = 2.5*((1-Epsilon)/Epsilon)**1.11

    Root = fsolve(GetStagnantThermalCond, x0=0.015, args=(Epsilon,B2,Kappa,K_gas))   # Effective stagnant thermal conductivity
    K_r = Root[0]

    Dpv = Dp*(3*Hp/2/Dp)**(1/3)                                                       # Volume-Equivalent particle diameter
    Ratio = dTube/Dpv

    Pr = Cpmix*DynVis/K_gas                                                         # Prandtl number

    Pe0 = Re*Pr                                                                     # Peclet number fluid heat transfer
    Pe00 = 8*(2-(1-2/Ratio)**2)                                                      # Peclet number for radial heat transfer

    K_er = K_gas*(K_r/K_gas+Pe0/Pe00)

    Nu_w0 = (1.3+5/Ratio)*(K_r/K_gas)
    Nu_w = 0.3*Re**0.75*Pr**(1/3)                                                    # Perry 9th ed.
    Nu_m = 0.054*Re*Pr

    Nu = Nu_w0 + (1/Nu_w+1/Nu_m)**-1

    h_w = Nu*K_gas/dTube

    h_out = 1500                                                                    # Negligible

    K_wall = 15                                                                     # Wall Conductivity (Stainless Steel) [W/mK]
    Thick = 0.00277                                                                 # Tube Thickness [m]

    Biot = h_w * dTube / 2 / K_wall                                                 # Biot Number

    U = 1/(1/h_w + Thick/K_wall + dTube/2/3/K_er*(Biot+3)/(Biot+4) + 1/h_out)

##################################################################
# Kinetic Costant and Rate of reaction (VBF original)

    kd1 = 1.07 * np.exp(+36696 / R / T)
    kr1 = 4.18e+10 * np.exp(-21999 / R / T)
    k11 = 3453.6
    k12 = 0.499 * np.exp(+17197 / R / T)
    k13 = 6.62e-11 * np.exp(+1.2412e+5 / R / T)

    kd2 = 1.22e+10 * np.exp(-94765 / R / T)
    kr2 = 1.14e+8 * np.exp(-55080 / R / T)
    k21 = 3453.6
    k22 = 0.499 * np.exp(+17197 / R / T)
    k23 = 6.62e-11 * np.exp(+1.2412e+5 / R / T)

    rj = np.array([(kd1 * Pi[2] * Pi[3] - kr1 * Pi[0] * Pi[4] / Pi[3] ** 2) / (1 + k11 * Pi[4] / Pi[3] + k12 * Pi[3] ** (0.5) + k13 * Pi[4]) ** 3, (kd2 * Pi[2] - kr2 * Pi[1] * Pi[4] / Pi[3]) / (1 + k21 * Pi[4] / Pi[3] + k22 * Pi[3] ** 0.5 + k23 * Pi[4])]) * RhoC * (1-Epsilon)/1000

    ################################################################################
# Equations
    Reactor1 = Aint / m * MW[0] * np.sum(np.multiply(nu[:, 0], np.multiply(Eta, rj)))
    Reactor2 = Aint / m * MW[1] * np.sum(np.multiply(nu[:, 1], np.multiply(Eta, rj)))
    Reactor3 = Aint / m * MW[2] * np.sum(np.multiply(nu[:, 2], np.multiply(Eta, rj)))
    Reactor4 = Aint / m * MW[3] * np.sum(np.multiply(nu[:, 3], np.multiply(Eta, rj)))
    Reactor5 = Aint / m * MW[4] * np.sum(np.multiply(nu[:, 4], np.multiply(Eta, rj)))
    Reactor6 = Aint / m * MW[5] * np.sum(np.multiply(nu[:, 5], np.multiply(Eta, rj)))
    Reactor7 = (np.pi*dTube*U*(TShell-T)+np.sum(np.multiply(-DHreact_T,np.multiply(Eta,rj)))*10**3*Aint)/m/Cpmix
    Reactor8 = (np.pi*dTube*U*(T-TShell)/DHvap*Nt)
    Reactor9 = (-(1.75+150*(1-Epsilon)/Re)*u**2*RhoGas/Dp*(1-Epsilon)/Epsilon**3)*10**(-5)

    return np.array([Reactor1, Reactor2, Reactor3, Reactor4, Reactor5, Reactor6, Reactor7, Reactor8, Reactor9])

# Components  [MeOH, CO, CO2, H2, H2O, Me]

################################################################################
# SENSITIVITY ANALYSIS SETTING
StepSN = 80
StepCOR = 33

SN_0 = 1
COR_0 = 0.01

M_R1 = np.zeros((StepSN,StepCOR))
N_R1 = np.zeros((StepSN,StepCOR))
SN = np.zeros((StepSN,StepCOR))
COR = np.zeros((StepSN,StepCOR))

M_th_MeOH = np.zeros((StepSN,StepCOR))
M_f1_MeOH = np.zeros((StepSN,StepCOR))
Conv_R1 = np.zeros((StepSN,StepCOR))
Conv_R1_eq = np.zeros((StepSN,StepCOR))
T_R1_max = np.zeros((StepSN,StepCOR))
T_R1_end = np.zeros((StepSN,StepCOR))
omega_eq_MeOH = np.zeros((StepSN,StepCOR))
omega_R1_MeOH = np.zeros((StepSN,StepCOR))

Lambd1 = np.zeros((StepSN,StepCOR))
Lambd2 = np.zeros((StepSN,StepCOR))
Lambd1[0, 0] = 200
Lambd2[0, 0] = -200

################################################################################
# INPUT DATA FIRST REACTOR

nu = np.array([[1, 0, -1, -3, 1, 0],
            [0, 1, -1, -1, 1, 0]])  # CO2toMeOH ; WGS
MW = np.array([32.04, 28.01, 44.01, 2.016, 18.01528, 16.04])                    # Molecular Molar weight       [kg/kmol]
Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])

# Reactor Design

Nt = 540                                                                             # Number of tubes
dTube = 4.272e-2                                                                    # Tube diameter [m], 1.5in
Length = 6                                                                               # Length of the reactor [m]

Epsilon = 0.387                                                                     # Void Fraction
RhoC = 1170                                                                         # Catalyst density [kg/m3]
Dp = 6e-3                                                                           # Catalyst particle diameter [m]
Hp = 4e-3                                                                           # Catalyst particle height [m]

DHvap = 1726.67e+3                                                                  # Mass heat of Vap. [J/kg]
Pshell = 40                                                                         # BW pressure
TShell = 250 + 273.15                                                             # Inlet Oil Temperature at first reactor [K]

# Input Streams Definition

for i in range(StepSN):

    for j in range(StepCOR):

        N_R1[i,j] = 1200                                                                         # Input Molar Flowrate [kmol/h]
        SN[i,j] = SN_0 + 0.05*i                                                                            # Inlet Stoichiometric number
        COR[i,j] = COR_0 + 0.03*j                                                                           # Inlet Carbon Oxide Ratio
        FirstGuess_in = np.array([0.2, 0.2, 0.6])
        root = fsolve(GetMolarFraction, x0=FirstGuess_in, args=(SN[i,j],COR[i,j]))

        MWmix_R1 = root[0] * MW[1] + root[1] * MW[2] + root[2] * MW[3]                                   # Mixture molecular weight
        M_R1[i,j] = N_R1[i,j] * MWmix_R1 / 3600                                                                 # Input Mass Flowrate [kg/s]

        omegain_R1 = np.array([0.00, root[0] * MW[1] / MWmix_R1, root[1] * MW[2] / MWmix_R1, root[2] * MW[3] / MWmix_R1, 0.00, 0.00])                   # Inlet mass composition

        Tin_R1 = 250 + 273.15                                                                # Inlet Temperature [K]
        Pin_R1 = 60                                                                        # Inlet Pressure [Bar]

        # Thermodynamic Data

        R = 8.314                                                                          # [kj/kmolK]
        DH0f = np.array([-200.66, -110.525, -393.509, 0, -241.818, 1])                     # Enthalpy of formation             [kj/mol]

        ################################################################################
        # AUXILIARY CALCULATIONS

        Aint = numpy.pi*dTube**2/4                                                          # Tube section [m2]

        m_R1 = M_R1[i,j]/Nt                                                                      # Mass Flowrate per tube [kg/s tube]

        K_gas = 0.13455                                                                # Thermal Conductivity [w/mK]
        DynVis_R1 = 1.84e-5                                                                 # Dynamic Viscosity (Average condition) [Kg/ms]

        DHreact = np.sum(np.multiply(nu,DH0f),axis=1).transpose()*10**3                     # Enthalpy of reaction              [kj/kmol]

        ################################################################################
        # SOLVER FIRST REACTOR

        zspan = np.array([0,Length])
        z = np.linspace(0,Length,401)
        m_vap_0 = 0                                                                            # Steam generated
        y0_R1 = np.concatenate((omegain_R1, [Tin_R1], [m_vap_0], [Pin_R1]))

        sol = solve_ivp(TubularReactor, zspan, y0_R1, t_eval=z, args=(Epsilon, Dp, Hp, m_R1, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, Nt, DHvap, TShell, RhoC, Tcs, Pcs, omegas))

        omega_R1 = np.zeros( (6,401) )
        omega_R1 = sol.y[0:6]                              # y[6] è il metano che rimane invariato
        T_R1 = sol.y[6] - 273.15
        mvap = sol.y[7]
        P_R1 = sol.y[8]

        T_R1_max[i,j] = T_R1.max()
        T_R1_end[i,j] = T_R1[-1]

        ################################################################################
        # REACTOR INLET
        Mi_R1 = M_R1[i,j] * omegain_R1 * 3600                                            # Mass flowrate per component [kg/h]
        Ni_R1 = np.divide(Mi_R1, MW)                                        # Molar flowrate per component [kmol/h]
        N_R1[i,j] = np.sum(Ni_R1)                                             # Molar flowrate [kmol/h]
        zi_R1 = Ni_R1 / N_R1[i,j]                                             # Inlet Molar fraction to reactor

        ################################################################################
        # REACTOR OUTLET

        Mi_f1 = M_R1[i,j] * omega_R1[:,-1] * 3600                                        # Mass flowrate per component [kg/h]
        Ni_f1 = np.divide(Mi_f1, MW)                                        # Molar flowrate per component [kmol/h]
        N_f1 = np.sum(Ni_f1)                                             # Molar flowrate [kmol/h]
        zi_f1 = Ni_f1 / N_f1                                             # Inlet Molar fraction to separator
        MWmix_f1 = np.sum(np.multiply(zi_f1,MW))                            # Mixture molecular weight
        F_f1 = M_R1/MWmix_f1*3600                                                # Inlet Molar flowrate [kmol/h]

        M_f1_MeOH[i,j] = Mi_f1[0]
        omega_R1_MeOH[i,j] = omega_R1[0,-1]

        ################################################################################
        #Thermodynamic Equilibrium

        if i >= 0 and j > 0:
            FirstGuess_in = np.array([Lambd1[i,j-1] , Lambd2[i,j-1]])
        elif i>0 and j == 0:
            FirstGuess_in = np.array([Lambd1[i-1,j] , Lambd2[i-1,j]])
        # elif i==0 and j>0:
        #     FirstGuess_in = np.array([Lambd1[i,j-1] , Lambd2[i,j-1]])
        else:
            FirstGuess_in = np.array([Lambd1[0,0] , Lambd2[0,0]])

        root = fsolve(ThermoEq, x0=FirstGuess_in, args=(Ni_R1,nu,Pin_R1,TShell,R,Tcs,Pcs,omegas))

        lam = np.array([root[0], root[1]])                                                                                    # Lambda
        Lambd1[i,j] = lam[0]
        Lambd2[i,j] = lam[1]


        Fi_th = Ni_R1 + np.sum(lam * np.transpose(nu), 1)                                                                         # Molar flow at equilibrium [kmol/h]
        M_th = Fi_th * MW
        M_th_MeOH[i,j] = M_th[0]

        z_eq = Fi_th / np.sum(Fi_th)                                                                                              # Molar Fraction Eq. Condition
        omega_eq = M_th/np.sum(M_th)                                                                                          # Mass fraction Eq. condition
        omega_eq_MeOH[i,j] = omega_eq[0]

        ################################################################
        # POST CALCULATION
        Conv_R1_eq[i,j] = (Ni_R1[2]+Ni_R1[1]-Fi_th[2]-Fi_th[1])/(Ni_R1[2]+Ni_R1[1])                                                # COx Conv at eq.
        Conv_R1[i,j] = (Ni_R1[2]+Ni_R1[1]-Ni_f1[1]-Ni_f1[2])/(Ni_R1[2]+Ni_R1[1])                                                   # COx Conv

        print('StepSN=' + str(i) + '\nStepCOR=' + str(j))



# Input = np.append([np.array([M_R1*3600, N_R1, SN, COR])], [np.array(zi_R1[0:4])], axis=0)
# Input = np.concatenate((Input, [omegain_R1[0:4]]), axis=0)
#
# Output = np.append([np.array([M_th[0], Mi_f1[0], Conv_R1, T_R1.max() , T_R1[-1]])], [np.array(omega_eq[0:5])], axis=0)
# Output = np.concatenate((Output,[omega_R1[0:5,-1]]), axis=0)
#
# Trend = np.append([np.array(T_R1)], [np.array(P_R1)] , axis=0)

###################################################################################
# STAMPA DEI RISULTATI

File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_R1", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(M_R1,File1)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File1.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File2 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\N_R1", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(N_R1,File2)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File2.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File3 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\SN", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(SN,File3)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File3.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File4 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\COR", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(COR,File4)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File4.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File5 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_th_MeOH", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(M_th_MeOH,File5)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File5.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File6 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\M_f1_MeOH", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(M_f1_MeOH,File6)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File6.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File7 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\Conv_R1", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(Conv_R1,File7)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File7.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File8 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\Conv_R1_eq", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(Conv_R1_eq,File8)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File8.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File9 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\T_R1_max", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(T_R1_max,File9)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File9.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File10 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\T_R1_end", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(T_R1_end,File10)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File10.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File11 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\omega_eq_MeOH", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(omega_eq_MeOH,File11)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File11.close()                                                                                                                                   # Chiude il file (necessario per salvare)

File12 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\2_SN_COR\10000_GHSV\omega_R1_MeOH", 'wb')                # Crea File
# File1 = open(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\input", 'rb')              # Legge File
pickle.dump(omega_R1_MeOH,File12)                                                                                                                        # Stampa i dati nel file
# data = pickle.load(File1)                                                                                                                     # Legge i dati dal file
File12.close()                                                                                                                                   # Chiude il file (necessario per salvare)

# np.savetxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",T_R1,delimiter=",")
# prova = np.loadtxt(r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\CASO BASE\Input.csv",delimiter=",")


###
# Valori di ingresso: Mass_Flow, Molar_Flow, Molar_Fraction, Mass_Fraction, SN, COR
# valori scalari: Eq_termodinamico_Prod, Eq_termo_Fraz, produzione, Fraz, Conv, T_max, T_end
# Trend: Temperatura, pressione,




################################################################
# Plotting
