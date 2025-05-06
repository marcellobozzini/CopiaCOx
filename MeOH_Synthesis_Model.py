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
import pandas as pd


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

def Separator(x, T, Ppa, F, zi):
    #x[0:6], y[6:12], alfa=x[12]

    Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
    Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
    omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])

    SRK_MIXL = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[0:6], only_l=True)
    try:
        f_iiL = SRK_MIXL.fugacities_l  # fugacity  for each comp. in mixture [Pa]
        Phi_iL = f_iiL / (Ppa * x[0:6])  # fugacity coefficients for each comp. in mixture [Pa]
    except:
        Phi_iL = np.array([0.006, 215, 3.3, 333, 0.0034, 45.097])
        #print("pausa")

    SRK_MIXG = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[6:12], only_g=True)
    try:
        f_iiG = SRK_MIXG.fugacities_g
        Phi_iG = f_iiG / (Ppa * x[
                                6:12])  # fugacity coefficients for each comp. in mixture [Pa]# fugacity  for each comp. in mixture [Pa]
    except:
        # Ppa = Ppa*0.5                  # Fattore per non cadere il miscela critica (tanto idrogeno alta pressione), correzione molto piccola
        # SRK_MIXG = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[6:12], only_g=True)
        # f_iiG = SRK_MIXG.fugacities_g
        # Phi_iG = f_iiG / (Ppa * x[6:12])
        # print("pausa")
        Phi_iG = np.array([0.673, 1.00, 0.869, 1.0498, 0.7189, 0.9446])

    V = x[12] * F
    L = F - V

    Equilibrium = np.zeros(6)
    Equation = np.zeros(6)
    for i in range(6):
        Equilibrium[i] = x[i] * Phi_iL[i] - x[i + 6] * Phi_iG[i]        # Equilibrio chimico per componente
        Equation[i] = F * zi[i] - L * x[i] - V * x[i + 6]       # Bilancio materiale per componente
        i = i + 1

    Ki = Phi_iL / Phi_iG
    Num = zi * (Ki - 1)
    Den = 1 + x[12] * (Ki - 1)
    Ratio = Num / Den
    RR = np.sum(Num / Den)

    return np.concatenate((Equilibrium, Equation, [RR]))

def ThermoEq(x,Fi,nu,P,Teq,R,Tcs,Pcs,omegas):

    # x = [lambda1, lambda2]

    Ppa = P * 1E5                                                                                   # Pressure [Pa]

    z = (Fi + np.sum(x*np.transpose(nu),1))/np.sum(Fi + np.sum(x*np.transpose(nu),1))                                   # Molar Fraction Eq. Condition

    A = np.array([-201860.000000000, -111408.000000000, -393437.687500000, 0, -241215.796875000, -77195.6328125000])
    B = np.array([125.416000366211, -89.5086593627930, -3.46147894859314, 0, 43.4085617065430, 87.7374801635742])
    C = np.array([2.03450005501509e-002, 9.74145019426942e-004, 1.02245097514242e-003, 0, 4.95832785964012e-003,
                  8.59465822577477e-003])

    DGof = A + B * Teq + C * Teq ** 2  # Molar Gibbs Free energy per component [kJ/kmol], DA HYSYS
    DGreact = np.sum(DGof * nu, 1)  # Gibbs free energy of reaction [kJ/kmol]]

    Keq = np.exp(-DGreact / R / Teq)  # Equilibrium constant at Teq

    try:
        SRK_MIXV = thermo.eos_mix.SRKMIX(T=np.abs(Teq), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=z)

        if SRK_MIXV.phase == "g":
            f_i = SRK_MIXV.fugacities_g*10**-5                                                 # fugacity for each comp. in mixture [Bar]
        else:
            f_i = SRK_MIXV.fugacities_l*10**-5                                                 # fugacity for each comp. in mixture [Bar]

        Keq2 = np.prod(f_i**nu,1)

    except:
        Keq2 = Keq

    Equation = Keq2 - Keq

    return Equation

def TubularReactor(z,y,Epsilon,Dp,Hp,m,Aint,MW,nu,R,DHreact,DynVis,K_gas,dTube,Nt,DHvap,TShell,RhoC,Tcs,Pcs,omegas):

    omega = y[0:6]
    T = y[6]
    mvap = y[7]
    P = y[8]

    # Aux. Calculations

    mi = m*omega                                           # Mass flowrate per tube per component [kg/h tube]
    ni = np.divide(mi,MW)                                  # Molar flowrate per tube per component [kmol/h tube]
    ntot = np.sum(ni)                                       # Molar flowrate per tube [kmol/h tube]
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

    VolFlow_R1 = m / RhoGas / 3600                                                    # Volumetric flow per tube [m3/s]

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

    rj = np.array([(kd1 * Pi[2] * Pi[3] - kr1 * Pi[0] * Pi[4] / Pi[3] ** 2) / (1 + k11 * Pi[4] / Pi[3] + k12 * Pi[3] ** (0.5) + k13 * Pi[4]) ** 3, (kd2 * Pi[2] - kr2 * Pi[1] * Pi[4] / Pi[3]) / (1 + k21 * Pi[4] / Pi[3] + k22 * Pi[3] ** 0.5 + k23 * Pi[4])]) * RhoC * (1-Epsilon)/1000 *3600

    ################################################################################
# Equations
    Reactor1 = Aint / m * MW[0] * np.sum(np.multiply(nu[:, 0], np.multiply(Eta, rj)))
    Reactor2 = Aint / m * MW[1] * np.sum(np.multiply(nu[:, 1], np.multiply(Eta, rj)))
    Reactor3 = Aint / m * MW[2] * np.sum(np.multiply(nu[:, 2], np.multiply(Eta, rj)))
    Reactor4 = Aint / m * MW[3] * np.sum(np.multiply(nu[:, 3], np.multiply(Eta, rj)))
    Reactor5 = Aint / m * MW[4] * np.sum(np.multiply(nu[:, 4], np.multiply(Eta, rj)))
    Reactor6 = Aint / m * MW[5] * np.sum(np.multiply(nu[:, 5], np.multiply(Eta, rj)))
    Reactor7 = (np.pi*dTube*U*(TShell-T)*3600+np.sum(np.multiply(-DHreact_T,np.multiply(Eta,rj)))*10**3*Aint)/m/Cpmix
    Reactor8 = (np.pi*dTube*U*(T-TShell)/DHvap*Nt)
    Reactor9 = (-(1.75+150*(1-Epsilon)/Re)*u**2*RhoGas/Dp*(1-Epsilon)/Epsilon**3)*10**(-5)

    return np.array([Reactor1, Reactor2, Reactor3, Reactor4, Reactor5, Reactor6, Reactor7, Reactor8, Reactor9])

def Synthesys(L1,M_in,omega_in,Nt,Tin_R1,Pin_R1,Epsilon, Dp, Hp, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs,
    omegas,Tolerance): #Input feed prima del ricircolo, output conversione e produttività, DOF lugnhezza del reattore

        M_R1 = M_in
        omegain_R1 = omega_in

        while Tolerance > 20:

            m_R1 = M_R1 / Nt

            zspan = np.array([0, L1])
            z = np.linspace(0, L1, 401)
            m_vap_0 = 0  # Steam generated
            y0_R1 = np.concatenate((omegain_R1, [Tin_R1], [m_vap_0], [Pin_R1]))

            sol = solve_ivp(TubularReactor, zspan, y0_R1, t_eval=z,method='LSODA',args=(Epsilon, Dp, Hp, m_R1, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, Nt, DHvap, TShell, RhoC, Tcs, Pcs,
            omegas))

            omega_R1 = np.zeros((6, 401))
            omega_R1 = sol.y[0:6]  # y[6] è il metano che rimane invariato
            T_R1 = sol.y[6] - 273.15
            mvap = sol.y[7]
            P_R1 = sol.y[8]

###################################################################################
# REACTOR OUTLET

            Mi_f1 = M_R1 * omega_R1[:, -1]  # Mass flowrate per component [kg/h]
            Ni_f1 = np.divide(Mi_f1, MW)  # Molar flowrate per component [kmol/h]
            Ntot_f1 = np.sum(Ni_f1)  # Molar flowrate [kmol/h]
            zi_f1 = Ni_f1 / Ntot_f1  # Inlet Molar fraction to separator
            MWmix_f1 = np.sum(np.multiply(zi_f1, MW))  # Mixture molecular weight

###################################################################################
# SEPARATOR (FLASH) GIVEN T AND P

            T_f1 = 40 + 273.15                          # Flash Temperature
            P_f1 = P_R1[-1] * 1E5                       # Flash Pressure [Pa]

            FirstGuess_f1 = np.array([0.78, 0.01, 0.05, 0.01, 0.16, 0.01, 0.01, 0.06, 0.16, 0.65, 0.01, 0.12, 0.5])

            root = fsolve(Separator, x0=FirstGuess_f1, args=(T_f1, P_f1, Ntot_f1, zi_f1))

            x_f1 = root[0:6]                            # Molar Fraction Liquid Phase
            y_f1 = root[6:12]                           # Molar Fraction Gas Phase
            alfa_f1 = root[12]

            V_f1 = alfa_f1 * Ntot_f1                    # Molar Flow Gas Phase  [kmol/h]
            L_f1 = Ntot_f1 - V_f1                       # Molar Flow Liquid Phase [kmol/h]

################################################################################
## Second Reactor

            Mi_R2_in = V_f1 * y_f1 * MW                 # Mass Flow per component [kg/h]
            M_R2 = np.sum(Mi_R2_in)                     # Mass Flow [kg/h]
            omegain_R2 = Mi_R2_in / M_R2                # Mass Fraction

            m_R2 = M_R2 / Nt  # Mass Flow per tube [kg/h]

            zspan = np.array([0, L1])
            z2 = np.linspace(0, L1, 401)
            m_vap_0 = 0  # Steam generated
            y0_R2 = np.concatenate((omegain_R2, [Tin_R1], [m_vap_0], [P_R1[-1]]))

            sol2 = solve_ivp(TubularReactor, zspan, y0_R2, t_eval=z2,method='LSODA', args=(
            Epsilon, Dp, Hp, m_R2, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, Nt, DHvap, TShell, RhoC, Tcs, Pcs,
            omegas))

            omega_R2 = np.zeros((6, 401))
            omega_R2 = sol2.y[0:6]  # y[6] è il metano che rimane invariato
            T_R2 = sol2.y[6] - 273.15
            mvap = sol2.y[7]
            P_R2 = sol2.y[8]

            Mi_f2 = M_R2 * omega_R2[:, -1]  # Mass flowrate per component [kg/h]
            Ni_f2 = np.divide(Mi_f2, MW)  # Molar flowrate per component [kmol/h]
            Ntot_f2 = np.sum(Ni_f2)  # Molar flowrate [kmol/h]
            zi_f2 = Ni_f2 / Ntot_f2  # Inlet Molar fraction to separator
            MWmix_f2 = np.sum(np.multiply(zi_f2, MW))  # Mixture molecular weight

################################################################################
## Second Separator

            P_f2 = P_R2[-1] * 1E5
            root = fsolve(Separator, x0=FirstGuess_f1, args=(T_f1, P_f2, Ntot_f2, zi_f2))

            x_f2 = root[0:6]                                            # Molar Fraction Liquid Phase
            y_f2 = root[6:12]                                           # Molar Fraction Gas Phase
            alfa_f2 = root[12]

            V_f2 = alfa_f2 * Ntot_f2                                    # Molar Flow Gas Phase [kmol/h]
            L_f2 = Ntot_f2 - V_f2                                       # Molar Flow Liquid Phase [kmol/h]

            ################################################################################
# RECYCLE

            SR = 0.05  # Split ratio
            F_Rec = V_f2 * (1 - SR) * y_f2 * MW  # Component mass flow to be recycled [kg/h]
            F_Purge = V_f2 * (SR) * y_f2 * MW  # Component mass flow to be purged

            # New iteration setting
            M_R1_i = M_in * omega_in + F_Rec  # Mass Flow per component [kg/h]

            if np.sum(M_R1_i) > 40000:

                return 0

            Tolerance = np.abs(M_R1 - np.sum(M_R1_i))

            M_R1 = np.sum(M_R1_i)  # Mass Flow [kg/s]
            omegain_R1 = M_R1_i / (M_R1)
            print(M_R1, 'e', Tolerance)

###############################################################################
# Post processing

        Product = L_f1*MW*x_f1 + L_f2*x_f2*MW                                   # Prodct mass flow rate per component [kg/h]

        # SNin[i] = (M_R1*omegain_R1[3]/MW[3]-M_R1*omegain_R1[2]/MW[2])/(M_R1*omegain_R1[1]/MW[1]+M_R1*omegain_R1[2]/MW[2])
        # CORin[i] = (M_R1*omegain_R1[2]/MW[2])/(M_R1*omegain_R1[1]/MW[1]+M_R1*omegain_R1[2]/MW[2])

        STY = Product[0]/MW[0]/((z[-1]+z2[-1])*Aint*Nt)                     # [Kmol meoh /h m3 reatt]
        Conv2 = (M_in*omega_in[1]/MW[1]+M_in*omega_in[2]/MW[2]-Product[1]/MW[1]-Product[2]/MW[2]-F_Purge[1]/MW[1]-F_Purge[2]/MW[2])/(M_in*omega_in[1]/MW[1]+M_in*omega_in[2]/MW[2])
        Conv = (M_in * omega_in[1] / MW[1] + M_in * omega_in[2] / MW[2] - Product[1] / MW[1] - Product[2] / MW[2] - F_Purge[1] / MW[1] - F_Purge[2] / MW[2]) / (M_in * omega_in[1] / MW[1] + M_in * omega_in[2] / MW[2])
        print(L1, 'e', Conv)
        return Conv

# Components  [MeOH, CO, CO2, H2, H2O, Me]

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
Length = 1.1                                                                               # Length of the reactor [m]

Epsilon = 0.387                                                                     # Void Fraction
RhoC = 1170                                                                         # Catalyst density [kg/m3]
Dp = 6e-3                                                                           # Catalyst particle diameter [m]
Hp = 4e-3                                                                           # Catalyst particle height [m]

DHvap = 1726.67e+3                                                                  # Mass heat of Vap. [J/kg]
Pshell = 40                                                                         # BW pressure
TShell = 250 + 273.15                                                             # Inlet Oil Temperature at first reactor [K]

# Input Streams Definition

N_in = 250                                                                         # Input Molar Flowrate [kmol/h]
SN_0 = 1.9                                                                              # Inlet Stoichiometric number
COR_0 = 0.01                                                                           # Inlet Carbon Oxide Ratio
# FirstGuess_in = np.array([0.2, 0.2, 0.6])
# root = fsolve(GetMolarFraction, x0=FirstGuess_in, args=(SN,COR))

# omega_in = np.array([0.00, root[0]*MW[1]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[1]*MW[2]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[2]*MW[3]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), 0.00, 0.00])                   # Inlet mass composition



#########################
#INIZIALIZZAZIONE ITERAZIONE

N_R1 = N_in
# omegain_R1 = omega_in

###########################

Tin_R1 = 250 + 273.15                                                                # Inlet Temperature [K]
Pin_R1 = 60                                                                        # Inlet Pressure [Bar]

# Thermodynamic Data

R = 8.314                                                                          # [kj/kmolK]
DH0f = np.array([-200.66, -110.525, -393.509, 0, -241.818, 1])                     # Enthalpy of formation             [kj/mol]

################################################################################
# AUXILIARY CALCULATIONS

Aint = numpy.pi*dTube**2/4                                                          # Tube section [m2]

# m_R1 = M_R1/Nt                                                                      # Mass Flowrate per tube [kg/h tube]

K_gas = 0.13455                                                                # Thermal Conductivity [w/mK]
DynVis_R1 = 1.84e-5                                                                 # Dynamic Viscosity (Average condition) [Kg/ms]

DHreact = np.sum(np.multiply(nu,DH0f),axis=1).transpose()*10**3                     # Enthalpy of reaction              [kj/kmol]

###############################################################################
# Loop per volume del primo reattore

StepSN = 1
StepCOR = 23

SN = np.zeros((StepSN))
COR = np.zeros((StepCOR))
M_in = np.zeros((StepSN,StepCOR))
Lmin = np.zeros((StepSN,StepCOR))
Conv = np.zeros((StepSN,StepCOR))
# L = np.zeros((StepV))
# STY = np.zeros((StepV))
# Conv = np.zeros((StepV))
# SNin = np.zeros((StepV))
# CORin = np.zeros((StepV))

for i in range(StepSN):

    SN[i] = SN_0 + 0.2 * i

    for j in range(StepCOR):
                                                                                   # Inlet Stoichiometric number
        COR[j] = COR_0 + 0.045*j

        print(SN[i], 'e', COR[j])

        if i > 0 and j > 0:
            FirstGuess_in = np.array([root[0], root[1], root[2]])
        else:
            FirstGuess_in = np.array([0.24, 0.21, 0.65])

        root = fsolve(GetMolarFraction, x0=FirstGuess_in, args=(SN[i],COR[j]))

        MWmix_R1 = root[0] * MW[1] + root[1] * MW[2] + root[2] * MW[3]                                   # Mixture molecular weight
        M_in[i,j] = N_R1 * MWmix_R1

        omega_in = np.array([0.00, root[0]*MW[1]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[1]*MW[2]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[2]*MW[3]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), 0.00, 0.00])                   # Inlet mass composition

        Tolerance = 1000

        x_max = 10
        target = 0.90

        if i == 0 and j == 0:  # Warm Start from previous solution
            Lmini = Length
        else:
            try:
                Lmini = Lmin[i, j - 1] - 0.2
            except:
                Lmini = Lmin[i - 1, j]

        for k in range(101):

            Conv[i,j] = Synthesys(Lmini, M_in[i, j], omega_in, Nt, Tin_R1, Pin_R1, Epsilon, Dp, Hp, Aint, MW, nu, R,DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs, omegas, Tolerance)

            if Conv[i,j] > 0.9:

                if j>0 and k==0:

                    if Conv[i, j] > Conv[i, j - 1]:
                        Lmini = Lmini - 0.2

                    else:
                        Lmin[i, j] = Lmini
                        break

                else:

                    Lmin[i, j] = Lmini
                    break

            if Conv[i,j] == 0:
                Lmin[i,j] = 0
                break

            Lmini = Lmini + 0.1

            if Lmini > 10:
                Lmin[i,j] = Lmini
                break

        #print('SN pari a', SN[i], '\n','COR pari a', COR[j], '\n','Lmin pari a', Lmin[i,j], '\n','Conv pari a', Conv[i,j], '\n')



############################################################
# First reactor


df_SN = pd.DataFrame(SN)
df_COR = pd.DataFrame(COR)
df_Lmin = pd.DataFrame(Lmin)
df_Conv = pd.DataFrame(Conv)
df_Min = pd.DataFrame(M_in)

save_path = r"C:\Users\mbozzini\OneDrive - Politecnico di Milano\Desktop\PhD\Articoli\2024_01_Articolo1\Trend Emanuele\L1L2min vs SN_COR\ConvMin\matrici.xlsx"

with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
    df_Min.to_excel(writer, sheet_name='M_in', index=False, header=False)
    df_SN.to_excel(writer, sheet_name='SN', index=False, header=False)
    df_COR.to_excel(writer, sheet_name='COR', index=False, header=False)
    df_Lmin.to_excel(writer, sheet_name='Lmin', index=False, header=False)
    df_Conv.to_excel(writer, sheet_name='Conv', index=False, header=False)

# print(M_R1)
#
#
# target = 0.90
# tol = 0.001
# x_max = 10
# # constraints = [{'type': 'ineq','fun': lambda L1: Synthesys(L1,M_in[i,j],omega_in,Nt,Tin_R1,Pin_R1,Epsilon, Dp, Hp, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs,omegas,Tolerance) - (target - tol)},     # f(x) >= target - tol
# #                 {'type': 'ineq','fun': lambda L1: (target + tol) - Synthesys(L1,M_in[i,j],omega_in,Nt,Tin_R1,Pin_R1,Epsilon, Dp, Hp, Aint, MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs,omegas,Tolerance)},
# #                {'type': 'ineq', 'fun': lambda x: x_max - x},]                           # f(x) <= target + tol
#
# constraints = [
#     {'type': 'ineq',
#      'fun': lambda L1: Synthesys(L1, M_in[i, j], omega_in, Nt, Tin_R1, Pin_R1, Epsilon, Dp, Hp, Aint, MW, nu, R,
#                                  DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs, omegas, Tolerance) - (
#                                    target - tol)},  # f(x) >= 0.799
#     {'type': 'ineq',
#      'fun': lambda L1: (target + tol) - Synthesys(L1, M_in[i, j], omega_in, Nt, Tin_R1, Pin_R1, Epsilon, Dp, Hp, Aint,
#                                                   MW, nu, R, DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs,
#                                                   Pcs, omegas, Tolerance)},  # f(x) <= 0.801
#     {'type': 'ineq', 'fun': lambda L1: x_max - L1},  # L1 <= 20
# ]
# if i == 0 and j == 0:
#     x0 = Length
# else:
#     try:
#         x0 = Lmin[i, j - 1]
#     except:
#         x0 = Lmin[i - 1, j]
#
# Minimizz = minimize(lambda L1: L1, x0, constraints=constraints, method='SLSQP',
#                     options={'ftol': 1e-3, 'eps': 0.01, 'maxiter': 30})
#
# if Minimizz.success:
#     Lmin[i, j] = Minimizz.x[0]
#     Conv[i, j] = Synthesys(Lmin[i, j], M_in[i, j], omega_in, Nt, Tin_R1, Pin_R1, Epsilon, Dp, Hp, Aint, MW, nu, R,
#                            DHreact, DynVis_R1, K_gas, dTube, DHvap, TShell, RhoC, Tcs, Pcs, omegas, Tolerance)
# else:
#     Lmin[i, j] = 21
#     Conv[i, j] = 0