# This is a sample Python script.
import numpy
#  QUESTO CODICE CONTIENE MODELLO COMPLETO DI 1 REATTORE METANOLO CON RICIRCOLO CON RAFFREDDAMENTO A BW
#  CINETICA Vanden Bussche–Froment (VBF), EOS: SRK

import matplotlib as mpl
import matplotlib.pyplot as plt
import numpy as np
from scipy.integrate import solve_ivp
from scipy.optimize import fsolve
import os
import win32com.client as win32
import thermo


def Separator(x,T,Ppa,F,zi):

    #x[0:6], y[6:12], L=x[12], V=x[13]

    Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
    Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
    omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])

    SRK_MIXL = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[0:6], only_l=True)
    f_iiL = SRK_MIXL.fugacities_l                       # fugacity  for each comp. in mixture [Pa]
    Phi_iL = f_iiL/(Ppa*x[0:6])                         # fugacity coefficients for each comp. in mixture [Pa]

    SRK_MIXG = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[6:12], only_g=True)
    f_iiG = SRK_MIXG.fugacities_g                       # fugacity  for each comp. in mixture [Pa]
    Phi_iG = f_iiG/(Ppa*x[6:12])                        # fugacity coefficients for each comp. in mixture [Pa]

    Equilibrium = np.zeros(6)
    Equation = np.zeros(6)
    for i in range(6):
        Equilibrium[i] = x[i]*Phi_iL[i]-x[i+6]*Phi_iG[i]                # Equilibrio chimico per componente
        Equation[i] = F*zi[i]-x[12]*x[i]-x[13]*x[i+6]                   # Bilancio materiale per componente
        i=i+1

    Stoichio1 = x[0]+x[1]+x[2]+x[3]+x[4]+x[5]-1                         # Stoichiometrica Fase Liquida
    Stoichio2 = x[6]+x[7]+x[8]+x[9]+x[10]+x[11]-1                       # Stoichiometrica Fase Vapore

    return np.concatenate((Equilibrium, Equation, [Stoichio1], [Stoichio2]))

def TubularReactor(z,y,Re,Epsilon,RhoGas,Dp,u,m,Aint,MW,nu,R,DHreact,Cpmix,dTube,U,m_oil,Cpl,Nt,RhoC):

    omega = y[0:6]
    T = y[6]
    TShell = y[7]
    P = y[8]

    # Aux. Calculations

    mi = m*omega                                           # Mass flowrate per tube per component [kg/s tube]
    ni = np.divide(mi,MW)                                  # Molar flowrate per tube per component [kmol/s tube]
    ntot = np.sum(ni)                                       # Molar flowrate per tube [kmol/s tube]
    yi = ni/ntot                                            # Molar fraction

    MWmix = np.sum(np.multiply(yi,MW))                      # Mixture molecular weight

    Pi = P*yi                                               # Partial Pressure
    Ppa = P*1E5                                             # Pressure [Pa]

    Eta = 1                                                 # Efficiency of reaction


##################################################################
# Kinetic Costant and Rate of reaction

    kd1 = 6.16e+3 * np.exp(+36696 / R / T)
    kr1 = 2.4e+14 * np.exp(-21999 / R / T)
    k11 = 3453.6
    k12 = 0.499 * np.exp(+17197 / R / T)
    k13 = 6.62e-11 * np.exp(+1.2412e+5 / R / T)

    kd2 = 7.02e+13 * np.exp(-94765 / R / T)
    kr2 = 6.57e+11 * np.exp(-55080 / R / T)
    k21 = 3453.6
    k22 = 0.499 * np.exp(+17197 / R / T)
    k23 = 6.62e-11 * np.exp(+1.2412e+5 / R / T)

    rj = np.array([(kd1*Pi[2]*Pi[3]-kr1*Pi[0]*Pi[4]/Pi[3]**2)/(1+k11*Pi[4]/Pi[3]+k12*Pi[3]**(0.5)+k13*Pi[4])**3 , (kd2 * Pi[2] - kr2 * Pi[1] * Pi[4] / Pi[3]) / (1 + k21 * Pi[4] / Pi[3] + k22 * Pi[3] ** 0.5 + k23 * Pi[4]) ]) /3600

################################################################################
# Equations
    Reactor1 = Epsilon * Aint / m * MW[0] * np.sum(np.multiply(nu[:, 0], np.multiply(Eta, rj)))
    Reactor2 = Epsilon * Aint / m * MW[1] * np.sum(np.multiply(nu[:, 1], np.multiply(Eta, rj)))
    Reactor3 = Epsilon * Aint / m * MW[2] * np.sum(np.multiply(nu[:, 2], np.multiply(Eta, rj)))
    Reactor4 = Epsilon * Aint / m * MW[3] * np.sum(np.multiply(nu[:, 3], np.multiply(Eta, rj)))
    Reactor5 = Epsilon * Aint / m * MW[4] * np.sum(np.multiply(nu[:, 4], np.multiply(Eta, rj)))
    Reactor6 = Epsilon * Aint / m * MW[5] * np.sum(np.multiply(nu[:, 5], np.multiply(Eta, rj)))
    Reactor7 = (np.pi*dTube*U*(TShell-T)+np.sum(np.multiply(-DHreact,np.multiply(Eta,rj)))*10**3*Aint*Epsilon)/m/Cpmix
    Reactor8 = (U*np.pi*dTube/Cpl/m_oil*(T-TShell)*Nt)
    Reactor9 = (-(1.75+150*(1-Epsilon)/Re)*u**2*RhoGas/Dp*(1-Epsilon)/Epsilon**3)*10**(-5)

    return np.array([Reactor1, Reactor2, Reactor3, Reactor4, Reactor5, Reactor6, Reactor7, Reactor8, Reactor9])

# Components  [MeOH, CO, CO2, H2, H2O, Me]
####
################################################################################
# INPUT DATA FIRST REACTOR

nu = np.array([[1, 0, -1, -3, 1, 0],
            [0, 1, -1, -1, 1, 0]])  # CO2toMeOH ; WGS
MW = np.array([32.04, 28.01, 44.01, 2.016, 18.01528, 16.04])                    # Molecular Molar weight       [kg/kmol]
Cp = np.array([37, 29, 41, 28, 35, 42])                                         # Specific heat for each component (AVG temperature) [kj/kgK]

# Reactor Design

Nt = 76                                                                             # Number of tubes
dTube = 4.496e-2                                                                    # Tube diameter [m], 1.5in
Length = 5                                                                               # Length of the reactor [m]

Epsilon = 0.387                                                                     # Void Fraction
RhoC = 1170                                                                         # Catalyst density [kg/m3]
Dp = 6e-3                                                                           # Catalyst particle diameter [m]

U = 100                                                                             # Overall heat transfer coefficient [W/m2K]  # Water mass flow   [kg/s]ml = 30000/3600
m_oil = 30000 / 3600                                                                    # Mass Flow Oil [kg/s]      SE NON VOGLIO STIMARLO DALLE DIMENSIONI DELLO SHELL
Cpl = 2.15e+3                                                                       # j/kgK
TShellin = 210+273.15                                                               # Inlet Oil Temperature at first reactor [K]

# Input Streams

M_in = 795.5/3600                                                                   # Input Mass Flowrate [kg/s]
omega_in = np.array([0.00, 0.4705, 0.3895, 0.1131, 0.01, 0.0169])              # Inlet mass composition

M_R1 = M_in                                                                        # Inizializzazione (Prima iterazione)
omegain_R1 = omega_in                                                              # Inizializzazione (Prima iterazione)

RhoGas_R1 = 17.5                                                                   # Gas density (Average condition) [kg/m3]
DynVis_R1 = 1.88e-5                                                                # Dynamic Viscosity (Average condition) [Kg/ms]
Cpmix_R1 = 2767.213                                                                # Specific heat capacity [j/kgK]

Tin_R1 = 250+273.15                                                                # Inlet Temperature [K]
Pin_R1 = 61                                                                        # Inlet Pressure [Bar]

# Thermodynamic Data

R = 8.314                                                                          # [kj/kmolK]
DG0f = np.array([-161.96, -137.69, -394.359, 0, -228.572, 1])                      # Gibbs energy of formation at 298K [kj/kmol]
DH0f = np.array([-200.66, -110.525, -393.509, 0, -241.818, 1])                     # Enthalpy of formation             [kj/mol]

################################################################################
# AUXILIARY CALCULATIONS

Aint = numpy.pi*dTube**2/4                                                          # Tube section [m2]

m_R1 = M_R1/Nt                                                                      # Mass Flowrate per tube [kg/s tube]
VolFlow_R1 = m_R1/RhoGas_R1                                                         # Volumetric flow per tube [m3/s]
Visc_R1 = DynVis_R1/RhoGas_R1                                                       # Kinematic viscosity (Average condition) [m2/s]

u_R1 = VolFlow_R1/(Aint*Epsilon)                                                    # Gas velocity in the tube [m/s]            (BASSA)
Re_R1 = RhoGas_R1*u_R1*dTube/DynVis_R1                                              # Reynolds number []

DGreact = np.sum(np.multiply(nu,DG0f),axis=1).transpose()                           # Gibbs free energy of reaction at 298K  [kj/kmol]
DHreact = np.sum(np.multiply(nu,DH0f),axis=1).transpose()*10**3                     # Enthalpy of reaction              [kj/kmol]

################################################################################
# SOLVER FIRST REACTOR

tolerance = 1

while tolerance > 0.001:

    m_R1 = M_R1 / Nt
    VolFlow_R1 = m_R1 / RhoGas_R1
    u_R1 = VolFlow_R1 / (Aint * Epsilon)
    Re_R1 = RhoGas_R1 * u_R1 * dTube / DynVis_R1

    zspan = np.array([0,Length])
    z = np.linspace(0,Length,401)
    y0_R1 = np.concatenate((omegain_R1, [Tin_R1], [TShellin], [Pin_R1] ))

    sol = solve_ivp(TubularReactor, zspan, y0_R1, t_eval=z, args=(Re_R1,Epsilon,RhoGas_R1,Dp,u_R1,m_R1,Aint,MW,nu,R,DHreact,Cpmix_R1,dTube,U,m_oil,Cpl,Nt,RhoC))

    omega_R1 = np.zeros( (6,401) )
    omega_R1 = sol.y[0:6]                              # y[6] è il metano che rimane invariato
    T_R1 = sol.y[6] - 273.15
    TShell_R1 = sol.y[7] - 273.15
    P_R1 = sol.y[8]

    TShellin_R2 = TShell_R1[-1] + 273.15

    ################################################################################
    # SEPARATOR (FLASH) GIVEN T AND P

    Mi_f1 = M_R1 * omega_R1[:,-1]                                       # Mass flowrate per tube per component [kg/s tube]
    Ni_f1 = np.divide(Mi_f1, MW)                                        # Molar flowrate per tube per component [kmol/s tube]
    Ntot_f1 = np.sum(Ni_f1)                                             # Molar flowrate per tube [kmol/s tube]
    zi_f1 = Ni_f1 / Ntot_f1                                             # Inlet Molar fraction to separator
    MWmix_f1 = np.sum(np.multiply(zi_f1,MW))                            # Mixture molecular weight
    F_f1 = M_R1/MWmix_f1                                                # Inlet Molar flowrate [kmol/s]

    T_f1 = 45+273.15                                                    # Flash Temperature [K]
    P_f1 = P_R1[-1]*1E5                                                 # Flash Pressure [Pa]

    FirstGuess_f1 = np.array([0.78, 0.01, 0.05, 0.01, 0.16, 0.01,       0.01, 0.06, 0.16, 0.65, 0.01, 0.12,      15,    120])

    root = fsolve(Separator, x0=FirstGuess_f1, args=(T_f1,P_f1,F_f1,zi_f1))

    x_f1 = root[0:6]                                                    # Molar Fraction Liquid Phase
    y_f1 = root[6:12]                                                   # Molar Fraction Gas Phase
    L_f1 = root[12]                                                     # Molar Flow Liquid Phase [kmol/s]
    V_f1 = root[13]                                                     # Molar Flow Gas Phase [kmol/s]

    ################################################################################
    # RECYCLE
    SR = 0.05                                                                       # Split Ratio (to vent)
    F_Rec = V_f1*(1-SR)*y_f1*MW                                                     # Component Mass Flow to be recycled [kg/s]

    # New iteration setting
    M_R1_i = M_in*omega_in+F_Rec                                                    # Component Mass Flow of feed + Recycle

    tolerance = np.abs(M_R1 - np.sum(M_R1_i))                                       # Tolleranza per iterazione

    M_R1 = np.sum(M_R1_i)                                                           # Mass Flow to R1
    omegain_R1 = M_R1_i/M_R1                                                        # Mass fraction to R1

################################################################
# POST CALCULATION

# PRODUCTION





################################################################
# Plotting
