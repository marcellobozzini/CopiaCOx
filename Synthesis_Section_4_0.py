# This is a sample Python script.
import numpy
#  QUESTO CODICE CONTIENE MODELLO COMPLETO DI 2 REATTORE METANOLO IN SERIE CON RAFFREDDAMENTO A OLIO IN SERIE (ES. MULTITUBULAR_cubotti)
#  CONTIENE 3 CINETICHE : Vanden Bussche–Froment (VBF) AND Graaf (or-GR) and refitted Graaf (ref-GR)
#  Separazione intermedia eseguita con Aspen HYSYS

import matplotlib as mpl
import matplotlib.pyplot as plt
import numpy as np
from scipy.integrate import solve_ivp
from scipy.optimize import fsolve
import os
import win32com.client as win32
import thermo

def SeparatorVolume(L_f1, x_f1, V_f1, y_f1, MW, Ppa, T):

    Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
    Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
    omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])
    rho = np.array([768.5, 63.5, 143, 4.473, 994, 39.61])

    MWmix_L1 = np.sum(np.multiply(x_f1, MW))
    MWmix_V1 = np.sum(np.multiply(y_f1, MW))

    omega_f1_L = MW * x_f1 / (np.sum(MW * x_f1))                                                                            # Liquid mass fraction

    SRK_MIXL = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x_f1, only_l=True)
    rho_L = np.sum(omega_f1_L*rho)                                                                                          # Liquid mass density [kg/m3]
    v_L = rho_L*1000/MWmix_L1                                                                                               # Liquid molar density [mol/m3]
    # v_L = SRK_MIXL.rho_l
    # rho_L = v_L/1000*MWmix_L1

    SRK_MIXV = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=y_f1, only_g=True)
    v_V = SRK_MIXV.rho_g                                                                                                    # Gas molar density [mol/m3]
    rho_V = v_V / 1000 * MWmix_V1                                                                                           # Gas mass density [kg/m3]

    V_v = V_f1/(v_V/1000)                                                                                                   # Gas volumetric flowrate [m3/s]
    u_t = 0.07*((rho_L-rho_V)/rho_V)**(0.5)                                                                                 # Settling velocity [m/s]
    d_v = (4*V_v/np.pi/(0.15*u_t))**0.5                                                                                     # Vessel diameter, no demister [m]
    A_sec = np.pi*d_v**2/4

    V_L = L_f1/(v_L/1000)                                                                                                   # Liquid volumetric flowrate [m3/s]
    Holdup = V_L * 600                                                                                                      # Liquid hold up (10 minutes)

    H_l = Holdup/A_sec

    H_total = H_l+0.6+1
    Volume = A_sec*H_total

    return(Volume)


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

def TubularReactor(z,y,Re,Epsilon,RhoGas,Dp,u,m,Aint,MW,nu,R,DHreact,Cpmix,dTube,U,m_oil,Cpl,Nt,Kinetic,RhoC):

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

    if Kinetic == '2' or Kinetic == '3':

#################################################################
# EOS SRK [MeOH, CO, CO2, H2, H2O, Me]
        Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
        Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
        omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])
        SRK_MIX = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=np.abs(yi))

        if SRK_MIX.phase == "l":
            fii = SRK_MIX.fugacities_l                      # fugacity coefficients for each comp. in mixture [Pa]
        else:
            fii = SRK_MIX.fugacities_g

        fi = fii * 1E-5

##################################################################
# Kinetic Costant and Rate of reaction

    match Kinetic:

        case '1': #VBF do not depend on catalyst density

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

        case '2':                       # or-gr

            kd1 = 7.68e-2 * np.exp(-25800 / R / T)
            kr1 = 3.01e+9 * np.exp(-84500 / R / T)

            kd2 = 6.80e+5 * np.exp(-91200 / R / T)
            kr2 = 6.36e+3 * np.exp(-51500 / R / T)

            kd3 = 1.06e+3 * np.exp(-66200 / R / T)
            kr3 = 4.41e+15 * np.exp(-165000 / R / T)

            KCO = 2.16e-5 * np.exp(46800 / R / T)
            KCO2 = 7.05e-7 * np.exp(61700 / R / T)
            Kads = 6.37e-9 * np.exp(84000 / R / T)

            DEN = (1 + KCO * fi[1] + KCO2 * fi[2] * fi[3] ** 0.5 + Kads * fi[2] * fi[4])

            rj = np.array([(kd1 * fi[2] * fi[3] ** 1.5 - kr1 * fi[0] * fi[4] / fi[3] ** 1.5) / DEN,
                           (kd2 * fi[2] * fi[3] - kr2 * fi[4] * fi[1]) / DEN,
                           (kd3 * fi[2] * fi[3] ** 1.5 - kr3 * fi[0] * fi[3] ** -0.5) / DEN]) * RhoC * (
                         1 - Epsilon) / Epsilon / 1000

        case '3':                        # BIS

            kd1 = 1.42e-2 * np.exp(-30700 / R / T)
            kr1 = 2.95e+4 * np.exp(-28000 / R / T)

            kd2 = 6.53e+10 * np.exp(-134920 / R / T)
            kr2 = 3.26e+3 * np.exp(-33600 / R / T)

            kd3 = 0.184 * np.exp(-30135 / R / T)
            kr3 = 1.44e+17 * np.exp(-190000 / R / T)

            KCO2 = 1.54e-3 * np.exp(14900 / R / T)
            KCO = 8.21e-9 * np.exp(76600 / R / T)
            Kads = 3.82e-9 * np.exp(97400 / R / T)

            DEN = (1 + KCO * fi[1] + KCO2 * fi[2] * fi[3] ** 0.5 + Kads * fi[2] * fi[4])

            rj = np.array([(kd1 * fi[2] * fi[3] ** 1.5 - kr1 * fi[0] * fi[4] / fi[3] ** 1.5) / DEN,
                           (kd2 * fi[2] * fi[3] - kr2 * fi[4] * fi[1]) / DEN,
                           (kd3 * fi[2] * fi[3] ** 1.5 - kr3 * fi[0] * fi[3] ** -0.5) / DEN]) * RhoC * (
                             1 - Epsilon) / Epsilon / 1000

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

################################################################################
# KINETIC CHOICE
Kinetic = input('ENTER PREFERRED KINETIC PACKAGE \nAvailable Input: "VBF" = 1 ; "or-GR" = 2 ; "ref-GR" = 3 \nAnswer:   ')

match Kinetic:

    case '1':
        nu = np.array([[1, 0, -1, -3, 1, 0],
            [0, 1, -1, -1, 1, 0]])  # CO2toMeOH ; WGS

    case '2':
        nu = np.array([[1, 0, -1, -3, 1, 0],
            [0, 1, -1, -1, 1, 0],
            [1, -1, 0, -2, 0, 0]])  # CO2toMeOH ; WGS ; COtoMeOH

    case '3':
        nu = np.array([[1, 0, -1, -3, 1, 0],
            [0, 1, -1, -1, 1, 0],
            [1, -1, 0, -2, 0, 0]])  # CO2toMeOH ; WGS ; COtoMeOH

################################################################################
# INPUT DATA FIRST REACTOR


MW = np.array([32.04, 28.01, 44.01, 2.016, 18.01528, 16.04])                        # Molecular Molar weight       [kg/kmol]
Cp = np.array([1.81, 1.06, 0.99, 14.32, 1.95, 2.79])                                # Vap. specific heat capacity for each component (200 C) [kj/kgK]
NBP = np.array([64.65, 0, 0, 0, 100, 0])                                            # Normal boiling point [°C]
DH_cond_NBP = np.array([35.14, 0, 0, 0, 39.5, 0])                                   # Heat of Vaporization [kj/mol]
Cp_L = np.array([35.14, 0, 0, 0, 39.5, 0])                                          # Liq. specific heat capacity [kj/kmolK]

Step = 121
Nt0 = 28
KPI_1 = np.zeros(Step)
Opex = np.zeros(Step)
MeOH_tot = np.zeros(Step)
Revenues = np.zeros(Step)
KPI_2 = np.zeros(Step)
KPI_3 = np.zeros(Step)
Cp_tot_Act = np.zeros(Step)
STD_R1 = np.zeros(Step)
R_Volume = np.zeros(Step)
Cat_volume = np.zeros(Step)
GHSV = np.zeros(Step)
SN = np.zeros(Step)
Conversion = np.zeros(Step)
Conversion2 = np.zeros(Step)

for i in range(Step):

    Nt = Nt0+i/2

    print(Nt)

    # Reactor Design

    # Nt = 76                                                                             # Number of tubes
    dTube = 4.496e-2                                                                    # Tube diameter [m], 1.5in
    Length = 5                                                                               # Length of the reactor [m]

    Epsilon = 0.387                                                                     # Void Fraction
    RhoC = 1170                                                                         # Catalyst density [kg/m3]
    Dp = 6e-3                                                                           # Catalyst particle diameter [m]

    U = 100                                                                             # Overall heat transfer coefficient [W/m2K]  # Water mass flow   [kg/s]ml = 30000/3600
    m_oil = 3000000/3600                                                                    # Mass Flow Oil [kg/s]      SE NON VOGLIO STIMARLO DALLE DIMENSIONI DELLO SHELL
    Cp_oil = 2.15e+3                                                                       # j/kgK
    TShellin = 210+273.15                                                               # Inlet Oil Temperature at first reactor [K]

    # Input Streams

    M_in = 726.3/3600                                                                   # Input Mass Flowrate [kg/s]
    omega_in = np.array([0.00, 0.4662, 0.391, 0.1131, 0.0089, 0.0208])                   # Inlet mass composition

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

    # Shell side design

    # d_r = 0.620                                                         # Reactor diameter from draw.io [m]
    #
    # A_Tube = Aint*Nt                                                    # Tube side area [m2]
    # ul = 0.3                                                            # Velocity of the coolant [m/s]
    # A_tot = np.pi*d_r**2/4                                              # Total area of the reactor [m2]
    # A_shell = A_tot - A_Tube                                            # Shell area [m2]
    # V_oil = A_shell*ul*1000                                             # Volumetric Flow Oil [l/s]
    # Rho_Oil = 0.9                                                       # Oil Density [kg/dm3] [kg/l]
    # m_oil = V_oil * Rho_Oil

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

        sol = solve_ivp(TubularReactor, zspan, y0_R1, t_eval=z, args=(Re_R1, Epsilon, RhoGas_R1, Dp, u_R1, m_R1, Aint, MW, nu, R, DHreact, Cpmix_R1, dTube, U, m_oil, Cp_oil, Nt, Kinetic, RhoC))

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

        MWmix_L1 = np.sum(np.multiply(x_f1,MW))                             # Liquid mixture molecular weight
        M_L1 = L_f1*MWmix_L1                                                # Liquid mass flow [kg/s]
        omega_L1 = MW*x_f1/(np.sum(MW*x_f1))                                # Liquid mixture mass fraction

        ################################################################################
        # AUXILIARY CALCULATIONS SECOND REACTOR

        MWmix_R2 = np.sum(np.multiply(y_f1,MW))                                             # Mixture molecular weight
        M_R2 = V_f1*MWmix_R2                                                                # Mass Flow Gas Phase
        omegain_R2 = MW*y_f1/(np.sum(MW*y_f1))                                              # Inlet Mass Fraction Second Reactor

        RhoGas_R2 = 18.5                                                                    # Gas density (Average condition) [kg/m3]
        DynVis_R2 = 1.78e-5                                                                 # Dynamic Viscosity (Average condition) [Kg/ms]
        Cpmix_R2 = 2810                                                                     # Specific heat capacity [j/kgK]

        Tin_R2 = 250+273.15                                                                 # Inlet Temperature [K]
        Pin_R2 = 64.8                                                                       # Inlet Pressure [Bar]

        m_R2 = M_R2/Nt                                                                      # Mass Flowrate per tube [kg/s tube]
        VolFlow_R2 = m_R2/RhoGas_R2                                                         # Volumetric flow per tube [m3/s]
        Visc_R2 = DynVis_R2/RhoGas_R2                                                       # Kinematic viscosity (Average condition) [m2/s]

        u_R2 = VolFlow_R2/(Aint*Epsilon)                                                    # Gas velocity in the tube [m/s]            (BASSA)
        Re_R2 = RhoGas_R2*u_R2*dTube/DynVis_R2                                              # Reynolds number []

        ################################################################################
        # SOLVER SECOND REACTOR
        y0_R2 = np.concatenate((omegain_R2, [Tin_R2], [TShellin_R2], [Pin_R2]))

        sol2 = solve_ivp(TubularReactor, zspan, y0_R2, t_eval=z, args=(Re_R2, Epsilon, RhoGas_R2, Dp, u_R2, m_R2, Aint, MW, nu, R, DHreact, Cpmix_R2, dTube, U, m_oil, Cp_oil, Nt, Kinetic, RhoC))

        omega_R2 = np.zeros( (6,401) )
        omega_R2 = sol2.y[0:6]
        T_R2 = sol2.y[6] - 273.15
        TShell_R2 = sol2.y[7] - 273.15
        P_R2 = sol2.y[8]

        ################################################################################
        # SECOND SEPARATOR (FLASH) GIVEN T AND P
        Mi_f2 = M_R2 * omega_R2[:,-1]                                                   # Mass flowrate per tube per component [kg/s tube]
        Ni_f2 = np.divide(Mi_f2, MW)                                                    # Molar flowrate per tube per component [kmol/s tube]
        Ntot_f2 = np.sum(Ni_f2)                                                         # Molar flowrate per tube [kmol/s tube]
        zi_f2 = Ni_f2 / Ntot_f2                                                         # Inlet Molar fraction to separator
        MWmix_f2 = np.sum(np.multiply(zi_f2,MW))                                        # Mixture molecular weight
        F_f2 = M_R2/MWmix_f2                                                            # Inlet Molar flowrate [kmol/s]

        T_f2 = 45+273.15                                                                # Flash Temperature [K]
        P_f2 = P_R2[-1]*1E5                                                             # Flash Pressure [Pa]

        FirstGuess_f2 = np.array([0.78, 0.01, 0.05, 0.01, 0.16, 0.01,       0.01, 0.06, 0.16, 0.65, 0.01, 0.12,      15,    120])                  # Potrei aggiornarle

        root2 = fsolve(Separator, x0=FirstGuess_f2, args=(T_f2,P_f2,F_f2,zi_f2))

        x_f2 = root2[0:6]                                                               # Molar Fraction Liquid Phase
        y_f2 = root2[6:12]                                                              # Molar Fraction Gas Phase
        L_f2 = root2[12]                                                                # Molar Flow Liquid Phase [kmol/s]
        V_f2 = root2[13]                                                                # Molar Flow Gas Phase [kmol/s]

        MWmix_R3 = np.sum(np.multiply(y_f2,MW))                                         # Mixture molecular weight
        M_R3 = V_f2*MWmix_R3                                                            # Mass Flow Gas Phase
        omegain_R3 = MW*y_f2/(np.sum(MW*y_f2))

        ################################################################################
        # RECYCLE

        SR = 0.05                                                                       # Split Ratio (to vent)
        F_Rec = V_f2*(1-SR)*y_f2*MW                                                     # Component Mass Flow to be recycled [kg/s]

        # New iteration setting
        M_R1_i = M_in*omega_in+F_Rec                                                    # Component Mass Flow of feed + Recycle

        tolerance = np.abs(M_R1 - np.sum(M_R1_i))                                       # Tolleranza per iterazione

        M_R1 = np.sum(M_R1_i)                                                           # Mass Flow to R1 [kg/s]
        omegain_R1_New = M_R1_i/M_R1
        omegain_R1 = M_R1_i/M_R1                                                        # Mass fraction to R1


    N_R1_i = M_R1_i/MW
    N_R1 = np.sum(N_R1_i)*3600                                                          # Molar flow [kmol/h]
    STD_R1[i] = N_R1*23.63                                                              # STD volumetric flow [STD m3/h]

    x_R1 = N_R1_i/(N_R1/3600)                                                           # Molar fraction to first reactor
    SN[i] = (x_R1[3]-x_R1[2])/(x_R1[1]+x_R1[2])

    Conversion[i] = (N_R1_i[1]-L_f1*x_f1[1]-L_f2*x_f2[1]-V_f2*y_f2[1]+N_R1_i[2]-L_f1*x_f1[2]-L_f2*x_f2[2]-V_f2*y_f2[2])/(N_R1_i[2]+N_R1_i[1])
    Conversion2[i] = (M_in*omega_in[2]/MW[2]-L_f1*x_f1[2]-L_f2*x_f2[2]-V_f2*0.05*y_f2[2]+M_in*omega_in[1]/MW[1]-L_f1*x_f1[1]-L_f2*x_f2[1]-V_f2*0.05*y_f2[1])/(M_in*omega_in[2]/MW[2]+M_in*omega_in[1]/MW[1])


    ################################################################
    # POST CALCULATION

    ################################################################
    # DESIGN GAS/GAS HEAT EXCHANGER (PROCESS TO PROCESS) TYPE BEM (FIXED TUBE O DOUBLE PIPE), DTapp = 30° (lato freddo)

    Cpmix_in = np.sum(omega_in*Cp)                                                                                  # Mixture specific heat (inlet feed) [kj/kgK]
    Cpmix_Rec = np.sum(omegain_R3*Cp)                                                                               # Mixture specific heat (Recycle) [kj/kgK]
    Cpmix_mix_R1 = np.sum(omegain_R1 * Cp)
    Cpmix_R1_out = np.sum(omega_R1[:,-1]*Cp)                                                                                                # Mixture specific heat outlet first reactor

    T_H1_in = 25 + (M_in * Cpmix_in * (240 - 25) + np.sum(F_Rec) * Cpmix_Rec * (45 - 25)) / (M_R1 * Cpmix_mix_R1)      # Inlet Temperature of the cool fluid to P/P heat exchanger

    U_H1 = 0.1                                                                                                      # Heat transfer Coefficient [kW/m2K]

    T_H1_out = T_H1_in + (Cpmix_R1_out * (T_R1[-1] - (T_H1_in + 30))) / Cpmix_mix_R1                    # Outlet temperature cold fluid
    T_H1_hot_out = T_H1_in + 30                                                                                     # Outlet temperature hot fluid

    Q_H1 = M_R1 * (np.sum(Cp * omega_R1[:,-1]) * (T_R1[-1] - (T_H1_in + 30)))                                       # Heat exchanged [kW]

    DTlog_H1 = ((T_R1[-1]-T_H1_out)-(T_H1_hot_out-T_H1_in))/np.log((T_R1[-1]-T_H1_out)/(T_H1_hot_out-T_H1_in))      # DT medio logaritmico

    A_H1 = Q_H1/U_H1/DTlog_H1                                                                              # Area of P/P heat Exchanger [m2]

    # CAPEX
    Cp_H1_0 = 10**(4.3247-0.3030*np.log10(A_H1)+0.1634*np.log10(A_H1)**2)                               # Base condition Cost
    Fp_H1 = 10**(-0.00164-0.00627*np.log10(Pin_R2-1)+0.0123*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H1 = 1.8                                                                                         # Material Factor (potrebbe essere meno di questo, check)
    B1_H1 = 1.63
    B2_H1 = 1.66

    Cp_H1 = Cp_H1_0*(B1_H1+B2_H1*Fp_H1*Fm_H1)                                                           # Purchase Cost

    ################################################################
    # DESIGN GAS/OIL HEAT EXCH (UTILITY), TYPE DOUBLE PIPE

    m_oil_H2 = 2                                                                                                            # Oil Mass Flow [kg/s]

    U_H2 = 0.18                                                                                                             # Heat transfer coefficient [kW/kgK]

    Q_H2 = M_R1 * Cpmix_mix_R1 * (Tin_R1 - 273.15 - T_H1_out)                                                                          # Heat Exchanged [kW]
    T_H2_hot_out = 300 - Q_H2/(m_oil_H2 * Cp_oil / 1000)                                                                    # Outlet temperature of Hot Oil

    DTlog_H2 = ((300-(Tin_R1-273.15))-(T_H2_hot_out-T_H1_out))/np.log((300-(Tin_R1-273.15))/(T_H2_hot_out-T_H1_out))        # DT medio logaritmico

    A_H2 = Q_H2/(U_H2*DTlog_H2)

    #CAPEX
    Cp_H2_0 = 10**(3.3444+0.2745*np.log10(A_H2)-0.0472*np.log10(A_H2)**2)                           # Base condition Cost
    Fp_H2 = 10**(0.6072-0.912*np.log10(Pin_R2-1)+0.3327*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H2 = 1.4                                                                                     # Material Factor (potrebbe essere meno di questo, check)
    B1_H2 = 1.74
    B2_H2 = 1.55

    Cp_H2 = Cp_H2_0*(B1_H2+B2_H2*Fp_H2*Fm_H2)                                                       # Purchase Cost

    ################################################################
    # FIXED TUBE FIRST REACTOR, CAPEX
    A_React = np.pi*dTube*Length*Nt                                                         # Variabile caratteristica: Area, m2
    Cp_React_0 = 10**(4.3247-0.3030*np.log10(A_React)+0.1634*np.log10(A_React)**2)          # Base condition Cost
    Fp_React = 10**(-0.00164-0.00627*np.log10(Pin_R2-1)+0.0123*np.log10(Pin_R2-1)**2)       # Pressure Factor
    Fm_React = 1.8                                                                         # Material Factor (potrebbe essere meno di questo, check)
    B1_React = 1.63
    B2_React = 1.66

    Cp_React = Cp_React_0 * (B1_React + B2_React * Fp_React * Fm_React)                             # Purchase Cost

    ################################################################
    # FIXED TUBE PRODUCT COOLER/CONDENSER, TYPE BEM (FIXED TUBE)

    U_H3 = 0.3                                                                                                                              # Heat Transfer Coefficient [kW/kgK]

    Q_H3 = M_R1*Cpmix_R1_out*(T_H1_hot_out-(T_f1-273.15)) + np.sum(L_f1*x_f1*(Cp*(NBP-T_f1)+DH_cond_NBP*1000+Cp_L*(T_f1-NBP)))              # Heat removed from chiller

    T_CW_H3 = 10                                                                                                                             # Inlet temperature cooling water
    m_CW_H3 = 10                                                                                                                            # CW mass flow [kg/s]
    Cp_CW = 4.186

    T_CW_out_H3 = T_CW_H3 + Q_H3 / m_CW_H3 / Cp_CW                                                                                             # Outer temperature cooling water

    DTlog_H3 = ((T_H1_hot_out - T_CW_out_H3) - ((T_f1 - 273.15) - T_CW_H3)) / np.log((T_H1_hot_out - T_CW_out_H3) / ((T_f1 - 273.15) - T_CW_H3))                    # DT medio logaritmico

    A_H3 = Q_H3/U_H3/DTlog_H3                                                                                                               # Area of the chiller [m2]

    # CAPEX
    Cp_H3_0 = 10**(4.3247-0.3030*np.log10(A_H3)+0.1634*np.log10(A_H3)**2)                               # Base condition Cost
    Fp_H3 = 10**(-0.00164-0.00627*np.log10(Pin_R2-1)+0.0123*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H3 = 1.8                                                                                         # Material Factor (potrebbe essere meno di questo, check)
    B1_H3 = 1.63
    B2_H3 = 1.66

    Cp_H3 = Cp_H3_0*(B1_H3+B2_H3*Fp_H3*Fm_H3)                                                           # Purchase Cost


    ################################################################
    # FIRST SEPARATOR/VESSEL

    Volume_f1 = SeparatorVolume(L_f1, x_f1, V_f1, y_f1, MW, P_f1, T_f1)

    # CAPEX
    Cp_f1_0 = 10**(3.4974+0.4485*np.log10(Volume_f1)+0.1074*np.log10(Volume_f1)**2)                               # Base condition Cost
    Fp_f1 = 1.5                                                                                                   # Pressure Factor
    Fm_f1 = 3                                                                                                     # Material Factor
    B1_f1 = 2.25
    B2_f1 = 1.82

    Cp_f1 = Cp_f1_0*(B1_f1+B2_f1*Fp_f1*Fm_f1)                                                                     # Purchase Cost

    ################################################################
    # SECONDA PARTE

    # DESIGN GAS/GAS HEAT EXCHANGER (PROCESS TO PROCESS) TYPE BEM (FIXED TUBE O DOUBLE PIPE), DTapp = 30° (lato freddo)

    Cpmix_mix_R2 = np.sum(omegain_R2 * Cp)                                                                                  # Mixture specific heat [kj/kg] (entering the second reactor)
    Cpmix_R2_out = np.sum(omega_R2[:,-1]*Cp)                                                                                # Mixture specific heat [kj/kg] (outlet second reactor)

    U_H4 = 0.1                                                                                                              # Heat transfer Coefficient [kW/m2K]

    T_H4_hot_out = T_f1-273.15+30                                                                                           # Outlet temperature hot fluid (DTapp= 30) [C]
    T_H4_out = T_f1-273.15 + Cpmix_R2_out*(T_R2[-1]-T_H4_hot_out)/Cpmix_mix_R2                                              # Outlet temperature cold fluid [K]

    Q_H4 = M_R2 * Cpmix_R2_out * (T_R2[-1] - T_H4_hot_out)                                                                  # Heat exchanged [kW]

    DTlog_H4 = ((T_R2[-1]-T_H4_out)-(T_H4_hot_out+273.15-T_f1))/np.log((T_R2[-1]-T_H4_out)/(T_H4_hot_out+273.15-T_f1))      # DT medio logaritmico

    A_H4 = Q_H4/U_H4/DTlog_H4                                                                                               # Area of P/P heat Exchanger [m2]

    # CAPEX
    Cp_H4_0 = 10**(4.3247-0.3030*np.log10(A_H4)+0.1634*np.log10(A_H4)**2)                               # Base condition Cost
    Fp_H4 = 10**(-0.00164-0.00627*np.log10(Pin_R2-1)+0.0123*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H4 = 1.8                                                                                         # Material Factor (potrebbe essere meno di questo, check)
    B1_H4 = 1.63
    B2_H4 = 1.66

    Cp_H4 = Cp_H4_0*(B1_H4+B2_H4*Fp_H4*Fm_H4)                                                           # Purchase Cost

    ################################################################
    # DESIGN GAS/OIL HEAT EXCH (UTILITY), TYPE DOUBLE PIPE      H5

    m_oil_H5 = 2                                                                                                            # Oil Mass Flow [kg/s]

    U_H5 = 0.18                                                                                                             # Heat transfer coefficient [kW/kgK]

    Q_H5 = M_R2 * Cpmix_mix_R2 * (Tin_R2 - 273.15 - T_H4_out)                                                               # Heat Exchanged [kW]
    T_H5_hot_out = 300 - Q_H5/(m_oil_H5 * Cp_oil / 1000)                                                                    # Outlet temperature of Hot Oil

    DTlog_H5 = ((300-(Tin_R2-273.15))-(T_H5_hot_out-T_H4_out))/np.log((300-(Tin_R2-273.15))/(T_H5_hot_out-T_H4_out))        # DT medio logaritmico

    A_H5 = Q_H5/(U_H5*DTlog_H5)

    #CAPEX
    Cp_H5_0 = 10**(3.3444+0.2745*np.log10(A_H5)-0.0472*np.log10(A_H5)**2)                           # Base condition Cost
    Fp_H5 = 10**(0.6072-0.912*np.log10(Pin_R2-1)+0.3327*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H5 = 1.4                                                                                     # Material Factor (potrebbe essere meno di questo, check)
    B1_H5 = 1.74
    B2_H5 = 1.55

    Cp_H5 = Cp_H5_0*(B1_H5+B2_H5*Fp_H5*Fm_H5)                                                       # Purchase Cost


    ################################################################
    # FIXED TUBE PRODUCT COOLER/CONDENSER, TYPE BEM (FIXED TUBE)            H6

    U_H6 = 0.3                                                                                                                              # Heat Transfer Coefficient [kW/kgK]

    Q_H6 = M_R2*Cpmix_R2_out*(T_H4_hot_out-(T_f2-273.15)) + np.sum(L_f2*x_f2*(Cp*(NBP-T_f2)+DH_cond_NBP*1000+Cp_L*(T_f2-NBP)))              # Heat removed from chiller

    T_CW_H6 = 10                                                                                                                             # Inlet temperature cooling water
    m_CW_H6 = 10                                                                                                                            # CW mass flow [kg/s]

    T_CW_out_H6 = T_CW_H6 + Q_H6 / m_CW_H6 / Cp_CW                                                                                             # Outer temperature cooling water

    DTlog_H6 = ((T_H4_hot_out - T_CW_out_H6) - ((T_f2 - 273.15) - T_CW_H6)) / np.log((T_H4_hot_out - T_CW_out_H6) / ((T_f2 - 273.15) - T_CW_H6))              # DT medio logaritmico

    A_H6 = Q_H6/U_H6/DTlog_H6                                                                                                               # Area of the chiller [m2]

    # CAPEX
    Cp_H6_0 = 10**(4.3247-0.3030*np.log10(A_H6)+0.1634*np.log10(A_H6)**2)                               # Base condition Cost
    Fp_H6 = 10**(-0.00164-0.00627*np.log10(Pin_R2-1)+0.0123*np.log10(Pin_R2-1)**2)                      # Pressure Factor
    Fm_H6 = 1.8                                                                                         # Material Factor (potrebbe essere meno di questo, check)
    B1_H6 = 1.63
    B2_H6 = 1.66

    Cp_H6 = Cp_H6_0*(B1_H6+B2_H6*Fp_H6*Fm_H6)                                                           # Purchase Cost


    ################################################################
    # SECOND SEPARATOR/VESSEL

    Volume_f2 = SeparatorVolume(L_f2, x_f2, V_f2, y_f2, MW, P_f2, T_f2)

    # CAPEX
    Cp_f2_0 = 10**(3.4974+0.4485*np.log10(Volume_f2)+0.1074*np.log10(Volume_f2)**2)                               # Base condition Cost
    Fp_f2 = 1.5                                                                                                   # Pressure Factor
    Fm_f2 = 3                                                                                                     # Material Factor
    B1_f2 = 2.25
    B2_f2 = 1.82

    Cp_f2 = Cp_f2_0*(B1_f2+B2_f2*Fp_f2*Fm_f2)                                                                     # Purchase Cost

    ################################################################
    # TOTAL COST

    Cp_tot = Cp_H1 + Cp_H2 + Cp_H3 + Cp_f1 + Cp_React*2 + Cp_H4 + Cp_H5 + Cp_H6 + Cp_f2

    # CAPEX (Normalized in 2023)

    CEPCI_2001 = 394.3
    CEPCI_2023 = 798

    Cp_tot_Act[i] = Cp_tot*CEPCI_2023/CEPCI_2001

    # OPEX

    Q_R = m_oil*Cp_oil/1000*(TShell_R2[-1]-(TShellin-273.15))
    Q_tot = Q_H2+Q_H5

    Opex[i] = Q_tot*0.16*8000

    # REVENUES
    MeOH_tot[i] = ((L_f1*x_f1[0]+L_f2*x_f2[0])*3600)*MW[0]                                     # Outlet Methanol Mass Flow from synthesis [kg/h]

    Revenues[i] = MeOH_tot[i]*0.5*8000

    # ECONOMICS

    KPI_1[i] = Cp_tot_Act[i]/(Revenues[i]-Opex[i])
    KPI_2[i] = (Opex[i]*10+Cp_tot_Act[i])/(MeOH_tot[i]*8000*10)                                                 # Kg/€
    KPI_3[i] = Revenues[i]*10-Cp_tot_Act[i]-Opex[i]*10


################################################################
    R_Volume[i] = np.pi*dTube**2/4*Length*Nt
    Cat_volume[i] = R_Volume[i]*(1-Epsilon)
    GHSV[i] = STD_R1[i]/Cat_volume[i]


# print(MeOH_tot)

plt.figure(num=1)
plt.rc("font", size=18)
plt.plot(R_Volume,MeOH_tot,'-', linewidth=2.0)
plt.xlabel("Volume of a single reactor [m3]")
plt.ylabel("MEOH production [kg/h]")
plt.title("MEOH production vs Reactor Volume")
# plt.axis([0, Length, 180, 350])
plt.grid()
plt.show()

plt.figure(num=2)
plt.rc("font", size=22)
plt.plot(R_Volume,Conversion,'-.',label='Overall Reactors Conversion', linewidth=3.0)
plt.plot(R_Volume,Conversion2,'-',label='Synthesis Conversion', linewidth=3.0)
plt.xlabel("Volume of a single reactor [m3]")
plt.ylabel("COx Conversion")
plt.title("COx Conversion vs Reactor Volume")
plt.legend(loc=4)
# plt.axis([0, Length, 180, 350])
plt.grid()
plt.show()

# plt.figure(num=3)
# plt.rc("font", size=11)
# plt.plot(R_Volume,Cp_tot_Act,'-', linewidth=2.0)
# plt.xlabel("Volume of a single reactor [m3]")
# plt.ylabel("Capital Expenditure")
# plt.title("CAPEX vs Reactor Volume")
# # plt.axis([0, Length, 180, 350])
# plt.grid()
# plt.show()

plt.figure(num=4)
plt.rc("font", size=22)
plt.plot(R_Volume,Cp_tot_Act,'-', linewidth=3.0)
plt.xlabel("Volume of a single reactor [m3]")
plt.ylabel("Capital Expenditure [€]")
plt.title("CAPEX vs Reactor Volume")
# plt.axis([0, Length, 180, 350])
plt.grid()
plt.show()


plt.figure(num=5)
plt.rc("font", size=22)
plt.plot(R_Volume,KPI_3,'-', linewidth=3.0)
plt.xlabel("Volume of a single reactor [m3]")
plt.ylabel("Net Present Value")
plt.title("NPV vs Reactor Volume")
# plt.axis([0, Length, 180, 350])
plt.grid()
plt.show()

fig, ax1 = plt.subplots(1,1, figsize=(10,10), layout='constrained')

color = 'tab:red'
ax1.set_xlabel('Volume of a single reactor [m3]',fontsize=22)
ax1.set_ylabel('Gas Hourly Space Velocity [1/h]', color='red',fontsize=22)
ax1.tick_params(axis='y', labelcolor=color)

ax2=ax1.twinx()
color = 'tab:blue'
ax2.set_ylabel('Stoichiometric Number', color=color,fontsize=22)
ax1.plot(R_Volume,GHSV, 'r--',label='GHSV',linewidth=3.0)
ax2.plot(R_Volume,SN, 'b',label='SN', linewidth=3.0)
ax2.tick_params(axis='y', labelcolor=color)
ax1.set_title('GHSV and SN vs Reactor Volume')

ax1.legend(loc=4)
ax2.legend(loc=1)
plt.grid()
plt.show()



