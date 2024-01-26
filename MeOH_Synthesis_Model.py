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

def SeparatorTP(x,T,Ppa,F,zi):

    #x[0:6], y[6:12], alfa=x[12]

    Tcs = np.array([513.0, 133.0, 304.0, 33.0, 647.3, 191.0])
    Pcs = np.array([81E5, 35E5, 73.8E5, 13.2E5, 221.2E5, 46E5])
    omegas = np.array([0.559, 0.049, 0.225, -0.22, 0.344, 0.01])

    SRK_MIXL = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[0:6], only_l=True)
    f_iiL = SRK_MIXL.fugacities_l                       # fugacity  for each comp. in mixture [Pa]
    Phi_iL = f_iiL/(Ppa*x[0:6])                         # fugacity coefficients for each comp. in mixture [Pa]

    SRK_MIXG = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=x[6:12], only_g=True)
    f_iiG = SRK_MIXG.fugacities_g                       # fugacity  for each comp. in mixture [Pa]
    Phi_iG = f_iiG/(Ppa*x[6:12])                        # fugacity coefficients for each comp. in mixture [Pa]

    V = x[12] * F
    L = F - V

    Equilibrium = np.zeros(6)
    Equation = np.zeros(6)
    for i in range(6):
        Equilibrium[i] = x[i] * Phi_iL[i] - x[i + 6] * Phi_iG[i]  # Equilibrio chimico per componente
        Equation[i] = F * zi[i] - L * x[i] - V * x[i + 6]  # Bilancio materiale per componente
        i = i + 1

    Ki = Phi_iL/Phi_iG
    Num = zi*(Ki-1)
    Den = 1+x[12]*(Ki-1)
    Ratio = Num/Den
    RR = np.sum(Num/Den)

    return np.concatenate((Equilibrium, Equation, [RR]))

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

    SRK_MIXV = thermo.eos_mix.SRKMIX(T=np.abs(T), P=Ppa, Tcs=Tcs, Pcs=Pcs, omegas=omegas, zs=omega, only_g=True)
    v_V = SRK_MIXV.rho_g                                                        # Gas molar density [mol/m3]
    RhoGas = v_V / 1000 * MWmix                                                 # Gas mass density [kg/m3]

    VolFlow_R1 = m / RhoGas                                                     # Volumetric flow per tube [m3/s]

    u = VolFlow_R1 / (Aint * Epsilon)                                           # Gas velocity in the tube [m/s]            (BASSA)
    Re = RhoGas * u * dTube / DynVis                                            # Reynolds number []

    # Mixture massive Specific Heat calculation (Shomate Equation)

    A = np.array([116.9,25.568, 24.997, 7.903*4.184,      30.092, -0.703])
    B = np.array([0,    6.096,  55.187, -2.716*4.184,     6.832,  108.477])
    C = np.array([0,    4.055,  -33.691, 2.733*4.184,     6.793,  -42.522])
    D = np.array([0,    -2.671, 7.948,  -0.6627*4.184,    -2.534, 5.863])
    E = np.array([0,    0.131,  -0.137, -0.038*4.184,     0.082,  0.679])

    t = T/1000

    Cp_mol = A+B*t+C*t**2+D*t**3+E/t**2                         # Molar specific heat per component [kJ/kmolK]
    Cp = Cp_mol/MW*1000                                         # Mass specific heat per component [J/kgK]]

    Cpmix = np.sum(Cp*omega)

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
    Pe00 =8*(2-(1-2/Ratio)**2)                                                      # Peclet number for radial heat transfer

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
    Reactor1 = Epsilon * Aint / m * MW[0] * np.sum(np.multiply(nu[:, 0], np.multiply(Eta, rj)))
    Reactor2 = Epsilon * Aint / m * MW[1] * np.sum(np.multiply(nu[:, 1], np.multiply(Eta, rj)))
    Reactor3 = Epsilon * Aint / m * MW[2] * np.sum(np.multiply(nu[:, 2], np.multiply(Eta, rj)))
    Reactor4 = Epsilon * Aint / m * MW[3] * np.sum(np.multiply(nu[:, 3], np.multiply(Eta, rj)))
    Reactor5 = Epsilon * Aint / m * MW[4] * np.sum(np.multiply(nu[:, 4], np.multiply(Eta, rj)))
    Reactor6 = Epsilon * Aint / m * MW[5] * np.sum(np.multiply(nu[:, 5], np.multiply(Eta, rj)))
    Reactor7 = (np.pi*dTube*U*(TShell-T)+np.sum(np.multiply(-DHreact,np.multiply(Eta,rj)))*10**3*Aint*Epsilon)/m/Cpmix
    Reactor8 = (np.pi*dTube*U*(T-TShell)/DHvap*Nt)
    Reactor9 = (-(1.75+150*(1-Epsilon)/Re)*u**2*RhoGas/Dp*(1-Epsilon)/Epsilon**3)*10**(-5)

    return np.array([Reactor1, Reactor2, Reactor3, Reactor4, Reactor5, Reactor6, Reactor7, Reactor8, Reactor9])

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

Nt = 360                                                                             # Number of tubes
dTube = 4.272e-2                                                                    # Tube diameter [m], 1.5in
Length = 9                                                                               # Length of the reactor [m]

Epsilon = 0.387                                                                     # Void Fraction
RhoC = 1170                                                                         # Catalyst density [kg/m3]
Dp = 6e-3                                                                           # Catalyst particle diameter [m]
Hp = 4e-3                                                                           # Catalyst particle height [m]

DHvap = 1726.67e+3                                                                  # Mass heat of Vap. [J/kg]
Pshell = 40                                                                         # BW pressure
TShell = 250 + 273.15                                                             # Inlet Oil Temperature at first reactor [K]

# Input Streams Definition

M_R1 = 14000/3600                                                                    # Input Mass Flowrate [kg/s]
SN = 2                                                                            # Inlet Stoichiometric number
COR = 0.5                                                                           # Inlet Carbon Oxide Ratio
FirstGuess_in = np.array([0.2, 0.2, 0.6])
root = fsolve(GetMolarFraction, x0=FirstGuess_in, args=(SN,COR))

omegain_R1 = np.array([0.00, root[0]*MW[1]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[1]*MW[2]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), root[2]*MW[3]/(root[0]*MW[1]+root[1]*MW[2]+root[2]*MW[3]), 0.00, 0.00])                   # Inlet mass composition

Tin_R1 = 250+273.15                                                                # Inlet Temperature [K]
Pin_R1 = 60                                                                        # Inlet Pressure [Bar]

# Thermodynamic Data

R = 8.314                                                                          # [kj/kmolK]
DG0f = np.array([-161.96, -137.69, -394.359, 0, -228.572, 1])                      # Gibbs energy of formation at 298K [kj/kmol]
DH0f = np.array([-200.66, -110.525, -393.509, 0, -241.818, 1])                     # Enthalpy of formation             [kj/mol]

################################################################################
# AUXILIARY CALCULATIONS

Aint = numpy.pi*dTube**2/4                                                          # Tube section [m2]

m_R1 = M_R1/Nt                                                                      # Mass Flowrate per tube [kg/s tube]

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

################################################################################
# SEPARATOR (FLASH) GIVEN T AND P

Mi_f1 = M_R1 * omega_R1[:,-1]                                       # Mass flowrate per component [kg/s]
Ni_f1 = np.divide(Mi_f1, MW)                                        # Molar flowrate per tube per component [kmol/s tube]
Ntot_f1 = np.sum(Ni_f1)                                             # Molar flowrate per tube [kmol/s tube]
zi_f1 = Ni_f1 / Ntot_f1                                             # Inlet Molar fraction to separator
MWmix_f1 = np.sum(np.multiply(zi_f1,MW))                            # Mixture molecular weight
F_f1 = M_R1/MWmix_f1                                                # Inlet Molar flowrate [kmol/s]

T_f1 = 45+273.15                                                    # Flash Temperature [K]
P_f1 = P_R1[-1]*1E5                                                 # Flash Pressure [Pa]

FirstGuess_f1 = np.array([0.78, 0.01, 0.05, 0.01, 0.16, 0.01, 0.01, 0.06, 0.16, 0.65, 0.01, 0.12, 0.5])

root = fsolve(SeparatorTP, x0=FirstGuess_f1, args=(T_f1, P_f1, F_f1, zi_f1))

x_f1 = root[0:6]                                                    # Molar Fraction Liquid Phase
y_f1 = root[6:12]                                                   # Molar Fraction Gas Phase
alfa_f1 = root[12]                                                     # Molar Flow Liquid Phase [kmol/s]

V_f1 = alfa_f1*F_f1
L_f1 = F_f1-V_f1

################################################################################
# RECYCLE
SR = 0.05                                                                       # Split Ratio (to vent)
F_Rec = V_f1*(1-SR)*y_f1*MW                                                     # Component Mass Flow to be recycled [kg/s]

################################################################
# POST CALCULATION

Mii_fi = Mi_f1*3.6*24
T_R1 = np.array(T_R1)
Res = np.array([Mii_fi[0], T_R1.max(), T_R1[-1]])

# np.savetxt("prova.csv",Res,delimiter=",")
print(L_f1)
# PRODUCTION





################################################################
# Plotting
