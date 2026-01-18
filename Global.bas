Attribute VB_Name = "Module2"
DefDbl A-H, O-Z: DefInt I-N

Type Complex              '=>define The Complex Type
    X As Double
    Y As Double
End Type
Global Const PmArrayBase = 1            'First element of array

Global Const Avogadron = 6.02E+23         'Avogadro Number
Global Const Boltzmank = 1.38E-23         'Boltzmann Constant,joul/molecule K
Global Const Earthm = 5.98E+24             'The Mass Of The Earth In Kg.
Global Const Earthr = 6370000#            'The Mean Radius Of The Earth, Meters.
Global Const Electrone = 1.6E-19          'Electron Charge In Coulumbs.
Global Const Electronm = 9.11E-31         'Electron Resr Mass In Kg.
Global Const Gasr = 8.31                  'The Universal Gas Constant, J/mol*k
Global Const Gravityg = 0.0000000000667   'Gravitational Constant, Nt-m-m/(Kg-kg)
Global Const Gravitya = 9.81              'Gravitational Acceleration In M/s*s
Global Const Permitivity = 0.00000000000885 'Permitivity Constant,faraday/m
Global Const Pi = 3.14159265358979        'Global Pi Constant
Global Const Pi2 = Pi / 2#                'Global Pi/2 Constant
Global Const Permeability = 0.00000126    'Magnetic Permeability, Henry/m
Global Const Planckh = 6.63E-34           'Planck'S Constant, H,in Joul-sec
Global Const Protonm = 1.67E-27           'Proton Rest Mass In Kg.
Global Const Speedlight = 300000000#      'Speed Of Light, M/sec

