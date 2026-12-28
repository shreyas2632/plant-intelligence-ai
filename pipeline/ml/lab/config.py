"""Fictional tablet plant: every name, price and engineering value here is an invented assumption."""
import zlib
import numpy as np, pandas as pd
VERSION = '2.0'
SEED = 20240401
import os
START, END0 = pd.Timestamp('2024-04-01'), pd.Timestamp('2026-12-22'); END = pd.Timestamp(os.environ.get('PLANT_END', '2026-12-22'))      # END0: the last day of the published dataset
DAYS = (END - START).days + 1
SPD = 96                                  # 15-minute slots a day
DAYS0 = (END0 - START).days + 1; N0 = DAYS0 * SPD; EXT = END > END0
N = DAYS * SPD                            # slots inside the reporting period
NN = N + 90 * SPD                         # run-off so late steps can finish; cropped on export
PLANT = 'PH01'
ORIGIN = 'SYNTHETIC'
T0 = START

def ts(slot): return T0 + pd.Timedelta(minutes=15 * int(slot))
def J(key, slot):
    """Real clock minute (0 to 14) inside a 15-minute slot. The same key and slot always give the same minute, so tables agree."""
    return (zlib.crc32(f'{key}|{int(slot)}'.encode()) >> 5) % 15
def tsj(slot, key): return ts(slot) + pd.Timedelta(minutes=J(key, slot))
def rng(name): return np.random.default_rng([SEED, sum(ord(c) * (i + 7) for i, c in enumerate(name))])
def fy(d):
    y = d.year if d.month >= 4 else d.year - 1
    return f'FY{y}-{str(y + 1)[2:]}'

HOLIDAYS = {(1, 26), (5, 1), (8, 15), (10, 2), (12, 25)}
EXTRA_HOL = {pd.Timestamp(x) for x in ('2024-10-31', '2024-11-01', '2025-10-20', '2025-10-21', '2026-11-08', '2026-11-09',
                                       '2025-03-14', '2026-03-04', '2024-08-19', '2025-08-09', '2026-08-28', '2027-03-22', '2027-08-17', '2027-10-28', '2027-10-29')}
def day_type(d):
    if d.month == 3 and d.day >= 25: return 'SHUTDOWN'
    if (d.month, d.day) in HOLIDAYS or d in EXTRA_HOL: return 'HOLIDAY'
    return 'SUNDAY' if d.dayofweek == 6 else 'WORKING'

# product: name, strength, core mg, coat mg, batch tablets, route, coated, transfer price INR/1000, base batches/month, press k tab/h, target hardness N, growth/yr
PRODUCTS = {
 'FG-101': dict(name='Metformin HCl Tablets 500 mg', api='RM-1001', core=620., coat=18.6, batch=645000, wet=True, price=650., base=27, press=112, hard=140., growth=.05),
 'FG-102': dict(name='Paracetamol Tablets 500 mg', api='RM-1002', core=590., coat=0., batch=700000, wet=True, price=590., base=27, press=118, hard=120., growth=.03),
 'FG-103': dict(name='Amlodipine Tablets 5 mg', api='RM-1003', core=160., coat=0., batch=1000000, wet=False, price=355., base=14, press=158, hard=70., growth=.04),
 'FG-104': dict(name='Atorvastatin Tablets 20 mg', api='RM-1004', core=200., coat=6., batch=1000000, wet=True, price=790., base=16, press=152, hard=80., growth=.08),
 'FG-105': dict(name='Losartan Potassium Tablets 50 mg', api='RM-1005', core=155., coat=4.65, batch=1000000, wet=False, price=610., base=15, press=158, hard=75., growth=.06)}
# mg per tablet
FORMULA = {
 'FG-101': {'RM-1001': 500, 'RM-2004': 25, 'RM-2001': 60, 'RM-2005': 25, 'RM-2006': 5, 'RM-2007': 5, 'RM-2010': 18.6},
 'FG-102': {'RM-1002': 500, 'RM-2003': 45, 'RM-2004': 15, 'RM-2005': 20, 'RM-2006': 6, 'RM-2007': 4},
 'FG-103': {'RM-1003': 6.94, 'RM-2001': 110, 'RM-2008': 37.06, 'RM-2005': 4, 'RM-2006': 2},
 'FG-104': {'RM-1004': 20.7, 'RM-2002': 100, 'RM-2001': 50, 'RM-2009': 15.3, 'RM-2005': 8, 'RM-2004': 4, 'RM-2006': 2, 'RM-2010': 6},
 'FG-105': {'RM-1005': 50, 'RM-2001': 60, 'RM-2002': 36, 'RM-2005': 6, 'RM-2006': 2, 'RM-2007': 1, 'RM-2010': 4.65}}
# packaging per 1000 tablets (10 x 10 blister cartons)
PACK = {'PM-3001': .235, 'PM-3002': .046, 'PM-3003': 10.1, 'PM-3004': 10.15, 'PM-3005': .11}
# id: name, type, unit, price INR, shelf life days, lead days, primary supplier, secondary, lot reject probability
MATERIALS = {
 'RM-1001': ('Metformin Hydrochloride', 'API', 'kg', 315, 1095, 24, 'SUP-01', 'SUP-02', .012),
 'RM-1002': ('Paracetamol', 'API', 'kg', 330, 1460, 21, 'SUP-03', 'SUP-02', .012),
 'RM-1003': ('Amlodipine Besylate', 'API', 'kg', 7400, 1095, 38, 'SUP-01', 'SUP-04', .015),
 'RM-1004': ('Atorvastatin Calcium', 'API', 'kg', 13800, 1095, 45, 'SUP-04', 'SUP-02', .02),
 'RM-1005': ('Losartan Potassium', 'API', 'kg', 4250, 1095, 35, 'SUP-03', 'SUP-04', .015),
 'RM-2001': ('Microcrystalline Cellulose', 'EXCIPIENT', 'kg', 235, 1095, 18, 'SUP-05', 'SUP-06', .006),
 'RM-2002': ('Lactose Monohydrate', 'EXCIPIENT', 'kg', 165, 1095, 28, 'SUP-06', 'SUP-05', .006),
 'RM-2003': ('Maize Starch', 'EXCIPIENT', 'kg', 62, 1095, 12, 'SUP-05', 'SUP-07', .008),
 'RM-2004': ('Povidone K30', 'EXCIPIENT', 'kg', 690, 1095, 26, 'SUP-06', 'SUP-07', .006),
 'RM-2005': ('Croscarmellose Sodium', 'EXCIPIENT', 'kg', 620, 1095, 22, 'SUP-05', 'SUP-06', .006),
 'RM-2006': ('Magnesium Stearate', 'EXCIPIENT', 'kg', 340, 1095, 14, 'SUP-07', 'SUP-05', .006),
 'RM-2007': ('Colloidal Silicon Dioxide', 'EXCIPIENT', 'kg', 780, 1095, 20, 'SUP-07', 'SUP-06', .006),
 'RM-2008': ('Dibasic Calcium Phosphate', 'EXCIPIENT', 'kg', 145, 1460, 18, 'SUP-06', 'SUP-07', .006),
 'RM-2009': ('Calcium Carbonate', 'EXCIPIENT', 'kg', 88, 1460, 14, 'SUP-07', 'SUP-05', .006),
 'RM-2010': ('Film Coat Premix White', 'COATING', 'kg', 940, 730, 16, 'SUP-08', 'SUP-07', .008),
 'PM-3001': ('PVC Film 250 micron', 'PACKAGING', 'kg', 142, 1095, 16, 'SUP-09', 'SUP-10', .012),
 'PM-3002': ('Printed Aluminium Foil', 'PACKAGING', 'kg', 395, 1095, 20, 'SUP-10', 'SUP-09', .018),
 'PM-3003': ('Printed Carton 10x10', 'PACKAGING', 'EA', 2.35, 1095, 14, 'SUP-11', 'SUP-12', .02),
 'PM-3004': ('Patient Leaflet', 'PACKAGING', 'EA', .34, 1095, 10, 'SUP-11', 'SUP-12', .015),
 'PM-3005': ('Corrugated Shipper', 'PACKAGING', 'EA', 38, 1095, 9, 'SUP-12', 'SUP-11', .006)}
# supplier: name, category, lead factor, lead sd, API particle size mean/sd (micron), payment days
SUPPLIERS = {
 'SUP-01': ('Kestrel Synthesis (fictional)', 'API', 1.0, .10, 95, 6, 45), 'SUP-02': ('Palmyra Actives (fictional)', 'API', 1.12, .24, 103, 9, 60),
 'SUP-03': ('Monsoon Fine Chemicals (fictional)', 'API', .97, .12, 96, 6, 45), 'SUP-04': ('Orchid Vale Molecules (fictional)', 'API', 1.05, .16, 98, 7, 60),
 'SUP-05': ('Cellutide Excipients (fictional)', 'EXCIPIENT', 1.0, .1, 0, 0, 45), 'SUP-06': ('Lactora Ingredients (fictional)', 'EXCIPIENT', 1.05, .15, 0, 0, 45),
 'SUP-07': ('Granmax Minerals (fictional)', 'EXCIPIENT', 1.02, .18, 0, 0, 30), 'SUP-08': ('Filmora Coatings (fictional)', 'COATING', 1.0, .12, 0, 0, 45),
 'SUP-09': ('Thermapack Films (fictional)', 'PACKAGING', 1.0, .12, 0, 0, 30), 'SUP-10': ('Foiltech Print (fictional)', 'PACKAGING', 1.08, .2, 0, 0, 30),
 'SUP-11': ('Cartonworks (fictional)', 'PACKAGING', 1.0, .14, 0, 0, 30), 'SUP-12': ('Boxline Print (fictional)', 'PACKAGING', 1.05, .18, 0, 0, 30)}
CUSTOMERS = {f'CUS-{i:02d}': v for i, v in enumerate([('Meridian Health Distribution (fictional)', 'WHOLESALER', 'DOMESTIC'),
 ('Sunrise Pharmacies (fictional)', 'RETAIL CHAIN', 'DOMESTIC'), ('State Medical Stores A (fictional)', 'GOVERNMENT', 'DOMESTIC'),
 ('Carewell Hospitals (fictional)', 'HOSPITAL', 'DOMESTIC'), ('Northline Wholesale (fictional)', 'WHOLESALER', 'DOMESTIC'),
 ('Generica Export GmbH (fictional)', 'EXPORT', 'EUROPE'), ('Atlas Med Trading (fictional)', 'EXPORT', 'AFRICA'), ('Pacific Rx Import (fictional)', 'EXPORT', 'ASIA')], 1)}
ROOMS = {'R-DISP': ('Dispensing', 'AHU-01', 23.0, 45.0, 15.0), 'R-GRAN': ('Granulation', 'AHU-01', 23.0, 46.0, 14.0), 'R-COMP': ('Compression', 'AHU-02', 22.5, 43.0, 15.0),
 'R-COAT': ('Coating', 'AHU-03', 23.5, 47.0, 14.0), 'R-PACK': ('Packaging', 'AHU-03', 23.5, 48.0, 13.0), 'R-QCLB': ('QC laboratory', 'AHU-04', 22.5, 48.0, 12.0),
 'R-WHSE': ('Warehouse', 'AHU-04', 24.0, 50.0, 0.0), 'R-UTIL': ('Utility block', None, 0, 0, 0)}
# id: description, class, room, stage, rated kW, vib base mm/s, temp rise C, mtbf run hours, random fail share, median repair h, pm interval days, pm hours, criticality, capacity, unit, installed
E_ = {}
def _e(i, *a): E_[i] = dict(zip(('desc', 'cls', 'room', 'stage', 'kw', 'vib', 'rise', 'mtbf', 'rand', 'mttr', 'pmint', 'pmh', 'crit', 'cap', 'unit', 'inst'), a))
_e('WBT-01', 'Dispensing booth 1', 'DISPENSING BOOTH', 'R-DISP', 'DISPENSING', 3, .5, 4, 900, .8, 1.0, 90, 3, 'B', 500, 'kg', '2017-06-12')
_e('WBT-02', 'Dispensing booth 2', 'DISPENSING BOOTH', 'R-DISP', 'DISPENSING', 3, .5, 4, 900, .8, 1.0, 90, 3, 'B', 500, 'kg', '2017-06-12')
_e('RMG-01', 'Rapid mixer granulator 1', 'GRANULATOR', 'R-GRAN', 'GRANULATION', 55, 1.8, 24, 210, .35, 2.4, 60, 5, 'A', 1200, 'L', '2017-07-03')
_e('RMG-02', 'Rapid mixer granulator 2', 'GRANULATOR', 'R-GRAN', 'GRANULATION', 55, 1.8, 24, 240, .35, 2.2, 60, 5, 'A', 1200, 'L', '2019-02-18')
_e('FBD-01', 'Fluid bed dryer 1', 'DRYER', 'R-GRAN', 'DRYING', 45, 2.1, 26, 230, .3, 2.6, 60, 6, 'A', 500, 'kg', '2017-07-03')
_e('FBD-02', 'Fluid bed dryer 2', 'DRYER', 'R-GRAN', 'DRYING', 45, 2.1, 26, 270, .3, 2.4, 60, 6, 'A', 500, 'kg', '2019-02-18')
_e('BLD-01', 'Bin blender 1', 'BLENDER', 'R-GRAN', 'BLENDING', 15, 1.2, 14, 420, .4, 1.8, 90, 4, 'B', 1500, 'L', '2017-07-20')
_e('BLD-02', 'Bin blender 2', 'BLENDER', 'R-GRAN', 'BLENDING', 15, 1.2, 14, 420, .4, 1.8, 90, 4, 'B', 1500, 'L', '2017-07-20')
_e('TCP-01', 'Rotary tablet press 1', 'TABLET PRESS', 'R-COMP', 'COMPRESSION', 22, 1.9, 22, 190, .3, 2.6, 30, 6, 'A', 190, 'k tab/h', '2017-08-10')
_e('TCP-02', 'Rotary tablet press 2', 'TABLET PRESS', 'R-COMP', 'COMPRESSION', 22, 1.9, 22, 230, .3, 2.5, 30, 6, 'A', 190, 'k tab/h', '2017-08-10')
_e('TCP-03', 'Rotary tablet press 3', 'TABLET PRESS', 'R-COMP', 'COMPRESSION', 24, 1.8, 20, 330, .35, 2.2, 30, 6, 'A', 210, 'k tab/h', '2021-11-05')
_e('COA-01', 'Film coater 1', 'COATER', 'R-COAT', 'COATING', 38, 1.7, 20, 330, .35, 2.4, 60, 6, 'A', 450, 'kg', '2017-09-01')
_e('COA-02', 'Film coater 2', 'COATER', 'R-COAT', 'COATING', 38, 1.7, 20, 270, .35, 2.6, 60, 6, 'A', 450, 'kg', '2018-03-14')
_e('BLI-01', 'Blister and carton line 1', 'BLISTER LINE', 'R-PACK', 'PACKAGING', 34, 1.6, 18, 130, .45, 1.6, 30, 5, 'A', 120, 'k tab/h', '2017-09-22')
_e('BLI-02', 'Blister and carton line 2', 'BLISTER LINE', 'R-PACK', 'PACKAGING', 34, 1.6, 18, 150, .45, 1.5, 30, 5, 'A', 120, 'k tab/h', '2018-05-07')
_e('BLI-03', 'Blister and carton line 3', 'BLISTER LINE', 'R-PACK', 'PACKAGING', 36, 1.5, 17, 190, .45, 1.4, 30, 5, 'A', 130, 'k tab/h', '2022-01-17')
_e('AHU-01', 'Air handling unit granulation', 'AIR HANDLER', 'R-UTIL', 'UTILITY', 37, 2.0, 16, 2300, .4, 2.2, 60, 3, 'A', 32000, 'm3/h', '2017-05-15')
_e('AHU-02', 'Air handling unit compression', 'AIR HANDLER', 'R-UTIL', 'UTILITY', 30, 2.0, 16, 2300, .4, 2.2, 60, 3, 'A', 26000, 'm3/h', '2017-05-15')
_e('AHU-03', 'Air handling unit coating and packaging', 'AIR HANDLER', 'R-UTIL', 'UTILITY', 45, 2.0, 16, 2000, .4, 2.4, 60, 3, 'A', 42000, 'm3/h', '2017-05-15')
_e('AHU-04', 'Air handling unit laboratory and warehouse', 'AIR HANDLER', 'R-UTIL', 'UTILITY', 22, 2.0, 15, 2600, .4, 2.0, 60, 3, 'B', 18000, 'm3/h', '2017-05-15')
_e('CHL-01', 'Water chiller 1', 'CHILLER', 'R-UTIL', 'UTILITY', 140, 2.6, 30, 1500, .3, 5.5, 60, 6, 'A', 180, 'TR', '2017-05-15')
_e('CHL-02', 'Water chiller 2', 'CHILLER', 'R-UTIL', 'UTILITY', 140, 2.6, 30, 1700, .3, 5.0, 60, 6, 'A', 180, 'TR', '2019-01-10')
_e('CMP-01', 'Oil-free air compressor 1', 'AIR COMPRESSOR', 'R-UTIL', 'UTILITY', 55, 3.0, 42, 1200, .3, 3.6, 60, 5, 'A', 540, 'm3/h', '2017-05-15')
_e('CMP-02', 'Oil-free air compressor 2', 'AIR COMPRESSOR', 'R-UTIL', 'UTILITY', 55, 3.0, 42, 1400, .3, 3.4, 60, 5, 'A', 540, 'm3/h', '2019-01-10')
_e('PWS-01', 'Purified water system', 'WATER SYSTEM', 'R-UTIL', 'UTILITY', 18, 1.4, 14, 1900, .5, 2.8, 60, 5, 'A', 3000, 'L/h', '2017-05-15')
_e('BLR-01', 'Steam boiler', 'BOILER', 'R-UTIL', 'UTILITY', 12, 1.5, 35, 1800, .4, 4.0, 60, 7, 'A', 1500, 'kg/h', '2017-05-15')
_e('DGS-01', 'Diesel generator set', 'GENERATOR', 'R-UTIL', 'UTILITY', 0, 3.4, 48, 0, 0, 0, 90, 3, 'A', 750, 'kVA', '2017-05-15')
_e('LAB-01', 'HPLC system 1', 'LAB INSTRUMENT', 'R-QCLB', 'QC', 1.2, 0, 0, 0, 0, 0, 90, 4, 'A', 0, '', '2017-10-02')
_e('LAB-02', 'HPLC system 2', 'LAB INSTRUMENT', 'R-QCLB', 'QC', 1.2, 0, 0, 0, 0, 0, 90, 4, 'A', 0, '', '2020-03-11')
_e('LAB-03', 'Dissolution tester', 'LAB INSTRUMENT', 'R-QCLB', 'QC', 1.5, 0, 0, 0, 0, 0, 90, 4, 'A', 0, '', '2018-08-20')
EQUIP = E_
PROC = [e for e, v in EQUIP.items() if v['stage'] not in ('UTILITY', 'QC')]
UTIL = [e for e, v in EQUIP.items() if v['stage'] == 'UTILITY' and e != 'DGS-01']
STAGE_EQ = {}
for _k in PROC: STAGE_EQ.setdefault(EQUIP[_k]['stage'], []).append(_k)
FAIL = {  # class: ([wear modes], [random modes])
 'DISPENSING BOOTH': (['Filter blockage'], ['Balance display fault', 'Load cell drift']),
 'GRANULATOR': (['Impeller seal wear', 'Gearbox noise', 'Chopper bearing wear'], ['Motor overload trip', 'Door interlock fault']),
 'DRYER': (['Finger bag tear', 'Blower bearing wear', 'Damper actuator wear'], ['Inlet temperature sensor fault', 'Control panel fault']),
 'BLENDER': (['Drive coupling wear', 'Bin clamp wear'], ['Proximity sensor fault', 'Brake fault']),
 'TABLET PRESS': (['Turret bearing wear', 'Punch and die wear', 'Cam track wear', 'Lubrication line blockage'], ['Feeder motor fault', 'Load cell fault', 'PLC communication fault']),
 'COATER': (['Spray gun nozzle blockage', 'Pan drive wear', 'Exhaust filter choking'], ['Inlet temperature sensor fault', 'Peristaltic pump fault']),
 'BLISTER LINE': (['Sealing roller wear', 'Forming plate wear', 'Punch tool wear'], ['Carton jam', 'Vision camera fault', 'Foil web break', 'Servo drive fault']),
 'AIR HANDLER': (['Fan belt wear', 'Fan bearing wear', 'Filter choking'], ['VFD trip', 'Damper actuator fault']),
 'CHILLER': (['Compressor bearing wear', 'Condenser fouling'], ['High pressure trip', 'Flow switch fault']),
 'AIR COMPRESSOR': (['Air end bearing wear', 'Cooler fouling'], ['High temperature trip', 'Pressure sensor fault']),
 'WATER SYSTEM': (['RO membrane fouling', 'Loop pump seal wear'], ['Conductivity probe fault', 'UV lamp failure']),
 'BOILER': (['Burner nozzle wear', 'Feed pump seal wear'], ['Flame failure trip', 'Low water trip'])}
SPARES = {'SP-01': ('Bearing set', 7800), 'SP-02': ('Mechanical seal', 11200), 'SP-03': ('Drive belt', 1900), 'SP-04': ('Punch and die set', 64000), 'SP-05': ('Filter bag set', 14500),
 'SP-06': ('Spray nozzle kit', 9200), 'SP-07': ('Sealing roller', 38500), 'SP-08': ('Sensor and cable', 6400), 'SP-09': ('Servo or VFD module', 52000), 'SP-10': ('Food-grade lubricant 5 L', 3600),
 'SP-11': ('HEPA or pre-filter set', 21000), 'SP-12': ('Gasket and O-ring kit', 2400)}
SPARE_CLS = {'DISPENSING BOOTH': [8, 11], 'GRANULATOR': [1, 2, 8, 12], 'DRYER': [1, 5, 8, 12], 'BLENDER': [1, 8, 10], 'TABLET PRESS': [1, 4, 8, 10], 'COATER': [6, 1, 8, 12], 'BLISTER LINE': [7, 9, 8, 10],
 'AIR HANDLER': [3, 1, 11, 9], 'CHILLER': [1, 8, 10], 'AIR COMPRESSOR': [1, 10, 11], 'WATER SYSTEM': [2, 8, 12], 'BOILER': [2, 8, 12], 'GENERATOR': [10, 11], 'LAB INSTRUMENT': [8, 12]}
CREWS = {'Production': (54, 36000), 'Packaging': (36, 31000), 'Quality Control': (18, 47000), 'Quality Assurance': (12, 52000), 'Maintenance': (18, 42000), 'Warehouse': (12, 32000)}
PACK_RATE = 67                           # standard thousand tablets an hour for a 120k-rated blister line
