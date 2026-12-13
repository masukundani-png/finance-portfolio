"""Build all four projects: models, then recalculated copies, then memos."""
import os, shutil, subprocess, sys, glob
os.chdir(os.path.dirname(os.path.abspath(__file__)))
for d in ['01_Solar_Project_Appraisal','02_RCL_Credit_and_Stress_Test','03_Nedbank_Eswatini_Valuation','04_Shoprite_Forecast_and_Variance','recalculated']:
    os.makedirs(d, exist_ok=True)
for script in ['solar_appraisal.py','rcl_credit.py','nedbank_valuation.py','shoprite_forecast.py']:
    subprocess.run([sys.executable, script], check=True)
# openpyxl writes formulas without results; LibreOffice calculates them for the memos
office = shutil.which('soffice') or shutil.which('libreoffice')
if not office:
    sys.exit('Models built. Install LibreOffice and add soffice to PATH to build the memos.')
for model in glob.glob('0*/*.xlsx'):
    subprocess.run([office, '--headless', '--convert-to', 'xlsx', '--outdir', 'recalculated', model], check=True)
subprocess.run([sys.executable, 'memos.py'], check=True)
print('Done')
