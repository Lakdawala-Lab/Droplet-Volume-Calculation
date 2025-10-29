import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import os
from openpyxl import Workbook
from openpyxl.drawing.image import Image
import io
from openpyxl.styles import Font

# Configuration
INPUT_FILE = '' #input file location
OUTPUT_EXCEL = '' #output file location
PIXELS_PER_MM = 10  # 10 pixels = 1 mm

# Quadratic correction formula (input in µm, output in µm)
def quadratic_diameter_correction(D_pixel_um):
    """Convert pixel-derived diameter to true diameter using empirical quadratic fit."""
    return 1.364E-5 * (D_pixel_um**2) + 0.4443 * D_pixel_um - 1.4758

def analyze_droplets(use_quadratic_correction=True):
    # Load and validate data
    df = pd.read_csv(INPUT_FILE)
    if len(df.columns) < 2:
        raise ValueError("CSV file must have at least 2 columns.")

    # --- CORE CALCULATIONS ---
    # Area (unchanged from original)
    areas_mm2 = df.iloc[:, 1] / (PIXELS_PER_MM ** 2)
    
    # Diameter (with optional correction)
    diameters_uncorrected_mm = 2 * np.sqrt(areas_mm2 / np.pi)
    if use_quadratic_correction:
        diameters_mm = quadratic_diameter_correction(diameters_uncorrected_mm * 1000) * 1E-3
    else:
        diameters_mm = diameters_uncorrected_mm
    
    # Volume (uses corrected diameters)
    volumes_uL = (np.pi / 6) * (diameters_mm ** 3)

    # --- HISTOGRAMS ---
    area_bins = np.logspace(np.log10(0.01), np.log10(100), 15)
    volume_bins = np.logspace(-3, 2, 16)
    
    # --- PLOTTING FUNCTION ---
    def create_plot(data, bins, xlabel, title, color='skyblue', xlim=None):
        plt.figure(figsize=(8, 5))
        plt.hist(data, bins=bins, edgecolor='k', alpha=0.7, color=color)
        plt.xscale('log')
        if xlim: plt.xlim(xlim)
        plt.xlabel(xlabel, fontweight='bold')
        plt.ylabel('Count', fontweight='bold')
        plt.title(title, fontweight='bold')
        buf = io.BytesIO()
        plt.savefig(buf, format='png', dpi=150, bbox_inches='tight')
        plt.close()
        return buf
    
    # --- EXCEL EXPORT ---
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # 1. Summary Statistics Sheet (Enhanced)
    ws_summary = wb.create_sheet("Summary Statistics")
    summary_data = [
        ["Total Droplets Count", len(areas_mm2)],
        ["Mean Area (mm²)", np.mean(areas_mm2)],
        ["Median Area (mm²)", np.median(areas_mm2)],
        ["Area Std Dev (mm²)", np.std(areas_mm2)],
        ["Mean Diameter (mm)", np.mean(diameters_mm)],
        ["Median Diameter (mm)", np.median(diameters_mm)],
        ["Diameter Std Dev (mm)", np.std(diameters_mm)],
        ["Mean Volume (µL)", np.mean(volumes_uL)],
        ["Median Volume (µL)", np.median(volumes_uL)],
        ["Volume Std Dev (µL)", np.std(volumes_uL)],
        ["Min Volume (µL)", np.min(volumes_uL)],
        ["Max Volume (µL)", np.max(volumes_uL)],
        ["Correction Applied", "Quadratic" if use_quadratic_correction else "None"]
    ]
    for row in summary_data:
        ws_summary.append(row)

    # 2. Area Distribution Sheet
    ws_area = wb.create_sheet("Area Distribution")
    area_counts, area_edges = np.histogram(areas_mm2, bins=area_bins)
    area_df = pd.DataFrame({
        'Area Range (mm²)': [f"{area_edges[i]:.4f}-{area_edges[i+1]:.4f}" for i in range(len(area_edges)-1)],
        'Count': area_counts,
        'Percentage (%)': (area_counts / len(areas_mm2)) * 100
    })
    ws_area.append(['Droplet Area (mm²)', 'Count', 'Percentage (%)'])
    for row in area_df.itertuples(index=False):
        ws_area.append(list(row))
    ws_area.add_image(Image(create_plot(areas_mm2, area_bins, 'Droplet Area (mm²)', 'Area Distribution')), 'E2')

    # 3. Volume Distribution Sheet
    ws_vol = wb.create_sheet("Volume Distribution")
    volume_counts, volume_edges = np.histogram(volumes_uL, bins=volume_bins)
    volume_df = pd.DataFrame({
        'Volume Range (µL)': [f"{volume_edges[i]:.6f}-{volume_edges[i+1]:.6f}" for i in range(len(volume_edges)-1)],
        'Count': volume_counts,
        'Percentage (%)': (volume_counts / len(volumes_uL)) * 100
    })
    ws_vol.append(['Droplet Volume (µL)', 'Count', 'Percentage (%)'])
    for row in volume_df.itertuples(index=False):
        ws_vol.append(list(row))
    ws_vol.add_image(Image(create_plot(volumes_uL, volume_bins, 'Droplet Volume (µL)', 'Volume Distribution')), 'E2')

    # Format all headers
    for sheet in wb.sheetnames:
        for cell in wb[sheet][1]:
            cell.font = Font(bold=True)

    # Save with error handling
    try:
        wb.save(OUTPUT_EXCEL)
        print(f"✓ Analysis saved to:\n{os.path.abspath(OUTPUT_EXCEL)}")
    except PermissionError:
        print(f"✗ Error: Close '{os.path.basename(OUTPUT_EXCEL)}' if open!")
    except Exception as e:
        print(f"✗ Critical error: {str(e)}")

if __name__ == "__main__":
    analyze_droplets(use_quadratic_correction=True)  # Set to False for original results