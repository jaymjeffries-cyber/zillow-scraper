"""
Zillow Photo Downloader for CAMA Import - Notebook Version
Run this in Jupyter/Colab by just executing the cell
"""

import requests
from bs4 import BeautifulSoup
import json
import os
import time
from urllib.parse import quote
import re
import pandas as pd
from datetime import datetime

# ==============================================================================
# CONFIGURATION - CHANGE THESE VALUES
# ==============================================================================

EXCEL_FILE = "value_mismatches__4_.xlsx"  # Your Excel file
OUTPUT_DIR = "cama_photos"                  # Where to save photos
DELAY = 2                                   # Seconds between requests

# ==============================================================================
# DOWNLOADER CODE
# ==============================================================================

class ZillowPhotoCamaDownloader:
    def __init__(self, output_dir, delay):
        self.output_dir = output_dir
        self.delay = delay
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        })
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def search_zillow(self, address):
        try:
            encoded_address = quote(address)
            search_url = f"https://www.zillow.com/homes/{encoded_address}_rb/"
            response = self.session.get(search_url, timeout=10, allow_redirects=True)
            
            if '/homedetails/' in response.url and '_zpid' in response.url:
                return response.url + '?mmlb=g,0' if '?mmlb=g,0' not in response.url else response.url
            
            soup = BeautifulSoup(response.content, 'html.parser')
            articles = soup.find_all('article')
            for article in articles:
                link = article.find('a', href=True)
                if link and '/homedetails/' in link['href']:
                    url = link['href']
                    if not url.startswith('http'):
                        url = 'https://www.zillow.com' + url
                    return url + '?mmlb=g,0'
            return None
        except:
            return None
    
    def extract_zpid(self, url):
        match = re.search(r'/(\d+)_zpid', url)
        return match.group(1) if match else 'unknown'
    
    def get_main_photo_url(self, listing_url):
        try:
            response = self.session.get(listing_url, timeout=10)
            response.raise_for_status()
            soup = BeautifulSoup(response.content, 'html.parser')
            
            scripts = soup.find_all('script', {'id': '__NEXT_DATA__'})
            for script in scripts:
                try:
                    data = json.loads(script.string)
                    if 'props' in data and 'pageProps' in data['props']:
                        page_props = data['props']['pageProps']
                        for path in [['gdpClientCache', 'photos'], ['photos']]:
                            current = page_props
                            for key in path:
                                if isinstance(current, dict) and key in current:
                                    current = current[key]
                                else:
                                    break
                            if current and current != page_props and isinstance(current, list):
                                if len(current) > 0 and isinstance(current[0], dict):
                                    if 'url' in current[0]:
                                        return current[0]['url'] + '?mmlb=g,0'
                except:
                    continue
            return None
        except:
            return None
    
    def download_photo(self, photo_url, filepath):
        try:
            response = self.session.get(photo_url, timeout=15, stream=True)
            response.raise_for_status()
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)
            return True
        except:
            return False
    
    def format_address(self, row):
        address = str(row['Address']).strip()
        city = str(row['City']).strip()
        state = 'OH' if pd.isna(row.get('State')) else str(row['State']).strip()
        zip_code = str(int(row['Zip'])) if not pd.isna(row['Zip']) else ''
        return f"{address}, {city}, {state} {zip_code}"
    
    def process_excel_file(self, excel_file):
        print("\n" + "="*80)
        print("ZILLOW PHOTO DOWNLOADER FOR CAMA IMPORT")
        print("="*80)
        print(f"Input file: {excel_file}")
        print(f"Output directory: {self.output_dir}")
        
        try:
            df = pd.read_excel(excel_file)
            print(f"✓ Loaded {len(df)} rows")
        except Exception as e:
            print(f"✗ Error reading file: {e}")
            return None
        
        df_unique = df.drop_duplicates(subset=['Parcel_ID'], keep='first')
        if len(df) != len(df_unique):
            print(f"✓ Removed {len(df) - len(df_unique)} duplicate parcels")
        
        print(f"\nProcessing {len(df_unique)} unique properties...")
        print("="*80)
        
        results = []
        
        for idx, row in df_unique.iterrows():
            parcel_id = row['Parcel_ID']
            address = self.format_address(row)
            
            print(f"\n[{idx + 1}/{len(df_unique)}] Parcel {parcel_id}")
            print(f"  Address: {address}")
            
            zillow_url = self.search_zillow(address)
            
            if not zillow_url:
                print(f"  ✗ Not found on Zillow")
                results.append({
                    'Parcel_ID': parcel_id,
                    'Address': address,
                    'Zillow_URL': None,
                    'ZPID': None,
                    'Photo_Filename': None,
                    'Status': 'Not Found'
                })
                time.sleep(self.delay)
                continue
            
            zpid = self.extract_zpid(zillow_url)
            print(f"  ✓ Found listing (ZPID: {zpid})")
            
            photo_url = self.get_main_photo_url(zillow_url)
            
            if not photo_url:
                print(f"  ✗ No photo available")
                results.append({
                    'Parcel_ID': parcel_id,
                    'Address': address,
                    'Zillow_URL': zillow_url,
                    'ZPID': zpid,
                    'Photo_Filename': None,
                    'Status': 'No Photo'
                })
                time.sleep(self.delay)
                continue
            
            filename = f"{parcel_id}.jpg"
            filepath = os.path.join(self.output_dir, filename)
            
            if os.path.exists(filepath):
                print(f"  ⊘ Photo already exists: {filename}")
                results.append({
                    'Parcel_ID': parcel_id,
                    'Address': address,
                    'Zillow_URL': zillow_url,
                    'ZPID': zpid,
                    'Photo_Filename': filename,
                    'Status': 'Already Downloaded'
                })
            else:
                print(f"  Downloading photo...")
                if self.download_photo(photo_url, filepath):
                    print(f"  ✓ Downloaded: {filename}")
                    results.append({
                        'Parcel_ID': parcel_id,
                        'Address': address,
                        'Zillow_URL': zillow_url,
                        'ZPID': zpid,
                        'Photo_Filename': filename,
                        'Status': 'Success'
                    })
                else:
                    print(f"  ✗ Download failed")
                    results.append({
                        'Parcel_ID': parcel_id,
                        'Address': address,
                        'Zillow_URL': zillow_url,
                        'ZPID': zpid,
                        'Photo_Filename': None,
                        'Status': 'Download Failed'
                    })
            
            time.sleep(self.delay)
        
        results_df = pd.DataFrame(results)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        mapping_file = os.path.join(self.output_dir, f"photo_mapping_{timestamp}.csv")
        results_df.to_csv(mapping_file, index=False)
        
        print("\n" + "="*80)
        print("DOWNLOAD COMPLETE!")
        print("="*80)
        
        successful = len(results_df[results_df['Status'].isin(['Success', 'Already Downloaded'])])
        not_found = len(results_df[results_df['Status'] == 'Not Found'])
        no_photo = len(results_df[results_df['Status'] == 'No Photo'])
        failed = len(results_df[results_df['Status'] == 'Download Failed'])
        
        print(f"\nTotal properties: {len(results_df)}")
        print(f"Photos downloaded: {successful}")
        print(f"Not found on Zillow: {not_found}")
        print(f"No photo available: {no_photo}")
        print(f"Download failures: {failed}")
        print(f"\nOutput:")
        print(f"  Photos: {self.output_dir}/")
        print(f"  Mapping: {mapping_file}")
        print(f"\nReady to import into iasWorld!")
        
        return results_df

# ==============================================================================
# RUN THE DOWNLOADER
# ==============================================================================

print("Starting photo download...")
print(f"Excel file: {EXCEL_FILE}")
print(f"Output directory: {OUTPUT_DIR}")
print(f"Delay between requests: {DELAY} seconds")

downloader = ZillowPhotoCamaDownloader(output_dir=OUTPUT_DIR, delay=DELAY)
results = downloader.process_excel_file(EXCEL_FILE)

if results is not None:
    print("\n✓ All done! Photos are ready to import into iasWorld.")
    
    # Show summary
    print("\nSummary by status:")
    print(results['Status'].value_counts())
