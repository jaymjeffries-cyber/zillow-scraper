"""
Zillow Photo Downloader for CAMA Import
Downloads main Zillow photo for properties to upload into iasWorld

Usage:
    python download_photos_for_cama.py value_mismatches.xlsx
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
import sys


class ZillowPhotoCamaDownloader:
    """
    Simple downloader for Zillow photos to import into CAMA
    """
    
    def __init__(self, output_dir="cama_photos", delay=2):
        """
        Initialize downloader
        
        Args:
            output_dir: Directory to save photos
            delay: Delay between requests (seconds)
        """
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
        """Find property on Zillow and return URL"""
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
        """Extract Zillow Property ID from URL"""
        match = re.search(r'/(\d+)_zpid', url)
        return match.group(1) if match else 'unknown'
    
    def get_main_photo_url(self, listing_url):
        """Get main photo URL from listing page"""
        try:
            response = self.session.get(listing_url, timeout=10)
            response.raise_for_status()
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # Extract from NextJS data
            scripts = soup.find_all('script', {'id': '__NEXT_DATA__'})
            for script in scripts:
                try:
                    data = json.loads(script.string)
                    if 'props' in data and 'pageProps' in data['props']:
                        page_props = data['props']['pageProps']
                        
                        # Try different paths to photos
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
        """Download photo to file"""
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
        """Format full address from Excel row"""
        address = str(row['Address']).strip()
        city = str(row['City']).strip()
        state = 'OH' if pd.isna(row.get('State')) else str(row['State']).strip()
        zip_code = str(int(row['Zip'])) if not pd.isna(row['Zip']) else ''
        return f"{address}, {city}, {state} {zip_code}"
    
    def process_excel_file(self, excel_file):
        """
        Process Excel file and download photos
        
        Args:
            excel_file: Path to Excel file with property data
            
        Returns:
            DataFrame with results
        """
        print("\n" + "="*80)
        print("ZILLOW PHOTO DOWNLOADER FOR CAMA IMPORT")
        print("="*80)
        print(f"Input file: {excel_file}")
        print(f"Output directory: {self.output_dir}")
        
        # Read Excel
        try:
            df = pd.read_excel(excel_file)
            print(f"✓ Loaded {len(df)} rows")
        except Exception as e:
            print(f"✗ Error reading file: {e}")
            return None
        
        # Remove duplicates by Parcel_ID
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
            
            # Search Zillow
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
            
            # Get photo URL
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
            
            # Download photo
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
        
        # Create results DataFrame
        results_df = pd.DataFrame(results)
        
        # Save mapping file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        mapping_file = os.path.join(self.output_dir, f"photo_mapping_{timestamp}.csv")
        results_df.to_csv(mapping_file, index=False)
        
        # Summary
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
        
        print(f"\nPhoto files named by Parcel ID:")
        print(f"  Example: {parcel_id}.jpg")
        
        print(f"\nReady to import into iasWorld!")
        
        return results_df


def main():
    """Main function"""
    
    if len(sys.argv) < 2:
        print("\nUsage: python download_photos_for_cama.py <excel_file> [output_dir] [delay]")
        print("\nExamples:")
        print("  python download_photos_for_cama.py value_mismatches.xlsx")
        print("  python download_photos_for_cama.py value_mismatches.xlsx cama_photos")
        print("  python download_photos_for_cama.py value_mismatches.xlsx cama_photos 3")
        print("\nArguments:")
        print("  excel_file  - Path to Excel file with property data")
        print("  output_dir  - Directory to save photos (default: cama_photos)")
        print("  delay       - Delay between requests in seconds (default: 2)")
        return
    
    excel_file = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else "cama_photos"
    delay = float(sys.argv[3]) if len(sys.argv) > 3 else 2
    
    if not os.path.exists(excel_file):
        print(f"\nError: File not found: {excel_file}")
        return
    
    downloader = ZillowPhotoCamaDownloader(output_dir=output_dir, delay=delay)
    results = downloader.process_excel_file(excel_file)
    
    if results is not None:
        print("\n✓ All done! Photos are ready to import into iasWorld.")


if __name__ == "__main__":
    main()
