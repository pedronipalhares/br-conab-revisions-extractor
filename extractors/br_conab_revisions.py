"""
Brazil CONAB Crop Revisions Data Extractor

This module extracts data from CONAB's crop survey revisions, including area 
and production data for various crops across different harvest seasons.
"""

import requests
import logging
import time
from bs4 import BeautifulSoup
import re
import os
import sys
from pathlib import Path
import urllib3
import json
import pandas as pd
import io
import concurrent.futures
from datetime import datetime, timedelta

# Add the parent directory to the Python path
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from offline_io import track_run, record_series  # noqa: E402
OFFLINE_ENABLED = True

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Disable SSL warnings
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

class ConabSurveyExtractor:
    """Extracts data from CONAB's crop survey revisions"""
    
    def __init__(self):
        """Initialize the extractor"""
        self.base_url = 'https://www.gov.br/conab/pt-br/atuacao/informacoes-agropecuarias/safras/safra-de-graos/boletim-da-safra-de-graos/boletim-da-safra-de-graos'
        self.session = requests.Session()
        self.session.verify=True  # Disable SSL verification
        
        # Set up headers to mimic a browser
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'en-US,en;q=0.5',
            'Connection': 'keep-alive',
        }
        
        # Create cache directory
        self.cache_dir = Path('extractors/cache/conab')
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.survey_cache_file = self.cache_dir / 'survey_data.json'
        
        # Define commodities to extract - exact sheet names in CONAB Excel files
        self.commodities = [
            'Algodao em Pluma', 'Arroz Total', 'Feijão Total', 
            'Milho 1a', 'Milho 2a', 'Milho 3a', 'Soja',
            'Sorgo', 'Canola', 'Cevada', 'Trigo'  # Added additional crops
        ]
        
        # For multithreading
        self.max_workers = min(32, os.cpu_count() * 4)  # Optimize based on CPU cores
        
    def _cache_results(self, data):
        """Cache the survey data results"""
        with open(self.survey_cache_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
        logger.info(f"Cached survey data to {self.survey_cache_file}")
        
    def _load_cached_results(self):
        """Load cached survey data if available"""
        if self.survey_cache_file.exists():
            try:
                with open(self.survey_cache_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                logger.info(f"Loaded cached survey data from {self.survey_cache_file}")
                return data
            except Exception as e:
                logger.warning(f"Error loading cached data: {e}")
        return None
        
    def _cache_excel_file(self, survey_number, harvest_years, content):
        """Cache downloaded Excel file"""
        try:
            # Create a filename based on survey number and harvest year
            cache_file = self.cache_dir / f"survey_{survey_number}_{harvest_years.replace('/', '-')}.xlsx"
            with open(cache_file, 'wb') as f:
                f.write(content)
            logger.info(f"Cached Excel file for survey {survey_number} ({harvest_years})")
            return cache_file
        except Exception as e:
            logger.error(f"Error caching Excel file: {e}")
            return None
            
    def _get_cached_excel_file(self, survey_number, harvest_years):
        """Get cached Excel file if available"""
        try:
            cache_file = self.cache_dir / f"survey_{survey_number}_{harvest_years.replace('/', '-')}.xlsx"
            if cache_file.exists():
                logger.info(f"Using cached Excel file for survey {survey_number} ({harvest_years})")
                return cache_file
        except Exception as e:
            logger.warning(f"Error checking cached Excel file: {e}")
        return None
        
    def find_surveys(self):
        """Find all survey data tables available on CONAB's website"""
        # Check for cached data first
        cached_data = self._load_cached_results()
        if cached_data:
            # Check cache freshness (no older than 1 day)
            if 'timestamp' in cached_data and (time.time() - cached_data['timestamp'] < 86400):
                logger.info("Using cached survey data (less than 1 day old)")
                return cached_data['surveys']
        
        try:
            # Get the main safras page
            logger.info(f"Accessing main survey page: {self.base_url}")
            response = self.session.get(self.base_url, headers=self.headers, timeout=30)
            response.raise_for_status()
            
            main_soup = BeautifulSoup(response.text, 'html.parser')
            
            # Find all survey sections
            survey_sections = []
            
            # Look for h2 or h3 elements containing "Levantamento" and "Safra"
            for heading in main_soup.find_all(['h2', 'h3']):
                text = heading.get_text(strip=True)
                if 'levantamento' in text.lower() and 'safra' in text.lower():
                    logger.info(f"Found survey heading: {text}")
                    
                    # Extract survey number
                    survey_num_match = re.search(r'(\d+)[.°ºo]?\s*levantamento', text, re.IGNORECASE)
                    survey_num = survey_num_match.group(1) if survey_num_match else "Unknown"
                    
                    # Extract harvest year
                    harvest_match = re.search(r'safra\s+(\d{4})[/-](\d{2,4})', text, re.IGNORECASE)
                    harvest_years = "Unknown"
                    if harvest_match:
                        year1 = int(harvest_match.group(1))
                        year2 = int(harvest_match.group(2))
                        if year2 < 100:  # Convert 2-digit year to 4-digit
                            year2 = 2000 + year2
                        harvest_years = f"{year1}/{year2}"
                    
                    # Find the parent element that contains both the heading and the links
                    parent = heading.parent
                    
                    # Find data table links in this section
                    data_links = []
                    
                    # Look for links containing "Tabela de dados"
                    for link in parent.find_all('a'):
                        link_text = link.get_text(strip=True)
                        href = link.get('href', '')
                        
                        if 'tabela' in link_text.lower() and 'dados' in link_text.lower():
                            logger.info(f"Found data table link: {href} - {link_text}")
                            data_links.append({
                                'url': href,
                                'text': link_text
                            })
                    
                    # If we found data links, add this survey to our list
                    if data_links:
                        # Calculate harvest years for both actual and forecast
                        year1 = int(harvest_years.split('/')[0])
                        year2 = int(harvest_years.split('/')[1])
                        harvest_forecast = f"{year1}/{year2}"
                        harvest_actual = f"{year1-1}/{year1}"
                        
                        survey_sections.append({
                            'survey_number': survey_num,
                            'harvest_years': harvest_years,
                            'harvest_actual': harvest_actual,
                            'harvest_forecast': harvest_forecast,
                            'heading_text': text,
                            'data_links': data_links
                        })
            
            # Save results to cache
            cache_data = {
                'timestamp': time.time(),
                'surveys': survey_sections
            }
            self._cache_results(cache_data)
            
            # Print all found data table links
            print("\n===== DATA TABLE LINKS =====")
            for idx, survey in enumerate(survey_sections, 1):
                print(f"{idx}. {survey['heading_text']} (Survey: {survey['survey_number']}, Harvest: {survey['harvest_years']})")
                for link_idx, link in enumerate(survey['data_links'], 1):
                    print(f"   {link_idx}. {link['text']}")
                    print(f"      URL: {link['url']}")
                print()
                
            return survey_sections
            
        except Exception as e:
            logger.error(f"Error finding data tables: {str(e)}")
            import traceback
            logger.error(traceback.format_exc())
            return []
    
    def download_excel_file(self, url):
        """Download Excel file from a given URL"""
        try:
            logger.info(f"Downloading file from {url}")
            
            response = self.session.get(url, headers=self.headers, timeout=30, verify=True)
            response.raise_for_status()
            
            # Check if it's an Excel file by looking at content type
            content_type = response.headers.get('Content-Type', '')
            
            if 'excel' in content_type.lower() or 'spreadsheet' in content_type.lower() or url.endswith('.xlsx') or url.endswith('.xls'):
                logger.info(f"Successfully downloaded Excel file from {url}")
                return response.content
            
            # If we're on a webpage, try to find Excel file links
            soup = BeautifulSoup(response.text, 'html.parser')
            excel_link = None
            
            # Look for download links
            for link in soup.find_all('a'):
                href = link.get('href', '')
                if href.endswith('.xlsx') or href.endswith('.xls'):
                    excel_link = href
                    logger.info(f"Found Excel file link: {excel_link}")
                    break
            
            if excel_link:
                # Make sure URL is absolute
                if not excel_link.startswith('http'):
                    if excel_link.startswith('/'):
                        excel_link = 'https://www.gov.br' + excel_link
                    else:
                        base_url = '/'.join(url.split('/')[:-1])
                        excel_link = f"{base_url}/{excel_link.lstrip('/')}"
                
                # Download the Excel file
                logger.info(f"Downloading Excel file from {excel_link}")
                excel_response = self.session.get(excel_link, headers=self.headers, timeout=30, verify=True)
                excel_response.raise_for_status()
                return excel_response.content
            
            # As a last resort, try to read the content as an Excel file
            try:
                pd.read_excel(io.BytesIO(response.content))
                logger.info(f"Content appears to be a valid Excel file")
                return response.content
            except Exception:
                logger.warning(f"Content from {url} is not a valid Excel file")
                return None
                
        except Exception as e:
            logger.error(f"Error downloading from {url}: {e}")
            return None
    
    def process_excel_file(self, excel_content, survey_number, harvest_actual, harvest_forecast):
        """Process Excel file content to extract crop data following the established format
        
        Args:
            excel_content: Excel file content as bytes
            survey_number: Survey number (e.g., 8)
            harvest_actual: Actual harvest year string (e.g., "2022/23")
            harvest_forecast: Forecast harvest year string (e.g., "2023/24")
            
        Returns:
            DataFrame with extracted data or empty DataFrame if extraction fails
        """
        try:
            logger.info(f"Processing Excel file for survey {survey_number} (Actual: {harvest_actual}, Forecast: {harvest_forecast})")
            
            # Create file buffer from content
            excel_buffer = io.BytesIO(excel_content)
            
            # Use xlrd for better performance on Excel files
            try:
                # List all sheets in the Excel file
                xls = pd.ExcelFile(excel_buffer)
                available_sheets = xls.sheet_names
                logger.info(f"Available sheets: {available_sheets}")
            except Exception as e:
                logger.error(f"Error reading Excel file: {e}")
                return pd.DataFrame()
            
            df_list = []
            
            # Process each commodity in parallel
            def process_commodity(commodity):
                try:
                    logger.info(f"Processing {commodity} sheet")
                    
                    # See if this sheet exists in the Excel file
                    matched_sheets = [s for s in available_sheets if s == commodity or s.lower() == commodity.lower()]
                    
                    if not matched_sheets:
                        logger.warning(f"Sheet for {commodity} not found")
                        return None
                        
                    sheet_name = matched_sheets[0]
                    
                    # Read the sheet - create a new BytesIO per thread to avoid seek conflicts
                    df = pd.read_excel(io.BytesIO(excel_content), sheet_name=sheet_name)
                    
                    # Debug: Display the first few rows
                    logger.info(f"First 5 rows of {sheet_name}:\n{df.head(5).to_string()}")
                    
                    # Make sure the first column (state/region) has uppercase values to make pattern matching easier
                    if len(df.columns) > 0:
                        df[df.columns[0]] = df[df.columns[0]].astype(str).str.upper()
                    
                    # Find the start of the data - look for 'NORTE' which marks the beginning of state data
                    try:
                        # Find the first row where the first column contains 'NORTE' 
                        norte_rows = df[df[df.columns[0]].str.contains('NORTE', na=False)].index
                        if not norte_rows.empty:
                            indexcut = norte_rows[0]
                            logger.info(f"Found 'NORTE' at index {indexcut}")
                            df = df.iloc[indexcut:]
                        else:
                            logger.warning(f"Couldn't find 'NORTE' row in {sheet_name}")
                            return None
                    except Exception as e:
                        logger.error(f"Error finding data start: {e}")
                        return None
                    
                    # Keep only the first 10 columns which should contain the state, area, and production data
                    df = df.iloc[:, :10]
                    
                    # Set column names according to the expected structure
                    try:
                        df.columns = ['State', 'AreaActual', 'AreaEstimated', 'VarArea',
                                      'YieldActual', 'YieldEstimated', 'VarYield',
                                      'ProductionActual', 'ProductionEstimated', 'VarProduction']
                    except Exception as e:
                        logger.error(f"Error setting column names: {e}")
                        return None
                    
                    # Filter for state rows (typically 2-letter state codes) and where AreaActual > 0
                    try:
                        # Convert to numeric columns only once and directly
                        numeric_cols = ['AreaActual', 'AreaEstimated', 'ProductionActual', 'ProductionEstimated']
                        for col in numeric_cols:
                            df[col] = pd.to_numeric(df[col], errors='coerce')
                        
                        # Use vectorized operations for better performance
                        mask = (df['State'].str.len() <= 2) & (df['AreaActual'] > 0)
                        df = df.loc[mask]
                        
                        if df.empty:
                            logger.warning(f"No valid state rows found in {sheet_name}")
                            return None
                    except Exception as e:
                        logger.error(f"Error filtering state rows: {e}")
                        return None
                    
                    # Keep only the columns we need
                    df = df[['State', 'AreaActual', 'AreaEstimated', 'ProductionActual', 'ProductionEstimated']]
                    
                    # Add metadata
                    df['PoolNumber'] = survey_number
                    df['ActualHarvest'] = harvest_actual
                    df['EstimatedHarvest'] = harvest_forecast
                    df['Crop'] = commodity
                    
                    logger.info(f"Successfully processed {commodity}, found {len(df)} state rows")
                    return df
                        
                except Exception as e:
                    logger.error(f"Error processing {commodity}: {e}")
                    import traceback
                    logger.error(traceback.format_exc())
                    return None
            
            # Use ThreadPoolExecutor for parallel processing of commodities
            with concurrent.futures.ThreadPoolExecutor(max_workers=min(len(self.commodities), 7)) as executor:
                futures = {executor.submit(process_commodity, commodity): commodity for commodity in self.commodities}
                
                for future in concurrent.futures.as_completed(futures):
                    commodity = futures[future]
                    try:
                        result = future.result()
                        if result is not None:
                            df_list.append(result)
                    except Exception as e:
                        logger.error(f"Error processing {commodity}: {e}")
            
            # Combine all commodity data
            if df_list:
                # Use more efficient concat with specified axis for better performance
                result_df = pd.concat(df_list, axis=0, ignore_index=True)
                
                # Create actuals and forecast datasets
                actuals = result_df[['State', 'AreaActual', 'ProductionActual', 'PoolNumber', 'ActualHarvest', 'Crop', 'EstimatedHarvest']].copy()
                actuals.columns = ['State', 'Area', 'Production', 'PoolNumber', 'Harvest', 'Crop', 'PoolName']
                actuals['Type'] = 'Actuals'
                
                forecast = result_df[['State', 'AreaEstimated', 'ProductionEstimated', 'PoolNumber', 'EstimatedHarvest', 'Crop']].copy()
                forecast.columns = ['State', 'Area', 'Production', 'PoolNumber', 'Harvest', 'Crop']
                forecast['Type'] = 'Forecast'
                forecast['PoolName'] = forecast['Harvest']
                
                # Combine the two datasets
                final_df = pd.concat([actuals, forecast], axis=0, ignore_index=True)
                
                logger.info(f"Total rows extracted: {len(final_df)}")
                return final_df
            else:
                logger.warning(f"No data extracted from survey {survey_number}")
                return pd.DataFrame()
                
        except Exception as e:
            logger.error(f"Error processing Excel file: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return pd.DataFrame()
    
    def _download_and_process_survey(self, survey):
        """Download and process a single survey - for parallel execution"""
        try:
            survey_num = survey['survey_number']
            harvest_years = survey['harvest_years']
            harvest_actual = survey['harvest_actual']
            harvest_forecast = survey['harvest_forecast']
            
            # Try to get cached Excel file first
            cache_file = self._get_cached_excel_file(survey_num, harvest_years)
            
            if cache_file:
                with open(cache_file, 'rb') as f:
                    excel_content = f.read()
            else:
                # Download Excel file
                if survey['data_links']:
                    url = survey['data_links'][0]['url']
                    excel_content = self.download_excel_file(url)
                    
                    if excel_content:
                        # Cache the file
                        self._cache_excel_file(survey_num, harvest_years, excel_content)
                    else:
                        logger.warning(f"Could not download Excel file for survey {survey_num}")
                        return pd.DataFrame()
                else:
                    logger.warning(f"No data links found for survey {survey_num}")
                    return pd.DataFrame()
            
            # Process the Excel file
            return self.process_excel_file(excel_content, survey_num, harvest_actual, harvest_forecast)
        except Exception as e:
            logger.error(f"Error processing survey {survey.get('survey_number', 'unknown')}: {e}")
            return pd.DataFrame()
            
    def extract(self, max_surveys=None):
        """Extract data from CONAB surveys
        
        Args:
            max_surveys: Maximum number of surveys to process
            
        Returns:
            DataFrame with extracted data
        """
        start_time = time.time()
        try:
            # Find all surveys
            surveys = self.find_surveys()
            
            if not surveys:
                logger.error("No surveys found")
                return pd.DataFrame()
                
            # Limit to most recent surveys
            surveys = surveys[:max_surveys] if max_surveys else surveys
            logger.info(f"Processing {len(surveys)} most recent surveys")
            
            # Use ThreadPoolExecutor for parallel downloading and processing
            all_data = []
            
            with concurrent.futures.ThreadPoolExecutor(max_workers=min(len(surveys), self.max_workers)) as executor:
                future_to_survey = {executor.submit(self._download_and_process_survey, survey): survey for survey in surveys}
                
                for future in concurrent.futures.as_completed(future_to_survey):
                    survey = future_to_survey[future]
                    try:
                        df = future.result()
                        if not df.empty:
                            all_data.append(df)
                    except Exception as e:
                        logger.error(f"Error processing survey {survey.get('survey_number', 'unknown')}: {e}")
            
            # Combine all data
            if all_data:
                # Use more efficient concat with chunksize
                final_df = pd.concat(all_data, axis=0, ignore_index=True)
                logger.info(f"Total extracted records: {len(final_df)}")
                logger.info(f"Data extraction completed in {time.time() - start_time:.2f} seconds")
                return final_df
            else:
                logger.warning("No data extracted from any survey")
                return pd.DataFrame()
                
        except Exception as e:
            logger.error(f"Error extracting data: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return pd.DataFrame()
            
    def save(self, df, filename='BR_CONAB_REVISIONS.csv'):
        """Save extracted data to a CSV file"""
        if df.empty:
            logger.warning("No data to save")
            return
            
        try:
            # Use the correct datasets directory path
            from import_utils import get_datasets_dir
            output_dir = get_datasets_dir()
            output_dir.mkdir(exist_ok=True)
            
            # Save the file - use compression for larger files
            output_file = output_dir / filename
            df.to_csv(output_file, index=False)
            logger.info(f"Data saved to {output_file}")
        except Exception as e:
            logger.error(f"Error saving data: {e}")
            
def run():
    """Run the extractor"""
    start_time = time.time()
    logger.info("Starting CONAB survey data extraction")

    with track_run("br_conab_revisions") as stats:
        extractor = ConabSurveyExtractor()
        df = extractor.extract(max_surveys=None)  # Process all available surveys
        extractor.save(df)

        if df is not None and not df.empty:
            # Revisions have no true time axis — each row is a (PoolNumber, Harvest)
            # snapshot. Synthesize a date so the primary key (series_id, date, dims)
            # stays unique: year = harvest start year, month = PoolNumber.
            work = df.copy()
            work["_year"] = work["Harvest"].astype(str).str[:4].astype(int)
            work["_month"] = pd.to_numeric(work["PoolNumber"], errors="coerce").fillna(1).astype(int).clip(1, 12)
            work["date"] = pd.to_datetime(dict(year=work["_year"], month=work["_month"], day=1))

            # Melt so Area and Production become separate rows with dims.metric.
            long = work.melt(
                id_vars=["date", "State", "Crop", "PoolNumber", "Harvest", "PoolName", "Type"],
                value_vars=["Area", "Production"],
                var_name="metric",
                value_name="value",
            ).dropna(subset=["value"])
            long["dims"] = long.apply(
                lambda r: {
                    "state":       r["State"],
                    "crop":        r["Crop"],
                    "pool_number": int(r["PoolNumber"]) if pd.notna(r["PoolNumber"]) else None,
                    "harvest":     r["Harvest"],
                    "pool_name":   r["PoolName"],
                    "type":        r["Type"],
                    "metric":      r["metric"],
                },
                axis=1,
            )
            long = long[["date", "value", "dims"]]
            result = record_series(long, series_id="BR_CONAB_REVISIONS", run_id=stats["run_id"])
            stats["rows_written"] += result.rows_written
            stats["rows_added"]   += result.rows_added
            stats["rows_revised"] += result.rows_revised
            logger.info(
                f"Offline BR_CONAB_REVISIONS: wrote {result.rows_written}, "
                f"added {result.rows_added}, revised {result.rows_revised}"
            )

        execution_time = time.time() - start_time
        logger.info(f"Extraction completed in {execution_time:.2f} seconds")

        return df

if __name__ == "__main__":
    run() 