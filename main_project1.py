import pandas as pd
import numpy as np
import requests
from datetime import datetime, timedelta
import openpyxl
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference, BarChart
from openpyxl.chart.axis import DateAxis
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
import os

warnings.filterwarnings('ignore')

class FinancialDataAutomation:
    def __init__(self, api_key=None):
        self.api_key = api_key
        self.data = {}
        
    def fetch_stock_data(self, symbol, period="1mo"):
        """
        Fetch historical stock data from Yahoo Finance API
        """
        if symbol in self.data:
            print(f"Using cached data for {symbol}")
            return self.data[symbol]
        
        try:
            url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"
            params = {
                "range": period,
                "interval": "1d",
                "includePrePost": "false"
            }
            headers = {"Authorization": f"Bearer {self.api_key}"} if self.api_key else {}
            response = requests.get(url, params=params, headers=headers)
            response.raise_for_status()  # Raises an HTTPError for bad responses
            data = response.json()

            if 'chart' not in data or 'result' not in data['chart'] or not data['chart']['result']:
                print(f"Error: No data returned for {symbol}. Check symbol or API response.")
                return None

            # Extract timestamps and convert to datetime
            timestamps = data['chart']['result'][0].get('timestamp', [])
            if not timestamps:
                print(f"Error: No timestamp data for {symbol}.")
                return None
            dates = [datetime.fromtimestamp(ts) for ts in timestamps]
            
            # Extract OHLC data
            quotes = data['chart']['result'][0].get('indicators', {}).get('quote', [{}])[0]
            if not quotes:
                print(f"Error: No quote data for {symbol}.")
                return None
            
            # Create DataFrame
            df = pd.DataFrame({
                'Date': dates,
                'Open': quotes['open'],
                'High': quotes['high'],
                'Low': quotes['low'],
                'Close': quotes['close'],
                'Volume': quotes['volume']
            })
            
            # Calculate additional metrics
            df['Daily_Return'] = df['Close'].pct_change() * 100
            df['SMA_20'] = df['Close'].rolling(window=20).mean()
            df['SMA_50'] = df['Close'].rolling(window=50).mean()
            
            self.data[symbol] = df
            print(f"Successfully fetched data for {symbol}")
            return df
            
        except Exception as e:
            print(f"Error fetching data for {symbol}: {str(e)}")
            return None
    
    def fetch_multiple_stocks(self, symbols, period="1mo"):
        """
        Fetch data for multiple stock symbols
        """
        valid_periods = ["1d", "5d", "1mo", "3mo", "6mo", "1y", "2y", "5y", "10y", "ytd", "max"]
        if period not in valid_periods:
            print(f"Invalid period: {period}. Valid options: {valid_periods}")
            return
        for symbol in symbols:
            self.fetch_stock_data(symbol, period)
    
    def calculate_technical_indicators(self, df):
        """
        Calculate additional technical indicators
        """
        if df.empty or len(df) < 50:
            print("Insufficient data for technical indicators.")
            return df

        # RSI (Relative Strength Index)
        delta = df['Close'].diff()
        gain = (delta.where(delta > 0, 0)).rolling(window=14).mean()
        loss = (-delta.where(delta < 0, 0)).rolling(window=14).mean()
        rs = gain / loss.where(loss != 0, np.inf)  # Avoid division by zero
        df['RSI'] = 100 - (100 / (1 + rs.where(np.isfinite(rs), 0)))
        
        # MACD (Moving Average Convergence Divergence)
        exp12 = df['Close'].ewm(span=12, adjust=False).mean()
        exp26 = df['Close'].ewm(span=26, adjust=False).mean()
        df['MACD'] = exp12 - exp26
        df['MACD_Signal'] = df['MACD'].ewm(span=9, adjust=False).mean()
        df['MACD_Histogram'] = df['MACD'] - df['MACD_Signal']
        
        # Bollinger Bands
        df['BB_Middle'] = df['Close'].rolling(window=20).mean()
        bb_std = df['Close'].rolling(window=20).std()
        df['BB_Upper'] = df['BB_Middle'] + (bb_std * 2)
        df['BB_Lower'] = df['BB_Middle'] - (bb_std * 2)
        
        return df.fillna(0)  # Replace NaN with 0 or use another strategy
    
    def perform_trend_analysis(self, df):
        """
        Perform trend analysis on the financial data
        """
        analysis = {}
        
        if df.empty or len(df) < 2:
            return analysis  # Insufficient data
        
        # Price trend
        recent_price = df['Close'].iloc[-1]
        old_price = df['Close'].iloc[0]
        price_change = ((recent_price - old_price) / old_price) * 100
        analysis['price_trend'] = {
            'direction': 'up' if price_change > 0 else 'down',
            'percentage': round(price_change, 2),
            'current_price': round(recent_price, 2)
        }
        
        # Volume trend
        avg_volume = df['Volume'].mean()
        recent_volume = df['Volume'].iloc[-1]
        volume_change = ((recent_volume - avg_volume) / avg_volume) * 100 if avg_volume != 0 else 0
        analysis['volume_trend'] = {
            'direction': 'above average' if volume_change > 0 else 'below average',
            'percentage': round(volume_change, 2),
            'current_volume': int(recent_volume),
            'average_volume': int(avg_volume)
        }
        
        # Moving average trend
        if 'SMA_20' in df.columns and 'SMA_50' in df.columns and len(df) >= 50:
            sma_20 = df['SMA_20'].iloc[-1]
            sma_50 = df['SMA_50'].iloc[-1]
            analysis['moving_avg_trend'] = {
                'sma_20_vs_price': 'above' if sma_20 > recent_price else 'below',
                'sma_50_vs_price': 'above' if sma_50 > recent_price else 'below',
                'sma_20_vs_sma_50': 'above' if sma_20 > sma_50 else 'below'
            }
        
        # RSI analysis
        if 'RSI' in df.columns and not pd.isna(df['RSI'].iloc[-1]):
            rsi = df['RSI'].iloc[-1]
            rsi_status = 'overbought' if rsi > 70 else 'oversold' if rsi < 30 else 'neutral'
            analysis['rsi_analysis'] = {
                'value': round(rsi, 2),
                'status': rsi_status
            }
        
        return analysis
    
    def generate_excel_report(self, filename="financial_report.xlsx"):
        """
        Generate Excel report with data, analysis, and visualizations
        """
        if os.path.exists(filename):
            print(f"Warning: {filename} already exists and will be overwritten.")
        
        if not self.data:
            print("No data available. Please fetch data first.")
            return
        
        # Create a new workbook
        wb = Workbook()
        
        # Remove default sheet
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])
        
        # Create summary sheet
        summary_ws = wb.create_sheet("Summary")
        summary_ws.sheet_view.showGridLines = False
        
        # Add title and timestamp
        summary_ws.merge_cells('A1:D1')
        title_cell = summary_ws['A1']
        title_cell.value = "Financial Data Analytics Report"
        title_cell.font = Font(size=16, bold=True)
        title_cell.alignment = Alignment(horizontal='center')
        
        summary_ws['A3'] = "Report Generated:"
        summary_ws['B3'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        summary_ws['A5'] = "Symbol"
        summary_ws['B5'] = "Current Price"
        summary_ws['C5'] = "Price Change %"
        summary_ws['D5'] = "Trend"
        summary_ws['E5'] = "RSI"
        summary_ws['F5'] = "RSI Status"
        
        row = 6
        for symbol, df in self.data.items():
            if df is None or df.empty:
                print(f"Skipping {symbol}: No valid data available.")
                continue
            analysis = self.perform_trend_analysis(df)
            
            summary_ws[f'A{row}'] = symbol
            summary_ws[f'B{row}'] = analysis.get('price_trend', {}).get('current_price', 'N/A')
            if 'price_trend' in analysis:
                summary_ws[f'C{row}'] = analysis['price_trend']['percentage'] / 100
                summary_ws[f'C{row}'].number_format = '0.00%'
                
                # Add trend indicator
                if analysis['price_trend']['direction'] == 'up':
                    summary_ws[f'D{row}'] = "↑ Up"
                    summary_ws[f'D{row}'].font = Font(color="00FF00")  # Green
                else:
                    summary_ws[f'D{row}'] = "↓ Down"
                    summary_ws[f'D{row}'].font = Font(color="FF0000")  # Red
                
            # Add RSI data
            if 'rsi_analysis' in analysis:
                summary_ws[f'E{row}'] = analysis['rsi_analysis']['value']
                summary_ws[f'F{row}'] = analysis['rsi_analysis']['status']
                
                # Color code RSI status
                if analysis['rsi_analysis']['status'] == 'overbought':
                    summary_ws[f'F{row}'].font = Font(color="FF0000")
                elif analysis['rsi_analysis']['status'] == 'oversold':
                    summary_ws[f'F{row}'].font = Font(color="00FF00")
            
            row += 1
        
        # Format summary table headers
        for cell in summary_ws[5]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
        
        # Create individual sheets for each symbol with data and charts
        for symbol, df in self.data.items():
            if df is None or df.empty:
                continue
            ws = wb.create_sheet(symbol)
            
            # Add title
            ws.merge_cells('A1:L1')
            title_cell = ws['A1']
            title_cell.value = f"{symbol} Financial Data"
            title_cell.font = Font(size=14, bold=True)
            title_cell.alignment = Alignment(horizontal='center')
            
            # Write data to sheet
            start_row = 3  # Header row
            for r in dataframe_to_rows(df.round(2), index=False, header=True):
                ws.append(r)
            
            # Format header row
            for cell in ws[start_row]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="EEEEEE", end_color="EEEEEE", fill_type="solid")
            
            # Create price chart if enough data
            if len(df) > 1:
                price_chart = LineChart()
                price_chart.title = f"{symbol} Price Movement"
                price_chart.style = 12
                price_chart.y_axis.title = "Price"
                price_chart.x_axis.title = "Date"
                price_chart.width = 30
                price_chart.height = 15
                
                data = Reference(ws, min_col=5, min_row=start_row, max_col=5, max_row=start_row + len(df))
                dates = Reference(ws, min_col=1, min_row=start_row + 1, max_row=start_row + len(df))
                price_chart.add_data(data, titles_from_data=True)
                price_chart.set_categories(dates)
                
                ws.add_chart(price_chart, "M3")
                
                # Create volume chart
                volume_chart = BarChart()
                volume_chart.title = f"{symbol} Trading Volume"
                volume_chart.style = 11
                volume_chart.y_axis.title = "Volume"
                volume_chart.x_axis.title = "Date"
                volume_chart.width = 30
                volume_chart.height = 15
                
                vol_data = Reference(ws, min_col=6, min_row=start_row, max_col=6, max_row=start_row + len(df))
                volume_chart.add_data(vol_data, titles_from_data=True)
                volume_chart.set_categories(dates)
                
                ws.add_chart(volume_chart, "M25")
                
                # Add technical indicators if available
                if 'RSI' in df.columns:
                    rsi_chart = LineChart()
                    rsi_chart.title = f"{symbol} RSI"
                    rsi_chart.style = 13
                    rsi_chart.y_axis.title = "RSI"
                    rsi_chart.x_axis.title = "Date"
                    rsi_chart.width = 30
                    rsi_chart.height = 15
                    
                    rsi_col = df.columns.get_loc('RSI') + 1
                    rsi_data = Reference(ws, min_col=rsi_col, min_row=start_row, 
                                         max_col=rsi_col, max_row=start_row + len(df))
                    rsi_chart.add_data(rsi_data, titles_from_data=True)
                    rsi_chart.set_categories(dates)
                    
                    ws.add_chart(rsi_chart, "A" + str(len(df) + 10))
        
        # Create analysis sheet with trends
        analysis_ws = wb.create_sheet("Trend Analysis")
        analysis_ws.sheet_view.showGridLines = False
        
        analysis_ws.merge_cells('A1:D1')
        title_cell = analysis_ws['A1']
        title_cell.value = "Detailed Trend Analysis"
        title_cell.font = Font(size=16, bold=True)
        title_cell.alignment = Alignment(horizontal='center')
        
        row = 3
        for symbol, df in self.data.items():
            if df is None or df.empty:
                continue
            analysis = self.perform_trend_analysis(df)
            
            analysis_ws.merge_cells(f'A{row}:D{row}')
            title_cell = analysis_ws[f'A{row}']
            title_cell.value = f"Analysis for {symbol}"
            title_cell.font = Font(size=12, bold=True)
            title_cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            row += 1
            
            # Price analysis
            if 'price_trend' in analysis:
                analysis_ws[f'A{row}'] = "Price Trend:"
                analysis_ws[f'B{row}'] = f"{analysis['price_trend']['direction'].capitalize()} by {analysis['price_trend']['percentage']}%"
                if analysis['price_trend']['direction'] == 'up':
                    analysis_ws[f'B{row}'].font = Font(color="00FF00")
                else:
                    analysis_ws[f'B{row}'].font = Font(color="FF0000")
                row += 1
            
            # Volume analysis
            if 'volume_trend' in analysis:
                analysis_ws[f'A{row}'] = "Volume Trend:"
                analysis_ws[f'B{row}'] = f"{analysis['volume_trend']['direction'].capitalize()} by {abs(analysis['volume_trend']['percentage'])}%"
                row += 1
            
            # RSI analysis
            if 'rsi_analysis' in analysis:
                analysis_ws[f'A{row}'] = "RSI Analysis:"
                analysis_ws[f'B{row}'] = f"{analysis['rsi_analysis']['value']} ({analysis['rsi_analysis']['status']})"
                if analysis['rsi_analysis']['status'] == 'overbought':
                    analysis_ws[f'B{row}'].font = Font(color="FF0000")
                elif analysis['rsi_analysis']['status'] == 'oversold':
                    analysis_ws[f'B{row}'].font = Font(color="00FF00")
                row += 1
            
            # Moving average analysis
            if 'moving_avg_trend' in analysis:
                analysis_ws[f'A{row}'] = "Moving Averages:"
                analysis_ws[f'B{row}'] = f"Price is {analysis['moving_avg_trend']['sma_20_vs_price']} 20-day SMA"
                analysis_ws[f'C{row}'] = f"Price is {analysis['moving_avg_trend']['sma_50_vs_price']} 50-day SMA"
                analysis_ws[f'D{row}'] = f"20-day SMA is {analysis['moving_avg_trend']['sma_20_vs_sma_50']} 50-day SMA"
                row += 1
            
            row += 1  # Add spacing between symbols
        
        # Save the workbook
        wb.save(filename)
        print(f"Report generated successfully: {filename}")
        
        return filename

# Example usage
if __name__ == "__main__":
    # Initialize the automation tool
    financial_tool = FinancialDataAutomation()
    
    # Fetch data for multiple stocks
    symbols = ["AAPL", "MSFT", "GOOGL"]
    print("Fetching financial data...")
    financial_tool.fetch_multiple_stocks(symbols, period="3mo")
    
    # Calculate technical indicators for each stock
    for symbol in symbols:
        if symbol in financial_tool.data and financial_tool.data[symbol] is not None:
            financial_tool.data[symbol] = financial_tool.calculate_technical_indicators(
                financial_tool.data[symbol]
            )
    
    # Generate Excel report
    print("Generating Excel report...")
    report_filename = financial_tool.generate_excel_report("financial_analysis_report.xlsx")
    
    print(f"Financial analysis complete! Report saved as {report_filename}")