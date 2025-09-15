import pandas as pd
import openpyxl
from openai import AsyncOpenAI
from typing import Dict, List
import os
import json

class FinancialModelAnalyzer:
    def __init__(self, api_key: str):
        self.client = AsyncOpenAI(api_key=api_key)

    async def analyze_with_openai(self, data: str, prompt: str) -> str:
        try:
            response = await self.client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[
                    {"role": "system", "content": "You are a financial analyst assistant."},
                    {"role": "user", "content": f"Here is the financial data:\n{data}\n\n{prompt}"}
                ],
                temperature=0.3
            )
            return response.choices[0].message.content
        except Exception as e:
            return f"Error in OpenAI API call: {str(e)}"

    async def sheet_name_with_openai(self, data: str, prompt: str) -> str:
        messages = [
            {"role": "system", "content": "You are a financial analyst assistant."},
            {"role": "user", "content": f"{prompt}:\n\n{data}"}
        ]
        try:
            response = await self.client.chat.completions.create(
                model="gpt-4o-mini",
                messages=messages,
                temperature=0.2
            )
            return response.choices[0].message.content
        except Exception as e:
            return f"Error in OpenAI API call: {str(e)}"

    def load_financial_model(self, file_path: str) -> Dict[str, pd.DataFrame]:
        excel_file = pd.ExcelFile(file_path)
        sheets = {}
        for sheet_name in excel_file.sheet_names:
            sheets[sheet_name] = pd.read_excel(file_path, sheet_name=sheet_name)
        return sheets

    def find_relevant_sheets(self, sheets: Dict[str, pd.DataFrame]) -> List[str]:
        strict_revenue_terms = ['revenue', 'revenues']
        strict_ebitda_terms = ['ebitda']
        strict_cashflow_terms = ['cash flow', 'cashflow']
        
        lenient_revenue_terms = ['revenue', 'revenues', 'income', 'sales']
        lenient_ebitda_terms = ['ebitda', 'operating income', 'operating profit']
        lenient_cashflow_terms = ['cash flow', 'cashflow', 'cash flows', 'cashflows', 'cf']
        
        def contains_terms(df: pd.DataFrame, terms: List[str]) -> bool:
            full_text = ' '.join(str(x) for x in df.values.flatten()).lower()
            return any(term.lower() in full_text for term in terms)
        
        def count_numeric_cells(df: pd.DataFrame) -> int:
            numeric_count = df.select_dtypes(include=['int64', 'float64']).count().sum()
            for col in df.select_dtypes(include=['object']):
                try:
                    pd.to_numeric(df[col], errors='coerce').count()
                    numeric_count += df[col].notna().sum()
                except:
                    continue
            return numeric_count
        
        def find_sheets_with_terms(revenue_terms, ebitda_terms, cashflow_terms):
            substantial_sheets = {
                name: df for name, df in sheets.items() 
                if count_numeric_cells(df) >= 50
            }
            return [
                sheet_name for sheet_name, df in substantial_sheets.items()
                if (contains_terms(df, revenue_terms) or 
                    contains_terms(df, ebitda_terms) or 
                    contains_terms(df, cashflow_terms))
            ]
        
        print("Attempting strict search...")
        relevant_sheets = find_sheets_with_terms(
            strict_revenue_terms,
            strict_ebitda_terms,
            strict_cashflow_terms
        )
        
        if not relevant_sheets:
            print("No sheets found with strict search. Trying lenient search...")
            relevant_sheets = find_sheets_with_terms(
                lenient_revenue_terms,
                lenient_ebitda_terms,
                lenient_cashflow_terms
            )
        
        print(f"Found relevant sheets: {relevant_sheets}")
        return relevant_sheets

    async def analyze_financial_model(self, file_path: str) -> Dict[str, any]:
        """Main function to analyze financial model and return metrics"""
        sheets = self.load_financial_model(file_path)
        relevant_sheet_names = self.find_relevant_sheets(sheets)
        
        # Initialize default response with zeros for database
        default_metrics = {
            'revenues': '{"Y1": 0, "Y2": 0, "Y3": 0, "Y4": 0, "Y5": 0, "Y6": 0, "Y7": 0, "Y8": 0, "Y9": 0, "Y10": 0}',
            'ebitda': '{"Y1": 0, "Y2": 0, "Y3": 0, "Y4": 0, "Y5": 0, "Y6": 0, "Y7": 0, "Y8": 0, "Y9": 0, "Y10": 0}',
            'net_income': '{"Y1": 0, "Y2": 0, "Y3": 0, "Y4": 0, "Y5": 0, "Y6": 0, "Y7": 0, "Y8": 0, "Y9": 0, "Y10": 0}',
            'cash_flow': '{"Y1": 0, "Y2": 0, "Y3": 0, "Y4": 0, "Y5": 0, "Y6": 0, "Y7": 0, "Y8": 0, "Y9": 0, "Y10": 0}'
        }
        
        # Initialize response with error messages for frontend
        response = {
            'metrics': default_metrics.copy(),
            'errors': []
        }
        
        if not relevant_sheet_names:
            response['errors'].append("No relevant financial sheets found in the model")
            return response
        
        if len(relevant_sheet_names) == 1:
            revenue_sheet_name = relevant_sheet_names[0]
        else:
            prompt = "You are receiving a list of sheet names from an xlsx financial model. We want to extract the aggregate revenues of the company/project. For this please select the sheet name from the provided, comma separated list that most likely contains the aggregate revenues among the sheet names you are provided with. This task is deterministic, so don't provide any additional commentary, words, or characters and ONLY return a full sheet name from the given list. Do not return any sheet name that is not on the list."
            revenue_sheet_name = await self.sheet_name_with_openai(", ".join(relevant_sheet_names), prompt)
            print(f"Selected sheet name: {revenue_sheet_name}")
        
        for sheet_name, df in sheets.items():
            if sheet_name == revenue_sheet_name:
                # Convert all datetime columns and values to ISO strings
                for col in df.columns:
                    if pd.api.types.is_datetime64_any_dtype(df[col]):
                        df[col] = df[col].dt.strftime('%Y-%m-%dT%H:%M:%S')
                # Also handle any object columns with datetime/date values
                for col in df.select_dtypes(include=['object']).columns:
                    df[col] = df[col].apply(lambda x: x.isoformat() if hasattr(x, 'isoformat') else x)
                data_json = df.to_dict(orient="records")
                data_str = json.dumps(data_json)
                prompts = [
                    "The following data is in JSON format. What are the project revenues per year? Extract the revenues that the entire project generates for each operating year. It's important to obtain annual and not monthly values, so make sure to find the right sheet for this. If the model includes multiple projects, we want to find the cells with the aggregated revenues for all projects. Carefully analyze all row names and do not simply use the first row that matches the metric. The row names may vary or the metric may be split across several rows; always select the most factually correct and total value for each metric, even if the row name is not an exact match. Return exclusively a json in the format: '{[year]: [revenue], [year+1]: [revenue], ...}' and nothing else. This is a deterministic task, if you are not able to generate the json and return exclusively it, simply return 'NA' and nothing else.",
                    "The following data is in JSON format. What is the project EBITDA per year? Extract the EBITDA that the entire project generates for each operating year. It's important to obtain annual and not monthly values. If the model includes multiple projects, we want to find the cells with the aggregated EBITDA for all projects. Carefully analyze all row names and do not simply use the first row that matches the metric. The row names may vary or the metric may be split across several rows; always select the most factually correct and total value for each metric, even if the row name is not an exact match. Return exclusively a json in the format: '{[year]: [ebitda], [year+1]: [ebitda], ...}' and nothing else. This is a deterministic task, if you are not able to generate the json and return exclusively it, simply return 'NA' and nothing else.",
                    "The following data is in JSON format. What is the project Net Income per year? Extract the Net Income that the entire project generates for each operating year. It's important to obtain annual and not monthly values. If the model includes multiple projects, we want to find the cells with the aggregated Net Income for all projects. Carefully analyze all row names and do not simply use the first row that matches the metric. The row names may vary or the metric may be split across several rows; always select the most factually correct and total value for each metric, even if the row name is not an exact match. Return exclusively a json in the format: '{[year]: [net_income], [year+1]: [net_income], ...}' and nothing else. This is a deterministic task, if you are not able to generate the json and return exclusively it, simply return 'NA' and nothing else.",
                    "The following data is in JSON format. What is the project Free Cash Flow (or Net Cash Flow) per year? Extract the FCF/NCF that the entire project generates for each operating year. It's important to obtain annual and not monthly values. If the model includes multiple projects, we want to find the cells with the aggregated cash flows for all projects. Carefully analyze all row names and do not simply use the first row that matches the metric. The row names may vary or the metric may be split across several rows; always select the most factually correct and total value for each metric, even if the row name is not an exact match. Return exclusively a json in the format: '{[year]: [cash_flow], [year+1]: [cash_flow], ...}' and nothing else. This is a deterministic task, if you are not able to generate the json and return exclusively it, simply return 'NA' and nothing else."
                ]
                
                metrics = ['revenues', 'ebitda', 'net_income', 'cash_flow']
                metric_names = {
                    'revenues': 'Revenue',
                    'ebitda': 'EBITDA',
                    'net_income': 'Net Income',
                    'cash_flow': 'Cash Flow'
                }
                
                for metric, prompt in zip(metrics, prompts):
                    try:
                        analysis = await self.analyze_with_openai(data_str, prompt)
                        clean_analysis = self.clean_json_response(analysis)
                        print(f"Analysis for {metric}: {clean_analysis}")
                        
                        if clean_analysis == "NA" or clean_analysis == "Error":
                            response['metrics'][metric] = default_metrics[metric]
                            response['errors'].append(f"Could not extract {metric_names[metric]} data from the model")
                        else:
                            response['metrics'][metric] = clean_analysis
                            
                    except Exception as e:
                        response['metrics'][metric] = default_metrics[metric]
                        response['errors'].append(f"Error processing {metric_names[metric]}: {str(e)}")
        
        return response

    def clean_json_response(self, response: str) -> str:
        """Extract JSON content from AI response by finding content between first { and last }"""
        if not response or not isinstance(response, str):
            return "NA"
        
        start_idx = response.find('{')
        end_idx = response.rfind('}')
        
        if start_idx == -1 or end_idx == -1:
            return "NA"
            
        return response[start_idx:end_idx + 1]

