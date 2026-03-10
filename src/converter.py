import pandas as pd
import json
import os
from thefuzz import fuzz, process
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

class ExcelConverter:
    def __init__(self, schema_path, config_path=None, log_callback=None):
        self.schema_path = schema_path
        self.config_path = config_path
        self.log_callback = log_callback
        self.schemas = self._load_schema()
        self.dropdown_data = self._load_tool_config()

    def _load_schema(self):
        try:
            with open(self.schema_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                # If wrapped: { "schemas": { ... } }
                if 'schemas' in data and isinstance(data['schemas'], dict):
                    return data['schemas']
                # If unwrapped: { "01": { ... }, "02": { ... } }
                return data
        except Exception as e:
            self.log(f"Lỗi load schema: {str(e)}")
            return {}

    def _load_tool_config(self):
        if not self.config_path or not os.path.exists(self.config_path):
            return {}
        try:
            with open(self.config_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                # Structure: { "dropdowns": { "code": [ { "key": "...", "value": "..." } ] } }
                dropdowns = data.get('dropdowns', {})
                # Normalize names (strip values, lowercase etc)
                normalized = {}
                for code, items in dropdowns.items():
                    normalized[code] = items
                return normalized
        except Exception as e:
            self.log(f"Lỗi load tool-config.json: {str(e)}")
            return {}

    def log(self, message):
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def fuzzy_match_columns(self, source_columns, target_columns, threshold=70):
        """
        Maps target column names to source column names using fuzzy matching.
        """
        mapping = {}
        for target in target_columns:
            # Clean target name (remove * and trailing spaces)
            clean_target = target.replace('*', '').strip().lower()
            
            best_match = None
            highest_score = 0
            
            for source in source_columns:
                clean_source = str(source).strip().lower()
                # Use token_sort_ratio for column headers
                score = fuzz.token_sort_ratio(clean_target, clean_source)
                
                if score > highest_score:
                    highest_score = score
                    best_match = source
            
            if highest_score >= threshold:
                mapping[target] = best_match
            else:
                mapping[target] = None
        
        return mapping

    def normalize_value(self, source_val, drop_down_code):
        """
        Normalize a cell value based on dropdown data.
        If '-' exists, it strictly returns the part after the last hyphen (removes parent).
        """
        if not source_val or pd.isna(source_val) or not drop_down_code:
            return source_val
            
        source_str = str(source_val).strip()
        if not source_str:
            return source_val
            
        options = self.dropdown_data.get(drop_down_code, [])

        # 1. Handle "Parent - Child" by prioritizing the last part
        dashes = ['-', '–', '—']
        found_dash = None
        for d in dashes:
            if d in source_str:
                found_dash = d
                break

        if found_dash:
            parts = source_str.split(found_dash)
            last_part = parts[-1].strip()
            
            # Check if this last_part matches any dropdown exactly (case-insensitive)
            # This ensures we get the "correctly cased" name from the dropdown if possible
            if options:
                last_part_lower = last_part.lower()
                for opt in options:
                    if opt.get('value', '').lower() == last_part_lower:
                        return opt['value']
            
            # If no exact match in dropdown, just return the cleaned last part as requested
            return last_part

        # 2. Logic if no dash: check for matching values in the whole string
        if not options:
            return source_str
            
        source_lower = source_str.lower()
        
        # Check Exact first
        for opt in options:
            if opt.get('value', '').lower() == source_lower:
                return opt['value']

        # Check Substring matches
        matches = []
        for opt in options:
            val = opt.get('value', '')
            if val and val.lower() in source_lower:
                matches.append(val)
        
        if matches:
            # Pick longest match
            matches.sort(key=len, reverse=True)
            return matches[0]

        # 3. Fallback to Fuzzy match
        best_match = None
        highest_score = 0
        for opt in options:
            std_val = opt.get('value', '')
            if not std_val: continue
            score = fuzz.token_set_ratio(source_str, std_val)
            if score > highest_score:
                highest_score = score
                best_match = std_val
        
        if highest_score >= 80:
            return best_match
            
        return source_val

    def find_header_and_data(self, df_raw, target_column_names, threshold=60):
        """
        Scans the dataframe for a row that most likely contains the header.
        Returns (header_row_index, best_mapping, best_score)
        """
        best_header_row = 0
        max_total_matches = 0
        best_mapping = {}

        # Scan first 40 rows for header
        for i in range(min(40, len(df_raw))):
            current_row = [str(x).strip() for x in df_raw.iloc[i].values]
            mapping = self.fuzzy_match_columns(current_row, target_column_names, threshold=threshold)
            
            # Count how many target columns were found in this row
            match_count = sum(1 for v in mapping.values() if v is not None)
            
            if match_count > max_total_matches:
                max_total_matches = match_count
                best_header_row = i
                best_mapping = mapping
            
            # If we found more than 40% of columns
            if max_total_matches > len(target_column_names) * 0.4:
                if max_total_matches > 15: # Good enough match
                    break

        return best_header_row, best_mapping, max_total_matches

    def convert(self, source_excel_path, output_dir, target_asset_code=None):
        if not self.schemas:
            self.log("❌ Không có schema để thực hiện chuyển đổi.")
            return

        # Filter schemas if a specific one is requested
        schemas_to_process = self.schemas
        if target_asset_code and target_asset_code != "Tất cả":
            if target_asset_code in self.schemas:
                schemas_to_process = {target_asset_code: self.schemas[target_asset_code]}
            else:
                # Try finding by name
                found = False
                for code, info in self.schemas.items():
                    if info.get('name') == target_asset_code:
                        schemas_to_process = {code: info}
                        found = True
                        break
                if not found:
                    self.log(f"⚠️ Không tìm thấy loại tài sản: {target_asset_code}")
                    return

        try:
            source_xl = pd.ExcelFile(source_excel_path)
        except Exception as e:
            self.log(f"❌ Không thể đọc file nguồn: {str(e)}")
            return

        source_sheets = source_xl.sheet_names
        self.log(f"📂 Sheet nguồn: {', '.join(source_sheets)}")
        
        output_filename = f"Converted_{os.path.basename(source_excel_path)}"
        output_path = os.path.join(output_dir, output_filename)
        
        sheets_written = 0
        
        # Mapping column names to their schema info for dropdown lookups
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for asset_code, schema_info in schemas_to_process.items():
                asset_name = schema_info.get('name', schema_info.get('assetName', asset_code))
                target_cols_info = schema_info.get('columns', [])
                target_column_names = [col['columnName'] for col in target_cols_info]
                
                # Create a map for dropdown lookups
                col_to_dropdown = {col['columnName']: col.get('dropDownCode') for col in target_cols_info}
                
                # 1. Flexible Sheet Matching
                matched_sheet = None
                for s in source_sheets:
                    if asset_code.lower() == s.lower() or asset_name.lower() == s.lower():
                        matched_sheet = s
                        break
                
                if not matched_sheet:
                    for s in source_sheets:
                        if fuzz.token_sort_ratio(asset_name.lower(), s.lower()) > 85:
                            matched_sheet = s
                            break

                common_names = ["template", "sheet1", "dữ liệu", "du lieu", "biên bản", "kiem ke"]
                if not matched_sheet:
                    for s in source_sheets:
                        if any(cn in s.lower() for cn in common_names):
                            matched_sheet = s
                            break

                if not matched_sheet and len(source_sheets) == 1:
                    matched_sheet = source_sheets[0]

                if not matched_sheet:
                    continue

                self.log(f"🔍 Đang tìm header cho '{asset_name}' trong sheet '{matched_sheet}'...")
                
                try:
                    df_raw = pd.read_excel(source_excel_path, sheet_name=matched_sheet, header=None)
                    if df_raw.empty:
                        continue

                    header_idx, mapping, match_score = self.find_header_and_data(df_raw, target_column_names)
                    if match_score < 3:
                        continue

                    self.log(f"   - ✅ Header dòng {header_idx + 1}. Khớp {match_score} cột.")

                    actual_headers = [str(x).strip() for x in df_raw.iloc[header_idx].values]
                    df_data = df_raw.iloc[header_idx + 1:].copy()
                    df_data.columns = actual_headers
                    
                    df_target = pd.DataFrame(columns=target_column_names)
                    for target_col in target_column_names:
                        source_col_name = mapping.get(target_col)
                        dropdown_code = col_to_dropdown.get(target_col)
                        
                        if source_col_name:
                            try:
                                col_data = df_data[source_col_name]
                                # If multiple cols with same name, take first
                                if isinstance(col_data, pd.DataFrame):
                                    col_data = col_data.iloc[:, 0]
                                
                                # Normalize if dropdown
                                if dropdown_code and self.dropdown_data:
                                    df_target[target_col] = col_data.apply(lambda x: self.normalize_value(x, dropdown_code))
                                else:
                                    df_target[target_col] = col_data
                            except Exception as e:
                                self.log(f"     [!] Lỗi cột '{target_col}': {str(e)}")
                                df_target[target_col] = None
                        else:
                            df_target[target_col] = None
                    
                    df_target.to_excel(writer, sheet_name=asset_name[:31], index=False)
                    sheets_written += 1
                    self.log(f"   - 📥 Chuyển {len(df_target)} records sang '{asset_name[:31]}'")

                except Exception as e:
                    self.log(f"   - ❌ Lỗi xử lý sheet '{matched_sheet}': {str(e)}")

            if sheets_written == 0:
                pd.DataFrame({"Thông báo": ["Không tìm thấy dữ liệu phù hợp."]}).to_excel(writer, sheet_name="NoMatchesFound")

        self.log(f"💾 Hoàn thành: {output_path}")
        return output_path
