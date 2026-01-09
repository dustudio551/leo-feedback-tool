import pandas as pd
from PIL import Image
import re
import requests
import time
import concurrent.futures
from io import BytesIO
import xlsxwriter
import json
import os

# Configuration
INPUT_FILE = 'feedbacks.csv'
OUTPUT_FILE = 'leo_feedbacks_processed.xls'
ATHENA_LOG_FILE = 'leo_athen_log.csv'
DEBUG_LIMIT = 0 # Process all rows

# Athena Configuration
ATHENA_URL = "https://athena-internal.yuanfudao.com/odin-athena/api/prompt/flow/execute"
WORKSPACE_ID = "0898b9c4e1f45aa97fef150e245a3b3d"
FEATURE_ID = "47732221b3c0ea30fdabf57e6cbbcda8"

def load_data(file_path):
    """Load data from Excel file (masked as csv)"""
    try:
        df = pd.read_excel(file_path, engine='openpyxl')
        print(f"Successfully loaded {file_path} as Excel.")
        return df
    except Exception as e:
        print(f"Failed to load as Excel: {e}")
        try:
            # Try different encodings for CSV
            encodings = ['utf-8', 'gbk', 'gb18030']
            for encoding in encodings:
                try:
                    df = pd.read_csv(file_path, encoding=encoding)
                    print(f"Successfully loaded {file_path} as CSV with encoding {encoding}.")
                    return df
                except UnicodeDecodeError:
                    continue
            
            # If all fail
            raise Exception("Could not read CSV with utf-8, gbk, or gb18030 encodings.")
        except Exception as e_csv:
            raise Exception(f"Failed to load file: {e_csv}")

def extract_zip_from_description(df):
    """Extract zip URL from description and move to 'zip地址'"""
    pattern = r'(log:https://[^\s]+\.zip)'
    
    def process_row(row):
        desc = str(row.get('反馈描述', ''))
        match = re.search(pattern, desc)
        zip_url = None
        if match:
            zip_url = match.group(1).replace('log:', '')
            desc = desc.replace(match.group(1), '').strip()
            
        return desc, zip_url

    if 'zip地址' not in df.columns:
        df['zip地址'] = None
        
    results = df.apply(process_row, axis=1)
    df['反馈描述'] = [r[0] for r in results]
    df['zip地址'] = [r[1] for r in results]
    
    return df

def reorder_columns(df):
    """Reorder and add missing columns"""
    columns_order = [
         '反馈时间',
         '反馈分类', '问题分类', # Replaced '反馈类型' with '反馈分类'
         '详细描述',
         '空列3', '空列4', '空列5', '空列6',
         '反馈图片url1', '反馈图片url2', '反馈图片url3',
         '查询图片url',
         '反馈id', '设备id', '用户id', '版本', '手机品牌',
         '查询图片url_2',
         '反馈来源', '反馈类别', '反馈时间_2',
         'zip地址', '联系方式'
         # Removed '反馈分类' from end
    ]
    
    if '反馈描述' in df.columns:
        df.rename(columns={'反馈描述': '详细描述'}, inplace=True)
    
    for col in columns_order:
        if col == '查询图片url_2':
            if '查询图片url' in df.columns:
                df['查询图片url_2'] = df['查询图片url']
            else:
                 df['查询图片url_2'] = None
        elif col == '反馈时间_2':
            if '反馈时间' in df.columns:
                df['反馈时间_2'] = df['反馈时间']
            else:
                df['反馈时间_2'] = None
        elif col not in df.columns:
            df[col] = None
            
    return df[columns_order]


def call_athena(content, image_url):
    """Call Athena API"""
    headers = {
        "Content-Type": "application/json"
    }
    payload = {
        "athenaContext": {
            "ytkUserId": 0,
            "userId": "0",
            "appVersion": "0.0.0"
        },
        "workspace": WORKSPACE_ID,
        "feature": FEATURE_ID,
        "inputsMap": {
            "content": str(content) if content and str(content).lower() != 'nan' else "",
            "image": str(image_url) if pd.notna(image_url) and str(image_url).lower() != 'nan' else ""
        },
        "athenaEnv": 2,
        "draftCreator": "wangqianwenbj" 
    }

    try:
        response = requests.post(ATHENA_URL, headers=headers, json=payload, timeout=20)
        # return struct: (status, raw_response, parsed_content)
        if response.status_code == 200:
            data = response.json()
            if "lastNodeResponseContent" in data:
                return (200, json.dumps(data, ensure_ascii=False), data["lastNodeResponseContent"])
            else:
                return (200, json.dumps(data, ensure_ascii=False), None)
        else:
            return (response.status_code, response.text, None)
    except Exception as e:
        return (0, str(e), None)

def process_athena_batch(df):
    """Process Athena calls in parallel and log results"""
    print("Calling Athena API...")
    
    # Init log file
    log_data = []

    def process_one(idx, row):
        content = row.get('详细描述', '')
        image = row.get('反馈图片url1', '')
        status, raw, content_out = call_athena(content, image)
        return idx, status, raw, content_out

    results = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
        futures = {executor.submit(process_one, idx, row): idx for idx, row in df.iterrows()}
        for future in concurrent.futures.as_completed(futures):
            idx, status, raw, content_out = future.result()
            results[idx] = content_out
            log_data.append({
                'index': idx,
                'status': status,
                'raw_response': raw,
                'parsed_content': content_out
            })
            
    # Save log
    pd.DataFrame(log_data).to_csv(ATHENA_LOG_FILE, index=False)
    print(f"Athena log saved to {ATHENA_LOG_FILE}")

    # Apply results
    for idx, res in results.items():
        if res:
            parts = res.split('-', 1)
            if len(parts) >= 2:
                df.at[idx, '反馈分类'] = parts[0].strip()
                df.at[idx, '问题分类'] = parts[1].strip()
            else:
                 df.at[idx, '反馈分类'] = res.strip()
    return df

def download_image(url):
    """Download image as bytes with better robustness"""
    if not url:
        return None
        
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
    }
    
    # Retry logic
    for attempt in range(3):
        try:
            r = requests.get(url, headers=headers, timeout=30)
            if r.status_code == 200:
                return BytesIO(r.content)
            else:
                # 404 is likely permanent, don't retry immediately? Or strict retry? 
                # Retry 5xx, but maybe not 404. But for simplicity, retry all non-200 except strict 404?
                if r.status_code == 404:
                    print(f"Image 404: {url}")
                    return None
        except Exception as e:
            print(f"Attempt {attempt+1} failed for {url}: {e}")
            time.sleep(1)
            
    print(f"Failed to download after retries: {url}")
    return None

def save_excel_with_images(df, output_path):
    """Save dataframe to Excel with embedded images"""
    print(f"Saving to {output_path} with images...")
    
    if '反馈时间' in df.columns:
        df['反馈时间'] = df['反馈时间'].astype(str)
    if '反馈时间_2' in df.columns:
        df['反馈时间_2'] = df['反馈时间_2'].astype(str)

    # Create a copy for export where image columns are empty
    # This ensures that we don't have text behind the images, 
    # and if we fail to download, we explicitly write the text back.
    df_export = df.copy()
    
    img_cols = ['反馈图片url1', '反馈图片url2', '反馈图片url3', '查询图片url', '查询图片url_2']
    # Filter only columns that actually exist
    existing_img_cols = [col for col in img_cols if col in df.columns]
    
    for col in existing_img_cols:
        df_export[col] = ""

    writer = pd.ExcelWriter(output_path, engine='xlsxwriter')
    df_export.to_excel(writer, index=False, sheet_name='Feedback')
    
    workbook = writer.book
    worksheet = writer.sheets['Feedback']
    
    col_map = {col: df.columns.get_loc(col) for col in existing_img_cols}
    
    # Set column width for image columns
    for col_name, col_idx in col_map.items():
        worksheet.set_column(col_idx, col_idx, 20)
    
    # Add data validation for "反馈分类" (Column B, index 1)
    # Data is from row 1 (header is row 0) to len(df)
    last_row = len(df_export)
    if last_row > 0:
        worksheet.data_validation(1, 1, last_row, 1, {
            'validate': 'list',
            'source': ['检查', '批改', 'VIP', '练习', '内容', 'AI小猿', '练习听写识别', '练习语音识别', '其他', 'AI随时问', 'AI解题', '1v1讲解', '试卷', '天天练', '作文', '拍照翻译', '扫码搜书'],
        })
    
    IMAGE_HEIGHT_PX = 100
    
    for i, (idx, row) in enumerate(df.iterrows()):
        excel_row = i + 1 
        has_image = False
        
        for col_name, col_idx in col_map.items():
            raw_val = row.get(col_name)
            
            # Default to writing the raw value back if we don't insert an image
            # We assume if it's not a valid image URL, we should keep the data.
            should_restore_text = True
            
            if pd.notna(raw_val) and isinstance(raw_val, str):
                 urls = [u.strip() for u in str(raw_val).replace('\n', ' ').split(' ') if u.strip().startswith('http')]
                 if urls:
                     target_url = urls[0]
                     
                     image_data = download_image(target_url)
                     if image_data:
                         try:
                             # Using PIL to get dimensions
                             img = Image.open(image_data)
                             width, height = img.size
                             image_data.seek(0) # Reset stream
                             
                             aspect_ratio = width / height
                             target_height = IMAGE_HEIGHT_PX
                             target_width = int(target_height * aspect_ratio)
                             
                             # Options matching batch_insert_images.py logic
                             options = {
                                 'image_data': image_data,
                                 'x_scale': target_width / width,
                                 'y_scale': target_height / height,
                                 'positioning': 1,
                                 'url': target_url
                             }
                             
                             worksheet.insert_image(excel_row, col_idx, target_url, options)
                             has_image = True # Mark row as having image for height adjustment
                             should_restore_text = False # Image inserted successfully
                             
                         except Exception as e:
                             print(f"Failed to insert image: {e}")
            
            if should_restore_text:
                # If we didn't insert an image (no url, or failed download/insert), 
                # restore the original text so we don't lose data.
                # However, if raw_val is None/NaN, we don't need to write anything (it's already empty)
                if pd.notna(raw_val):
                    worksheet.write(excel_row, col_idx, raw_val)
        
        if has_image:
             # Set row height in points (approx 0.75 * px)
             worksheet.set_row(excel_row, IMAGE_HEIGHT_PX * 0.75) 

    writer.close()
    if isinstance(output_path, str):
        print(f"Saved successfully to {output_path}")
    else:
        print("Saved successfully to memory buffer.")

def process_feedback_data(df, summary_text="以上为1.1-1.7新增"):
    """
    Main processing logic reusable by web app
    """
    print("Extracting Zip URLs...")
    df = extract_zip_from_description(df)
    
    print("Reordering columns...")
    df = reorder_columns(df)
    
    print("Processing Athena Data...")
    df = process_athena_batch(df)
    
    print("Sorting data by Feedback Category (Column B) and Question Category (Column C)...")
    df = df.sort_values(by=['反馈分类', '问题分类'])
    
    # Append summary rows
    print("\nPreparing to add summary rows...")
    if not summary_text:
        summary_text = "以上为1.1-1.7新增"
        
    summary_categories = ['检查', '批改', 'VIP', '练习', '内容', 'AI小猿', '练习听写识别', '练习语音识别', '其他', 'AI随时问', 'AI解题', '1v1讲解', '试卷', '天天练', '作文', '拍照翻译', '扫码搜书']
    
    summary_rows = []
    for cat in summary_categories:
        # Create a row with all empty strings (to avoid "None" text in string conversion)
        row = {col: "" for col in df.columns}
        
        row['反馈时间'] = summary_text
        row['反馈分类'] = cat
        summary_rows.append(row)
        
    if summary_rows:
        print(f"Appending {len(summary_rows)} summary rows...")
        df_summary = pd.DataFrame(summary_rows)
        df = pd.concat([df, df_summary], ignore_index=True)
        
    return df

def main():
    print("Starting processing...")
    df = load_data(INPUT_FILE)
    
    # Slice for testing if needed
    if DEBUG_LIMIT and DEBUG_LIMIT > 0:
        print(f"Limiting to first {DEBUG_LIMIT} rows for testing.")
        df = df.head(DEBUG_LIMIT)
    
    summary_text = input("请输入第一列的内容 (默认: 以上为1.1-1.7新增): ").strip()
    
    df = process_feedback_data(df, summary_text)
    
    save_excel_with_images(df, OUTPUT_FILE)

if __name__ == "__main__":
    main()
