
import streamlit as st
import pandas as pd
import leo_feedbacks_process as processor
from io import BytesIO
import os

st.set_page_config(page_title="用户反馈处理工具", layout="wide")

st.title("用户反馈处理工具")

st.markdown("""
上传表格文件 (Excel/CSV)，工具将自动进行 Athena 分类、图片处理、并生成最终的 Excel 报告。
""")

# File Uploader
uploaded_file = st.file_uploader("上传文件", type=['xlsx', 'xls', 'csv'])

# User Input for Summary Text
summary_text = st.text_input("请输入汇总行第一列的内容 (默认: 以上为1.1-1.7新增)", value="以上为1.1-1.7新增")

if st.button("开始处理"):
    if uploaded_file is not None:
        try:
            with st.spinner("正在处理数据，请稍候..."):
                # Load data from the uploaded file object
                if uploaded_file.name.endswith('.csv'):
                    # Try different encodings
                    encodings = ['utf-8', 'gbk', 'gb18030']
                    df = None
                    for encoding in encodings:
                        try:
                            # Reset file pointer for each attempt
                            uploaded_file.seek(0)
                            df = pd.read_csv(uploaded_file, encoding=encoding)
                            break
                        except UnicodeDecodeError:
                            continue
                        except Exception:
                            continue
                    
                    if df is None:
                        # Fallback: Try reading as Excel (in case it's an xlsx renamed to csv)
                        try:
                            uploaded_file.seek(0)
                            df = pd.read_excel(uploaded_file, engine='openpyxl')
                        except Exception:
                            pass
                            
                    if df is None:
                        st.error("无法读取文件。即使尝试了 UTF-8/GBK 编码以及 Excel 格式读取均失败。")
                        st.stop()
                else:
                    df = pd.read_excel(uploaded_file)
                
                # Check for required columns or structure (optional but good practice)
                # But our script claims specific columns, load_data handles some loading logic.
                # However processor.load_data takes a path string. Here we have a file-like object.
                # So we did `pd.read_...` directly here which is fine.
                
                # Run the processing logic
                processed_df = processor.process_feedback_data(df, summary_text)
                
                # Save to BytesIO
                output = BytesIO()
                processor.save_excel_with_images(processed_df, output)
                output.seek(0)
                
                # Generate filename
                original_name = os.path.splitext(uploaded_file.name)[0]
                output_filename = f"{original_name}_processed.xls"
                
                st.success("处理完成！")
                
                st.download_button(
                    label="下载处理后的文件",
                    data=output,
                    file_name=output_filename,
                    mime="application/vnd.ms-excel"
                )
                
        except Exception as e:
            st.error(f"处理过程中发生错误: {e}")
            # print stack trace to console for debug
            import traceback
            traceback.print_exc()
    else:
        st.warning("请先上传文件。")
