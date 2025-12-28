import streamlit as st
import pandas as pd
import requests
from bs4 import BeautifulSoup
from collections import Counter
from io import BytesIO
import re
from docx import Document

# --- Cấu hình trang ---
st.set_page_config(page_title="Outline Research Tool", layout="wide")

# --- Custom CSS (Font Lexend, Màu sắc #FC6E20, Ẩn giao diện mặc định) ---
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Lexend:wght@300;400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Lexend', sans-serif;
        color: #333333;
    }
    
    /* Ẩn Header, Footer, Hamburger Menu của Streamlit */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    
    /* Tiêu đề chính */
    .main-title {
        color: #FC6E20;
        font-size: 2.5rem;
        font-weight: 700;
        text-align: center;
        margin-bottom: 10px;
    }
    
    .sub-desc {
        text-align: center;
        color: #666;
        margin-bottom: 30px;
    }

    /* Input Text Area */
    .stTextArea textarea {
        border: 1px solid #ddd;
        border-radius: 8px;
    }

    /* Nút bấm (Button) */
    div.stButton > button {
        background-color: #FC6E20;
        color: white;
        border: none;
        padding: 10px 24px;
        border-radius: 8px;
        font-weight: 600;
        width: 100%;
        transition: 0.3s;
    }
    div.stButton > button:hover {
        background-color: #e55e15;
        color: white;
        border: none;
    }
    div.stButton > button:focus {
        background-color: #FC6E20;
        color: white;
    }

    /* Kết quả Markdown box */
    .result-box {
        background-color: #f8f9fa;
        padding: 20px;
        border-radius: 10px;
        border: 1px solid #eee;
    }
    </style>
""", unsafe_allow_html=True)

# --- Hàm làm sạch HTML và lấy dữ liệu ---
def clean_and_extract(url):
    try:
        # Giả lập trình duyệt thật để tránh bị chặn
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
            'Accept-Language': 'vi-VN,vi;q=0.9,en-US;q=0.8,en;q=0.7'
        }
        response = requests.get(url.strip(), headers=headers, timeout=10)
        
        if response.status_code != 200:
            return None, f"Lỗi truy cập (Mã: {response.status_code})"

        soup = BeautifulSoup(response.content, 'lxml')

        # --- LÀM SẠCH HTML ---
        # Xóa các thẻ không mong muốn: menu, sidebar, footer, script, style
        tags_to_remove = [
            'nav', 'footer', 'aside', 'script', 'style', 'noscript', 'iframe',
            'header', '.sidebar', '#sidebar', '.menu', '#menu', '.footer', '#footer',
            '.related-posts', '.comments', '#comments'
        ]
        
        # Xóa theo thẻ
        for tag in soup(['nav', 'footer', 'aside', 'script', 'style', 'noscript', 'iframe']):
            tag.decompose()
            
        # Xóa theo class/id (heuristic đơn giản)
        for selector in ['.sidebar', '.menu', '.footer', '.related-posts', '.comments']:
            for element in soup.select(selector):
                element.decompose()

        # --- TRÍCH XUẤT ---
        # Title
        title = soup.title.string.strip() if soup.title else "No Title"
        
        # Meta Description
        meta_desc = ""
        meta_tag = soup.find('meta', attrs={'name': 'description'}) or soup.find('meta', attrs={'property': 'og:description'})
        if meta_tag:
            meta_desc = meta_tag.get('content', '').strip()

        # Headings (Chỉ lấy trong body đã làm sạch)
        headings = []
        for tag in soup.find_all(['h1', 'h2', 'h3']):
            text = tag.get_text(" ", strip=True)
            if text:
                headings.append({'tag': tag.name, 'text': text})

        return {
            'url': url,
            'title': title,
            'meta_description': meta_desc,
            'headings': headings
        }, None

    except Exception as e:
        return None, str(e)

# --- Hàm tạo file Word ---
def create_docx(data_list, recommended_h2):
    doc = Document()
    doc.add_heading('Outline Research Report', 0)
    
    # Phần đề xuất
    doc.add_heading('Recommended Outline (High Frequency H2)', level=1)
    for h2 in recommended_h2:
        doc.add_paragraph(f"- {h2}", style='List Bullet')
    
    doc.add_page_break()

    # Phần chi tiết
    doc.add_heading('Chi tiết đối thủ', level=1)
    for item in data_list:
        doc.add_heading(item['title'], level=2)
        doc.add_paragraph(f"URL: {item['url']}")
        doc.add_paragraph(f"Meta Description: {item['meta_description']}")
        doc.add_paragraph("Outline:")
        for h in item['headings']:
            indent = 0 if h['tag'] == 'h1' else (1 if h['tag'] == 'h2' else 2)
            p = doc.add_paragraph(f"{h['tag'].upper()}: {h['text']}")
            p.paragraph_format.left_indent = doc.styles['Normal'].paragraph_format.left_indent
            
    bio = BytesIO()
    doc.save(bio)
    return bio

# --- Hàm tạo file Excel (Thay cho CSV vì CSV không hỗ trợ Sheet) ---
def create_excel(data_list, recommended_h2):
    # Sheet 1: Outline Research
    research_rows = []
    for idx, item in enumerate(data_list, 1):
        # Gom H2, H3 thành chuỗi để hiển thị trong 1 ô
        h2_h3_text = "\n".join([f"{h['tag'].upper()}: {h['text']}" for h in item['headings'] if h['tag'] in ['h2', 'h3']])
        research_rows.append({
            'No.': idx,
            'URL': item['url'],
            'Title SEO': item['title'],
            'Headings (H2-H3)': h2_h3_text,
            'Meta description': item['meta_description']
        })
    df_research = pd.DataFrame(research_rows)

    # Sheet 2: Outline Recommend
    df_recommend = pd.DataFrame(recommended_h2, columns=['Recommended H2'])

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_research.to_excel(writer, sheet_name='Outline Research', index=False)
        df_recommend.to_excel(writer, sheet_name='Outline Recommend', index=False)
    
    return output

# --- UI CHÍNH ---
st.markdown('<div class="main-title">Outline Research Tool</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-desc">Tool chuyên dụng để quét Heading H1, H2, H3 của đối thủ</div>', unsafe_allow_html=True)

with st.form("research_form"):
    urls_input = st.text_area("Dán danh sách URL đối thủ (Mỗi dòng 1 link - Tối đa 10 URL)", height=150)
    submitted = st.form_submit_button("BẮT ĐẦU")

if submitted and urls_input:
    url_list = [u.strip() for u in urls_input.split('\n') if u.strip()]
    
    if len(url_list) > 10:
        st.warning("Vui lòng nhập tối đa 10 URL.")
        url_list = url_list[:10]

    if not url_list:
        st.error("Vui lòng nhập ít nhất 1 URL.")
    else:
        with st.spinner('Đang quét và phân tích dữ liệu...'):
            results = []
            all_h2s = []
            
            progress_bar = st.progress(0)
            
            for i, url in enumerate(url_list):
                data, error = clean_and_extract(url)
                if data:
                    results.append(data)
                    # Thu thập H2 để tìm trùng lặp
                    for h in data['headings']:
                        if h['tag'] == 'h2':
                            all_h2s.append(h['text'])
                else:
                    st.error(f"Lỗi URL {url}: {error}")
                
                progress_bar.progress((i + 1) / len(url_list))
            
            # Xử lý H2 lặp lại nhiều (Recommended Outline)
            # Lọc các H2 xuất hiện >= 2 lần, nếu không có thì hiển thị top phổ biến
            h2_counts = Counter(all_h2s)
            recommended_outline = [h2 for h2, count in h2_counts.most_common() if count > 1]
            if not recommended_outline: # Nếu không có cái nào lặp lại, lấy top 10 unique
                recommended_outline = list(dict.fromkeys(all_h2s))[:15]

            # --- HIỂN THỊ KẾT QUẢ ---
            st.divider()
            
            # 1. Recommended Outline
            st.subheader("📌 Đề xuất Outline (Dựa trên tần suất H2)")
            md_recommend = "\n".join([f"- {h}" for h in recommended_outline])
            st.code(md_recommend, language='markdown')
            
            # 2. Chi tiết từng trang
            st.subheader("📄 Chi tiết dữ liệu đối thủ")
            full_markdown_result = f"# OUTLINE RECOMMENDATION\n\n{md_recommend}\n\n---\n\n# CHI TIẾT ĐỐI THỦ\n\n"
            
            for res in results:
                with st.expander(f"{res['title']} ({res['url']})"):
                    st.write(f"**Meta Description:** {res['meta_description']}")
                    md_text = ""
                    for h in res['headings']:
                        prefix = "#" * int(h['tag'].replace('h', ''))
                        md_text += f"{prefix} {h['text']}\n"
                    st.markdown(md_text)
                    
                    full_markdown_result += f"## {res['title']}\n**URL:** {res['url']}\n**Desc:** {res['meta_description']}\n\n{md_text}\n---\n"

            # --- CÁC NÚT XUẤT FILE ---
            st.divider()
            col1, col2, col3 = st.columns(3)
            
            # Nút Copy (Sử dụng code block để user copy thủ công vì browser chặn copy trực tiếp từ python)
            with col1:
                st.info("Sao chép kết quả bên dưới:")
                
            # File Docx
            docx_file = create_docx(results, recommended_outline)
            with col2:
                st.download_button(
                    label="📄 Xuất file Word (.docx)",
                    data=docx_file.getvalue(),
                    file_name="outline_research.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
            
            # File Excel (Thay cho CSV để hỗ trợ nhiều Sheet)
            excel_file = create_excel(results, recommended_outline)
            with col3:
                st.download_button(
                    label="📊 Xuất file Excel (.xlsx)",
                    data=excel_file.getvalue(),
                    file_name="outline_research.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            # Hiển thị vùng copy raw text
            st.text_area("Raw Markdown (Ctrl+A, Ctrl+C để copy toàn bộ)", value=full_markdown_result, height=200)
