import streamlit as st
import json
from pptx import Presentation
from openai import OpenAI
import io

# 網頁標題與介紹
st.set_page_config(page_title="公司專用 AI 簡報自動化工具", layout="centered")
st.title("👔 公司專用 AI 簡報自動化工具")
st.write("上傳公司範本，輸入主題，一鍵生成符合公司規範的 PPTX 簡報。")

# 側邊欄：設定 API Key
with st.sidebar:
    st.header("🔑 設定")
    api_key = st.text_input("輸入 OpenAI API Key", type="password")
    model_choice = st.selectbox("選擇 AI 模型", ["gpt-4o", "gpt-4o-mini"])

# 主要填寫表單
uploaded_template = st.file_uploader("1. 上傳您的公司 PPTX 範本", type=["pptx"])
topic = st.text_area("2. 請輸入簡報主題或想產生的內容大綱", placeholder="例如：2026年第二季線上產品行銷策略報告...")
num_slides = st.slider("3. 預計生成的內文頁數 (不含封面)", min_value=3, max_value=12, value=5)

# 開始生成按鈕
if st.button("🚀 開始自動生成簡報"):
    if not api_key:
        st.error("請在左側輸入您的 OpenAI API Key！")
    elif not uploaded_template:
        st.error("請上傳公司的 PPTX 範本檔案！")
    elif not topic:
        st.error("請輸入簡報主題！")
    else:
        try:
            with st.spinner("AI 正在構思簡報內容並套用格式中... 請稍候..."):
                # 初始化 OpenAI 客戶端
                client = OpenAI(api_key=api_key)
                
                # 定義 AI 回傳的 JSON 結構 (確保格式絕對不會出錯)
                json_schema = {
                    "type": "object",
                    "properties": {
                        "title": {"type": "string", "description": "簡報大標題"},
                        "subtitle": {"type": "string", "description": "簡報副標題，包含匯報人或日期"},
                        "slides": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "slide_title": {"type": "string", "description": "這一頁投影片的標題"},
                                    "content": {"type": "string", "description": "這一頁的列點詳細內文，使用換行符號 \\n 來分隔各個要點"}
                                },
                                "required": ["slide_title", "content"],
                                "additionalProperties": False
                            }
                        }
                    },
                    "required": ["title", "subtitle", "slides"],
                    "additionalProperties": False
                }

                # 呼叫 OpenAI API
                response = client.chat.completions.create(
                    model=model_choice,
                    messages=[
                        {"role": "system", "content": f"你是一個專業的商業簡報秘書。請根據使用者的主題，生成一份邏輯嚴密、結構清晰的簡報內容。總共需要生成正好 {num_slides} 頁的內文。"},
                        {"role": "user", "content": topic}
                    ],
                    response_format={
                        "type": "json_schema",
                        "json_schema": {
                            "name": "presentation_response",
                            "strict": True,
                            "schema": json_schema
                        }
                    }
                )

                # 解析 AI 生成的 JSON 資料
                ai_data = json.loads(response.choices[0].message.content)
                
                # --- 開始處理 PPTX 自動填入 ---
                # 讀取使用者上傳的範本檔案
                template_bytes = uploaded_template.read()
                prs = Presentation(io.BytesIO(template_bytes))
                
                # 1. 處理封面頁 (假設範本的第一張投影片 [0] 就是封面)
                if len(prs.slides) > 0:
                    cover_slide = prs.slides[0]
                    # 嘗試填入封面標題與副標題 (通常 ID 0 為主標題，1 為副標題)
                    if len(cover_slide.placeholders) >= 1:
                        cover_slide.placeholders[0].text = ai_data["title"]
                    if len(cover_slide.placeholders) >= 2:
                        cover_slide.placeholders[1].text = ai_data["subtitle"]
                
                # 2. 獲取內文頁的版面配置 (假設範本中 index 1 是標準內文頁母片)
                # 如果您的範本內文頁在不同位置，可修改此處的數字
                try:
                    content_layout = prs.slide_layouts[1] 
                except IndexError:
                    content_layout = prs.slide_layouts[0]

                # 3. 循環生成每一頁內文
                for slide_info in ai_data["slides"]:
                    # 新增一頁投影片並套用內文母片
                    new_slide = prs.slides.add_slide(content_layout)
                    
                    # 填入內文頁標題 (預設佔位符 0)
                    if len(new_slide.placeholders) >= 1:
                        new_slide.placeholders[0].text = slide_info["slide_title"]
                    
                    # 填入內文列點內容 (預設佔位符 1)
                    if len(new_slide.placeholders) >= 2:
                        new_slide.placeholders[1].text = slide_info["content"]

                # 將記憶體中的 PPTX 轉為可下載的二進位檔案
                output_stream = io.BytesIO()
                prs.save(output_stream)
                output_stream.seek(0)
                
                st.success("🎉 簡報自動生成成功！")
                
                # 提供下載按鈕
                st.download_button(
                    label="📥 點擊下載產生的 PPTX 簡報檔案",
                    data=output_stream,
                    file_name=f"{ai_data['title']}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
                
        except Exception as e:
            st.error(f"生成過程中發生錯誤：{str(e)}")
