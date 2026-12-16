import io
import json
import os
import tempfile
import time
import urllib.parse
from docx import Document
from dotenv import load_dotenv
from google import genai
import openpyxl
import pandas as pd
import streamlit as st

load_dotenv()
st.set_page_config(page_title="AI 法拍與土地智慧管理系統 V5.1", layout="wide")
st.title("🏠 AI 法拍與土地智慧管理系統 (V5.1 精準地圖定位版)")

saved_key = os.getenv("GEMINI_API_KEY")
if saved_key:
    api_key = saved_key
    st.success("✅ 已自動載入雲端金鑰｜內建：批次分析、農地/山坡地法規檢核、銀行貸款評估、投標試算器")
else:
    api_key = st.text_input("🔑 請輸入 Gemini API Key：", type="password")

uploaded_files = st.file_uploader(
    "📄 拖曳或點擊上傳多份法拍公告 / 鑑價報告 / 掃描謄本 (可一次全選多個 PDF)",
    type=["pdf"],
    accept_multiple_files=True,
)


def generate_with_retry(client, uploaded_file_obj, prompt, status_placeholder):
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3.5-flash"]
    for attempt in range(3):
        current_model = models_to_try[attempt % len(models_to_try)]
        try:
            return client.models.generate_content(
                model=current_model, contents=[uploaded_file_obj, prompt]
            )
        except Exception as e:
            if any(k in str(e) for k in ["503", "429", "UNAVAILABLE"]):
                wait_sec = (attempt + 1) * 4
                status_placeholder.warning(
                    f"⚠️ 伺服器尖峰塞車，{wait_sec} 秒後切換 {current_model} 自動重試..."
                )
                time.sleep(wait_sec)
            else:
                raise e
    raise Exception("Google 伺服器目前極度忙碌，請稍候 1 分鐘再試。")
if uploaded_files:
    st.info(f"📂 目前已載入 **{len(uploaded_files)}** 份文件準備分析")
    if st.button("🚀 開始批次 AI 深度分析、法規檢核與投標試算", type="primary"):
        if not api_key:
            st.warning("請先設定 Secrets 或在上方貼上 Gemini API Key！")
        else:
            client = genai.Client(api_key=api_key)
            all_records, detailed_reports = [], []
            progress_bar = st.progress(0)
            status_text = st.empty()

            for idx, uploaded_file in enumerate(uploaded_files):
                status_text.text(f"⏳ 正在分析第 {idx + 1}/{len(uploaded_files)} 份：{uploaded_file.name}...")
                try:
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_file:
                        tmp_file.write(uploaded_file.read())
                        tmp_path = tmp_file.name
                    uploaded_gemini_file = client.files.upload(file=tmp_path)
                    os.remove(tmp_path)

                    prompt = """
                    請扮演台灣資深法拍屋投資、土地開發與不動產法務專家（熟悉都市計畫與非都市土地法規）。
                    請檢視這份法拍公告／鑑價報告／謄本 PDF 的每一頁，並嚴格以純 JSON 回傳以下欄位（無資料請填「未載明」，數字欄位填純數字）：
                    {
                        "案號": "例如：113年度司執字第16641號",
                        "拍別": "例如：第1拍 / 第2拍 / 應買",
                        "開標日期": "例如：116年1月7日",
                        "縣市區域": "例如：新竹市東區 / 新竹縣橫山鄉",
                        "地址或地號": "完整門牌地址或地段地號",
                        "地圖搜尋關鍵字": "只提取第一個最主要的純門牌地址（例如：新竹市仁愛街126巷10號），嚴格禁止包含甲標、乙標、樓層、括號或第二個地址",
                        "土地使用分區屬性": "都市建地 / 非都市農牧用地 / 林業用地 / 山坡地保育區 / 丙種建築用地 / 未載明",
                        "農地與山坡地法規檢核": "檢核農用證明(農發條例31條)、套繪管制、三七五減租、水保限制；一般建物填「一般都市建物，無農地限制」",
                        "估算總坪數數字": 25.5,
                        "總底價顯示": "例如：2,770,000元",
                        "總底價數字": 2770000,
                        "保證金": "例如：554,000元",
                        "點交狀態": "點交 / 不點交 / 部分點交（簡述原因）",
                        "銀行法拍代墊款評估": "評估銀行承作意願（高-一般點交成屋 / 極低-持分拍賣或純農地需準備全額現金）",
                        "尾款與點交時程提醒": "得標後7日內須繳清全部尾款，並預估點交或協調搬遷時程",
                        "核心風險與陷阱": "條列關鍵風險（持分拍賣、無分管契約、佔用鄰地、增建、海砂/凶宅/優先購買權等）",
                        "專家投資建議": "一句話總結進場建議與注意事項",
                        "完整詳細報告": "條列式 Markdown 撰寫完整的六大項專業分析報告"
                    }
                    請只輸出純 JSON 字串，不要包含 ```json 標記。
                    """

                    response = generate_with_retry(client, uploaded_gemini_file, prompt, status_text)
                    raw_text = response.text.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
                    data = json.loads(raw_text)

                    map_query = data.get("地圖搜尋關鍵字") or data.get("地址或地號", "")
                    if map_query and map_query != "未載明":
                        clean_query = map_query.split("；")[0].split(";")[0].strip()
                        encoded_loc = urllib.parse.quote(clean_query)
                        map_url = f"https://google.com{encoded_loc}"
                    else:
                        map_url = ""

                    price_num = float(data.get("總底價數字", 0) or 0)
                    area_num = float(data.get("估算總坪數數字", 0) or 0)
                    unit_price_str = f"{round((price_num / 10000) / area_num, 2)} 萬/坪" if (price_num > 0 and area_num > 0) else "需人工核算"

                    all_records.append({
                        "檔案名稱": uploaded_file.name,
                        "案號": data.get("案號", "未載明"),
                        "拍別": data.get("拍別", "未載明"),
                        "開標日期": data.get("開標日期", "未載明"),
                        "縣市區域": data.get("縣市區域", "未載明"),
                        "地址或地號": data.get("地址或地號", "未載明"),
                        "Google地圖定位": map_url,
                        "使用分區屬性": data.get("土地使用分區屬性", "未載明"),
                        "總底價": data.get("總底價顯示", "未載明"),
                        "底價單價": unit_price_str,
                        "保證金": data.get("保證金", "未載明"),
                        "點交狀態": data.get("點交狀態", "未載明"),
                        "銀行代墊款評估": data.get("銀行法拍代墊款評估", "未載明"),
                        "農地與山坡地法規檢核": data.get("農地與山坡地法規檢核", "未載明"),
                        "核心風險與陷阱": data.get("核心風險與陷阱", "未載明"),
                        "專家投資建議": data.get("專家投資建議", "未載明"),
                        "_price_num": price_num,
                        "_area_num": area_num,
                        "_timeline": data.get("尾款與點交時程提醒", "得標後 7 日內須繳清全部尾款。"),
                    })
                    detailed_reports.append({"filename": uploaded_file.name, "report": data.get("完整詳細報告", "")})
                    if idx < len(uploaded_files) - 1:
                        time.sleep(1.5)
                except Exception as e:
                    st.error(f"❌ 檔案 {uploaded_file.name} 解析失敗：{e}")
                progress_bar.progress((idx + 1) / len(uploaded_files))

            status_text.text("🎉 全部檔案深度分析與法規檢核完成！")
            st.session_state["v5_records"] = all_records
            st.session_state["v5_reports"] = detailed_reports
if st.session_state.get("v5_records"):
    st.divider()
    st.subheader("📊 法拍物件結構化比較與法規檢核總表")
    full_df = pd.DataFrame(st.session_state["v5_records"])
    display_df = full_df[[c for c in full_df.columns if not c.startswith("_")]]

    st.dataframe(
        display_df,
        column_config={"Google地圖定位": st.column_config.LinkColumn("地圖定位", display_text="📍 開啟 Google 地圖")},
        use_container_width=True,
    )

    st.info(
        "🗺️ **土地開發快捷圖資查詢系統：**\n\n"
        "- **全國土地使用分區查詢：** https://nlma.gov.tw"
        "- **國土測繪圖資e商城：** https://moi.gov.tw"
        "- **國土測繪圖資服務雲：** https://nlsc.gov.tw"
        "- **內政部實價登錄查詢：** https://moi.gov.tw"
    )

    st.divider()
    st.subheader("🧮 投標出價、稅費利潤試算器 & 7日尾款資金檢核")
    selected_file = st.selectbox("👇 請選擇要進行投標試算的案件：", options=full_df["檔案名稱"].tolist())
    row = full_df[full_df["檔案名稱"] == selected_file].iloc[0]

    c1, c2 = st.columns([1.2, 1])
    with c1:
        st.markdown("#### 1️⃣ 調整投標參數與行情假設")
        base_wan = st.number_input("法院拍賣底價（萬元）", 1.0, value=float(round(row["_price_num"] / 10000, 1) if row["_price_num"] > 0 else 500.0), step=10.0)
        area = st.number_input("計算總坪數（建坪或地坪，坪）", 0.1, value=float(row["_area_num"] if row["_area_num"] > 0 else 30.0), step=1.0)
        markup = st.slider("預計加價搶標成數（%）", 0, 50, 5, 1)
        market_unit = st.number_input("參考實價登錄市價行情（萬元/坪）", 1.0, value=round((base_wan / area) * 1.25, 1), step=0.5)
        extra_cost = st.number_input("預估隱藏成本（契稅、規費、搬遷、整修，萬元）", 0.0, value=25.0, step=5.0)

    with c2:
        st.markdown("#### 2️⃣ 即時試算結果與風險燈號")
        bid_total = round(base_wan * (1 + markup / 100), 1)
        bid_unit = round(bid_total / area, 2)
        profit = round(market_unit * area - bid_total - extra_cost, 1)
        roi = round((profit / (bid_total + extra_cost)) * 100, 1) if (bid_total + extra_cost) > 0 else 0

        m1, m2 = st.columns(2)
        m1.metric("💰 建議投標總價", f"{bid_total} 萬元", f"+{markup}% 加價")
        m2.metric("📏 得標每坪單價", f"{bid_unit} 萬/坪", f"市價 {market_unit} 萬/坪")
        m3, m4 = st.columns(2)
        m3.metric("📈 預估淨利空間", f"{profit} 萬元", f"投報率 {roi}%")
        m4.metric("🏦 銀行代墊款評估", str(row["銀行代墊款評估"])[:12] + "...")

        st.info(f"📅 **資金與點交時程提醒：** {row['_timeline']}")
        if profit < 0:
            st.error("⚠️ 警告：依目前加價幅度與成本計算，預期利潤為負值，建議下修出價或等下一拍！")
        else:
            st.success(f"✅ 試算評估：若以 {bid_total} 萬元得標，扣除預估成本後仍有約 {profit} 萬元安全邊際。")

    st.divider()
    st.subheader("📥 一鍵下載評估總表與完整報告書")
    dl1, dl2 = st.columns(2)

    excel_io = io.BytesIO()
    with pd.ExcelWriter(excel_io, engine="openpyxl") as writer:
        display_df.to_excel(writer, index=False, sheet_name="法拍法規與投資總表")
    excel_io.seek(0)
    dl1.download_button("📥 下載【法拍法規與投資比較總表】(.xlsx)", excel_io, "法拍物件法規與投資總表_V5.1.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

    word_doc = Document()
    word_doc.add_heading("法拍屋與土地 AI 深度評估與法規檢核報告書", 0)
    for item in st.session_state["v5_reports"]:
        word_doc.add_heading(f"檔案：{item['filename']}", level=1)
        for line in item["report"].split("\n"):
            word_doc.add_paragraph(line)
        word_doc.add_page_break()
    word_io = io.BytesIO()
    word_doc.save(word_io)
    word_io.seek(0)
    dl2.download_button("📄 下載【全案完整評估報告書】(.docx)", word_io, "法拍全案評估報告書_V5.1.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    st.divider()
    st.subheader("📑 個別案件詳細分析報告")
    for item in st.session_state["v5_reports"]:
        with st.expander(f"🔍 點擊展開詳細報告：{item['filename']}"):
            st.markdown(item["report"])
