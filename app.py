import os
import tempfile
import streamlit as st
import pandas as pd
import PG

st.set_page_config(page_title="泰山高中科技領域個人申請履歷作業自動預檢系統", page_icon="📄", layout="centered")

st.title("📄 泰山高中科技領域個人申請履歷作業自動預檢系統")
st.markdown("請同時上傳你的 **`.docx` Word 原始檔** 與 **`.pdf` 轉檔成果**，系統將依據標準答案自動檢測版面、目錄、字型與內文規則並估算分數。")
st.error("⚠️ **重要繳交規定：預檢成績未滿 60 分者一律不收件！若未修正達標，期末成績將以 39 分以下計算。**")

@st.cache_resource
def load_template_rules(cache_version="v4_clean_p2_h2_firstline"):
    return PG.get_template_margins_and_rules(PG.TEMPLATE_DOCX)

if not os.path.exists(PG.TEMPLATE_DOCX) or not os.path.exists(PG.TEMPLATE_PDF):
    st.error("⚠️ 系統尚未載入標準答案範本，請通知老師確認伺服器檔案設定。")
    st.stop()

rules = load_template_rules()
margins, template_headings, template_toc_items, template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras = rules

st.divider()

uploaded_files = st.file_uploader(
    "請拖曳或選取檔案（可一次選取 .docx 與 .pdf 兩個檔案）",
    type=["docx", "pdf"],
    accept_multiple_files=True
)

if uploaded_files:
    docx_file = next((f for f in uploaded_files if f.name.lower().endswith(".docx")), None)
    pdf_file = next((f for f in uploaded_files if f.name.lower().endswith(".pdf")), None)

    if st.button("🚀 開始檢測並計算預估分數", type="primary", use_container_width=True):
        with st.spinner("正在解析版面結構、自動目錄、字型與邊界物件，請稍候..."):
            all_error_items = []
            docx_has_pmingliu = False
            docx_outside_objects = 0
            has_footer_page_field = False
            page_first_line_texts = None

            with tempfile.TemporaryDirectory() as tmpdir:
                if docx_file is None:
                    all_error_items.append((f"缺交 .docx 原始檔(-{PG.DEDUCT_MISSING_FILE}分)", PG.DEDUCT_MISSING_FILE))
                else:
                    docx_path = os.path.join(tmpdir, docx_file.name)
                    with open(docx_path, "wb") as f:
                        f.write(docx_file.getbuffer())
                    docx_errs, docx_has_pmingliu, docx_outside_objects, has_footer_page_field = PG.check_docx_structure(
                        docx_path, template_headings, template_toc_items, margins,
                        template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras
                    )
                    all_error_items.extend(docx_errs)

                if pdf_file is None:
                    all_error_items.append((f"缺交 .pdf 檔案(-{PG.DEDUCT_MISSING_FILE}分)", PG.DEDUCT_MISSING_FILE))
                else:
                    pdf_path = os.path.join(tmpdir, pdf_file.name)
                    with open(pdf_path, "wb") as f:
                        f.write(pdf_file.getbuffer())
                    pdf_errs, _, page_first_line_texts = PG.check_pdf_typography_and_layout(
                        pdf_path, margins, docx_has_pmingliu, template_headings,
                        docx_outside_objects, has_footer_page_field
                    )
                    all_error_items.extend(pdf_errs)

            all_error_items = PG.resolve_h2_first_line_exemptions(all_error_items, page_first_line_texts)
            total_deduction = sum(pts for _, pts in all_error_items)
            deduct_count = sum(1 for _, pts in all_error_items if pts > 0)
            final_score = max(0, PG.MAX_SCORE - total_deduction)

            st.divider()
            col1, col2 = st.columns(2)
            col1.metric("預估總分", f"{final_score} 分")
            col2.metric("扣分項目數", f"{deduct_count} 項")

            if not all_error_items:
                st.success("🎉 恭喜！完全符合所有排版與格式規範，預估滿分 100 分！")
            else:
                if final_score < 60:
                    st.error(f"🚨 **未達繳交標準（未滿 60 分不收件）！** 目前預估僅 **{final_score} 分**，請務必依據下方明細修改至 **60 分以上**再繳交，否則期末成績將以 **39 分以下**計算！")
                elif deduct_count == 0:
                    st.success("🎉 恭喜！所有計分項目皆已符合規範，預估滿分 100 分！（以下為位於每頁首行的不扣分提醒）")
                else:
                    st.warning("⚠️ 偵測到以下可改進項目（已達 60 分收件門檻，仍建議繼續修正爭取高分）：")

                df_err = pd.DataFrame(
                    [{"序號": i + 1, "扣分原因明細": msg, "扣分": ("不扣分" if pts == 0 else f"-{pts} 分")} for i, (msg, pts) in enumerate(all_error_items)]
                )
                st.dataframe(df_err, use_container_width=True, hide_index=True)

st.caption("註：本系統僅供格式與排版自我預檢參考，檔案分析完畢後系統將立即自動刪除，不會留存任何個人檔案。")
