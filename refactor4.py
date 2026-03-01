with open("app.py", "r", encoding="utf-8") as f:
    lines = f.readlines()

out = []
in_gen = False
gen_lines = []
start_idx = -1
end_idx = -1

for idx, line in enumerate(lines):
    if line.strip() == 'if st.button("🚀 Gerar Relatório Preliminar Completo"):':
        start_idx = idx
        break

for idx in range(start_idx, len(lines)):
    if "# --- FECHAMENTO DO BLOCO PRINCIPAL ---" in lines[idx]:
        end_idx = idx
        break

# Write everything up to the button
out.extend(lines[:start_idx])

# Define the function
out.append("    def gerar_html_pdf(p_sel, u_sel, is_batch=False):\n")
out.append("        dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)]\n")
out.append("        if dados_f.empty: return None, None, None, None\n")
out.append("        dados_f = dados_f.iloc[0]\n")

# Indent the block appropriately
for idx in range(start_idx+2, end_idx):
    line = lines[idx]
    
    if line.strip() == "":
        out.append("\n")
        continue

    # Un-indent by 4 spaces
    spaces = len(line) - len(line.lstrip())
    
    # Conditional wrappers for UI components
    if "with st.expander(" in line or "st.success(" in line or "st.download_button(" in line or "st.error(" in line:
        if "except Exception as e:" not in line:  # Avoid matching except
            # We must indent this inside an `if not is_batch:`
            # Actually, `st.error` might be for exceptions. We want to show errors maybe? Let's leave st.error, no wait, the instructions are for "st.success" etc.
            pass

    if spaces >= 4:
        new_line = line[4:]
    else:
        new_line = line
        
    # We will inject `if not is_batch:` right before `# 5. EXIBIÇÃO E BOTÃO DE CÓPIA`
    if "# 5. EXIBIÇÃO E BOTÃO DE CÓPIA" in new_line:
        # Before this line, we return if it's batch!
        out.append("        if is_batch:\n")
        out.append("            return html_final, pdf_bytes, filename_pdf, filename_html\n\n")

    # If we are in the exception block, we keep it as is.
    out.append(new_line)

# Add the final return in case it doesn't fail
out.append("        return html_final, pdf_bytes, filename_pdf, filename_html\n\n")

# Recreate the main buttons UI
out.append("    col1, col2 = st.sidebar.columns(2)\n")
out.append("    with col1:\n")
out.append("        btn_single = st.button(\"🚀 Gerar Relatório Preliminar Completo\")\n")
out.append("    with col2:\n")
out.append("        btn_batch = st.button(\"📦 Gerar Relatórios da Comarca (ZIP)\")\n")
out.append("\n")
out.append("    if btn_single:\n")
out.append("        with st.spinner(\"Gerando relatório e gráficos...\"):\n")
out.append("            gerar_html_pdf(p_sel, u_sel, is_batch=False)\n")
out.append("\n")
out.append("    if btn_batch:\n")
out.append("        with st.spinner(\"Processando todos os membros da comarca... Isso pode levar alguns minutos.\"):\n")
out.append("            import io, zipfile\n")
out.append("            zip_buffer = io.BytesIO()\n")
out.append("            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:\n")
out.append("                unique_combinations = df_form[['01 - Nome', '03 - Promotoria/Cargo']].drop_duplicates()\n")
out.append("                for _, row in unique_combinations.iterrows():\n")
out.append("                    p = row['01 - Nome']\n")
out.append("                    u = row['03 - Promotoria/Cargo']\n")
out.append("                    h, p_bytes, f_pdf, f_html = gerar_html_pdf(p, u, is_batch=True)\n")
out.append("                    if h:\n")
out.append("                        zip_file.writestr(f_html, h)\n")
out.append("            \n")
out.append("            st.success(\"✅ Todos os relatórios foram gerados com sucesso!\")\n")
out.append("            st.download_button(\"📥 Baixar Todos (ZIP)\", data=zip_buffer.getvalue(), file_name=f\"Relatorios_{d14.strftime('%d_%m_%Y')}.zip\", mime=\"application/zip\")\n\n")

# Add the rest of the file
out.extend(lines[end_idx:])

with open("app_test_4.py", "w", encoding="utf-8") as f:
    f.writelines(out)

