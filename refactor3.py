import re

def refactor():
    with open("app.py", "r", encoding="utf-8") as f:
        lines = f.readlines()
        
    start_idx = -1
    for i, l in enumerate(lines):
        if 'if st.button("🚀 Gerar Relatório Preliminar Completo")' in l:
            start_idx = i
            break
            
    end_idx = -1
    for i in range(start_idx, len(lines)):
        if '# --- FECHAMENTO DO BLOCO PRINCIPAL ---' in lines[i]:
            end_idx = i
            break
            
    # lines[start_idx] is the button.
    # lines[start_idx+1] is `with st.spinner`
    # The actual code generation block starts at start_idx + 2
    
    new_lines = lines[:start_idx]
    
    # 1. Define the function
    new_lines.append("    def gerar_html_pdf(p_sel, u_sel):\n")
    new_lines.append("        dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].iloc[0] if not df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].empty else None\n")
    new_lines.append("        if dados_f is None: return None, None, None, None\n")
    
    # 2. Add indented lines from generation block
    for i in range(start_idx+2, end_idx):
        line = lines[i]
        
        if line.strip() == "":
            new_lines.append("\n")
            continue
            
        spaces = len(line) - len(line.lstrip())
        
        if "st.success(" in line or "st.download_button(" in line:
            # We don't want the download button or success message in the function!
            # so we skip it. We will render them outside.
            continue
            
        if line.strip() == "except Exception as e:":
            # We must close the generator function before the except block if the try was inside
            # Wait, if the `try` was inside, it must have an `except`.
            pass

        if spaces >= 4:
            new_lines.append(line[4:])
        else:
            new_lines.append(line)
            
    # Return statement for the function
    new_lines.append("        return html_final, pdf_bytes, filename_pdf, filename_html\n\n")
    
    # 3. Add the UI part (single button)
    new_lines.append("    if st.button(\"🚀 Gerar Relatório Preliminar Completo\"):\n")
    new_lines.append("        with st.spinner(\"Gerando relatório e gráficos...\"):\n")
    new_lines.append("            try:\n")
    new_lines.append("                result = gerar_html_pdf(p_sel, u_sel)\n")
    new_lines.append("                if result[0] is not None:\n")
    new_lines.append("                    html_final, pdf_bytes, filename_pdf, filename_html = result\n")
    new_lines.append("                    st.success(\"✅ Relatório e PDF gerados com sucesso!\")\n")
    new_lines.append("                    st.download_button(\"📥 Baixar PDF Original\", data=pdf_bytes, file_name=filename_pdf, mime=\"application/pdf\")\n")
    new_lines.append("            except Exception as e:\n")
    new_lines.append("                st.error(f\"Erro ao processar arquivos finais: {e}\")\n\n")
    new_lines.append("    if st.button(\"📦 Gerar Relatórios da Comarca (ZIP)\"):\n")
    new_lines.append("        with st.spinner(\"Processando todos os membros da comarca... Isso pode levar alguns minutos.\"):\n")
    new_lines.append("            import io, zipfile\n")
    new_lines.append("            zip_buffer = io.BytesIO()\n")
    new_lines.append("            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:\n")
    new_lines.append("                # Aqui vai o laço\n")
    new_lines.append("                pass\n")
    new_lines.append("            \n")

    
    for i in range(end_idx, len(lines)):
        new_lines.append(lines[i])
        
    with open("app_test.py", "w", encoding="utf-8") as f:
        f.writelines(new_lines)

refactor()
