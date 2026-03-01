import sys

def main():
    with open("app.py", "r", encoding="utf-8") as f:
        lines = f.readlines()

    out = []
    
    # We want to extract lines 210 to 1128 (inclusive, 0-indexed: 209 to 1127)
    # The button is at line 209 (0-indexed 208).
    
    # Find the button index:
    btn_start_idx = -1
    for i, line in enumerate(lines):
        if line.strip() == 'if st.button("🚀 Gerar Relatório Preliminar Completo"):':
            btn_start_idx = i
            break
            
    if btn_start_idx == -1:
        print("Button not found")
        sys.exit(1)
        
    # Find the expander end index (around 1130, inside the if block)
    expander_start_idx = -1
    for i in range(btn_start_idx, len(lines)):
        if "with st.expander" in line and "RELATÓRIO OFICIAL PARA COPIAR" in lines[i]:
            expander_start_idx = i
            break
            
    if expander_start_idx == -1:
        expander_start_idx = btn_start_idx + 1 # fallback
        for i in range(btn_start_idx, len(lines)):
            if "with st.expander" in lines[i] and "RELATÓRIO OFICIAL PARA COPIAR" in lines[i]:
                expander_start_idx = i
    
    # The output should have the top part up to the button
    out.extend(lines[:btn_start_idx])
    
    # Now inject the function definition
    out.append("    def gerar_html_pdf(p_sel_arg, u_sel_arg):\n")
    out.append("        p_sel = p_sel_arg\n")
    out.append("        u_sel = u_sel_arg\n")
    out.append("        dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].iloc[0] if not df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].empty else None\n")
    out.append("        if dados_f is None:\n")
    out.append("            return None, None, None, None\n")
    
    # Next lines from btn_start_idx + 2 ("import base64") up to expander_start_idx
    # They are currently indented with 3 tabs (12 spaces)
    # We want them inside our function, which is indented with 1 tab (4 spaces) + def body (8 spaces).
    # wait! The `with st.spinner` is at `btn_start_idx + 1`
    # Let's just extract the raw code inside `with st.spinner:`
    
    for i in range(btn_start_idx + 2, expander_start_idx):
        line = lines[i]
        if line.startswith("            "): 
            line = line[4:] # unindent one level for the function body since we removed `with st.spinner`
        elif line.startswith("\t\t\t"):
            line = line[1:]
        out.append(line)
        
    out.append("        return html_final, pdf_bytes, filename_pdf, filename_html\n\n")
    
    # Now put the single button back
    out.append('    if st.button("🚀 Gerar Relatório Preliminar Completo"):\n')
    out.append("        with st.spinner(\"Gerando relatório e gráficos...\"):\n")
    out.append("            ret = gerar_html_pdf(p_sel, u_sel)\n")
    out.append("            if ret[0] is not None:\n")
    out.append("                html_final, pdf_bytes, filename_pdf, filename_html = ret\n")
    
    # Re-add the remaining UI logic starting from expander
    # We must ensure it's still inside `if ret[0] is not None:` and within the `with st.spinner:` or not.
    # The original was under `with st.spinner:` BUT we can put it under `if ret` directly
    # Wait, expander handles the UI rendering. The original was indented by 16 spaces (4 tabs)
    
    for i in range(expander_start_idx, expander_start_idx + 100):
        # We need to stop at "st.success" or end of block
        if "except Exception as e:" in lines[i]:
            # we need to close the except since we removed the try inside the btn logic
            pass
        out.append(lines[i])
        if "st.error(f\"Erro ao processar" in lines[i]:
            break
            
    # And finally, append whatever is left from original file
    # Wait, the end of the block was at `st.error(...)`. The next line is line 1191 (# --- FECHAMENTO)
    
    idx_end = -1
    for i in range(expander_start_idx, len(lines)):
        if "st.error(f\"Erro ao processar arquivos finais:" in lines[i]:
            idx_end = i + 1
            break
            
    out.extend(lines[idx_end:])
    
    with open("app_refactored.py", "w", encoding="utf-8") as f:
        f.writelines(out)

if __name__ == "__main__":
    main()
