with open("app.py", "r", encoding="utf-8") as f:
    lines = f.readlines()

out = []
in_gen = False
gen_lines = []

for idx, line in enumerate(lines):
    if line.strip() == 'if st.button("🚀 Gerar Relatório Preliminar Completo"):':
        in_gen = True
        
        # Write function definition
        out.append("    def gerar_relatorio_unico(p_sel, u_sel):\n")
        out.append("        dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].iloc[0]\n")
        
    elif in_gen:
        if line.startswith("    if ") or line.startswith("else:") or line.startswith("    st.error"):
            # end of the button block detected, line 1164 is `# --- FECHAMENTO DO BLOCO PRINCIPAL ---`
            if "# --- FECHAMENTO DO BLOCO PRINCIPAL ---" in line:
                pass 
            if line.strip() == "else:" and lines[idx-1].strip() == "# --- FECHAMENTO DO BLOCO PRINCIPAL ---":
                in_gen = False
                # Insert the old button logic
                out.append("    if st.button(\"🚀 Gerar Relatório Preliminar Completo\"):\n")
                out.append("        with st.spinner(\"Gerando relatorio...\"):\n")
                out.append("            html_f, pdf_b, filename_pdf, filename_html = gerar_relatorio_unico(p_sel, u_sel)\n")
                
                # Render the copy UI as it did previously (which is currently inside the function if we aren't careful)
                # Wait, the copy UI and final success states use Streamlit functions.
                # Do we keep them in the function or outside? 
                
                out.append(line)
        else:
            # indent appropriately and save to function
            out.append("    " + line)
    else:
        out.append(line)

with open("app_refactored.py", "w", encoding="utf-8") as f:
    f.writelines(out)
