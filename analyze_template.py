#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para analizar la plantilla de acta y mostrar su estructura
"""

from docx import Document

def analyze_template(template_path):
    """Analiza la estructura de la plantilla DOCX"""
    doc = Document(template_path)

    print(f"=== Análisis de: {template_path} ===\n")
    print(f"Número de párrafos: {len(doc.paragraphs)}")
    print(f"Número de tablas: {len(doc.tables)}\n")

    print("=== CONTENIDO ===\n")
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip():
            print(f"Párrafo {i}: {para.text[:100]}...")

    print("\n=== TABLAS ===\n")
    for i, table in enumerate(doc.tables):
        print(f"\nTabla {i}:")
        for j, row in enumerate(table.rows):
            row_text = [cell.text.strip() for cell in row.cells]
            print(f"  Fila {j}: {row_text}")

if __name__ == "__main__":
    template_path = "20250617 - Acta - PropuestaMVP.docx"
    analyze_template(template_path)
