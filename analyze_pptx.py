#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para analizar el contenido de los PPTX de seguimiento
"""

from pptx import Presentation
import sys

def analyze_pptx(pptx_path):
    """Analiza el contenido de un PPTX"""
    prs = Presentation(pptx_path)

    print(f"=== Análisis de: {pptx_path} ===\n")
    print(f"Número de diapositivas: {len(prs.slides)}\n")

    for i, slide in enumerate(prs.slides):
        print(f"\n=== DIAPOSITIVA {i+1} ===")

        # Obtener el título de la diapositiva si existe
        if slide.shapes.title:
            print(f"Título: {slide.shapes.title.text}")

        # Obtener todo el texto de la diapositiva
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                if shape.text.strip():
                    print(f"\nTexto: {shape.text[:500]}")

            # Si es una tabla
            if shape.has_table:
                print("\n--- TABLA ---")
                table = shape.table
                for row_idx, row in enumerate(table.rows):
                    row_text = [cell.text.strip() for cell in row.cells]
                    print(f"Fila {row_idx}: {row_text}")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        pptx_path = sys.argv[1]
    else:
        pptx_path = "20250618 - Seguimiento.pptx"

    analyze_pptx(pptx_path)
