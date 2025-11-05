#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para generar actas de reunión DOCX a partir de seguimientos PPTX
"""

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
import glob
import os
from datetime import datetime

def extract_activities_from_pptx(pptx_path):
    """Extrae las actividades del PPTX de seguimiento"""
    prs = Presentation(pptx_path)
    activities = []
    in_progress_tasks = []

    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.strip()

                # Buscar la diapositiva con actividades en curso
                if "Actividades en curso" in text or "Semana" in text:
                    # Dividir por líneas y extraer actividades
                    lines = text.split('\n')
                    for line in lines:
                        line = line.strip()
                        if line and not line.startswith('Actividades') and not line.startswith('Semana'):
                            # Limpiar guiones y bullets
                            clean_line = line.lstrip('•-– ')

                            # Si la línea contiene información de tarea
                            if clean_line and len(clean_line) > 3:
                                activities.append(clean_line)

                                # Si está en curso, agregar a compromisos
                                if "En curso" in clean_line or "en curso" in clean_line:
                                    # Remover el estado del texto para compromisos
                                    task = clean_line.replace("- En curso", "").replace("– En curso", "").replace("En curso", "").strip()
                                    task = task.rstrip('.-–')
                                    if task:
                                        in_progress_tasks.append(task)

    return activities, in_progress_tasks

def generate_acta(template_path, pptx_path, output_path, fecha):
    """Genera un acta DOCX a partir de la plantilla y el PPTX de seguimiento"""

    # Cargar la plantilla
    doc = Document(template_path)

    # Extraer actividades del PPTX
    activities, in_progress_tasks = extract_activities_from_pptx(pptx_path)

    # Formatear la fecha
    fecha_obj = datetime.strptime(fecha, "%Y%m%d")
    fecha_formateada = fecha_obj.strftime("%d/%m/%Y")

    # Modificar el documento
    # 1. Actualizar fecha en la primera tabla
    if len(doc.tables) > 0:
        table = doc.tables[0]
        if len(table.rows) > 0 and len(table.rows[0].cells) > 1:
            cell_text = table.rows[0].cells[1].text
            # Reemplazar la fecha
            new_text = cell_text.split('\n')
            new_text[1] = f"Fecha: {fecha_formateada}"
            table.rows[0].cells[1].text = '\n'.join(new_text)

    # 2. Actualizar título del acta
    for para in doc.paragraphs:
        if "Propuesta mvp 17 junio" in para.text:
            para.text = f"Seguimiento {fecha_formateada}"

        # 3. Actualizar resumen con las actividades
        elif para.text.strip().startswith("Durante la reunión"):
            # Crear el resumen basado en las actividades
            resumen = f"Durante la reunión de seguimiento del proyecto se revisaron las siguientes actividades:\n\n"
            for activity in activities[:10]:  # Limitar a primeras 10 actividades
                if activity:
                    resumen += f"• {activity}\n"
            para.text = resumen

        # 4. Actualizar objetivos de la reunión
        elif "ACUERDO ALCANCE DE MVP" in para.text:
            para.text = "Actualización del estado del proyecto"

        # 5. Actualizar compromisos
        elif "Planificación del proyecto con MVP" in para.text:
            # Limpiar párrafos antiguos de compromisos
            para.text = ""

    # Encontrar el párrafo de "Compromisos y Actividades Pendientes" y agregar las tareas en curso
    for i, para in enumerate(doc.paragraphs):
        if "Compromisos y Actividades Pendientes" in para.text:
            # Encontrar el párrafo del responsable (siguiente párrafo relevante)
            for j in range(i+1, min(i+5, len(doc.paragraphs))):
                if "Responsable:" in doc.paragraphs[j].text:
                    # Limpiar párrafos siguientes de compromisos antiguos
                    k = j + 1
                    while k < len(doc.paragraphs) and k < j + 10:
                        if "Responsable:" in doc.paragraphs[k].text:
                            break
                        if not doc.paragraphs[k].text.strip().startswith("Área:"):
                            doc.paragraphs[k].text = ""
                        k += 1

                    # Insertar nuevos compromisos
                    if in_progress_tasks:
                        # Usar el índice j directamente
                        insert_index = j + 1

                        for task in in_progress_tasks[:8]:  # Limitar a 8 tareas
                            # Buscar el siguiente párrafo vacío o crear uno nuevo
                            if insert_index < len(doc.paragraphs):
                                if doc.paragraphs[insert_index].text.strip() == "":
                                    doc.paragraphs[insert_index].text = f"• {task}"
                                    insert_index += 1
                    break
            break

    # Guardar el nuevo documento
    doc.save(output_path)
    print(f"✓ Generada: {output_path}")

def main():
    """Función principal"""
    template_path = "20250617 - Acta - PropuestaMVP.docx"

    # Obtener todos los archivos PPTX de seguimiento
    pptx_files = sorted(glob.glob("*Seguimiento.pptx"))

    print(f"Encontrados {len(pptx_files)} archivos PPTX de seguimiento\n")
    print("Generando actas de reunión...\n")

    for pptx_file in pptx_files:
        # Extraer la fecha del nombre del archivo
        fecha = os.path.basename(pptx_file).split(' - ')[0]

        # Generar el nombre del archivo de salida
        output_file = f"{fecha} - Acta - Seguimiento.docx"

        # Generar el acta
        try:
            generate_acta(template_path, pptx_file, output_file, fecha)
        except Exception as e:
            print(f"✗ Error al procesar {pptx_file}: {str(e)}")

    print(f"\n¡Proceso completado! Se generaron {len(pptx_files)} actas de reunión.")

if __name__ == "__main__":
    main()
