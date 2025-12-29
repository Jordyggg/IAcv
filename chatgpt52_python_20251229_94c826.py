# cv_ats_generator.py
import json
import re
from datetime import datetime
from typing import Dict, List, Optional
import openai  # Necesitarás instalar: pip install openai
from docx import Document  # pip install python-docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

class ATS_CV_Generator:
    """Generador de CV optimizado para sistemas ATS (Applicant Tracking Systems)"""
    
    def __init__(self, api_key: str = None):
        """
        Inicializa el generador de CV ATS
        
        Args:
            api_key: Clave API de OpenAI (opcional, se puede establecer como variable de entorno)
        """
        if api_key:
            openai.api_key = api_key
        elif os.getenv("OPENAI_API_KEY"):
            openai.api_key = os.getenv("OPENAI_API_KEY")
        else:
            print("Advertencia: No se configuró la API key de OpenAI")
        
        # Palabras clave comunes para diferentes campos (personalizable)
        self.keywords = {
            'technical': ['Python', 'Java', 'SQL', 'Machine Learning', 'AWS', 'Docker', 
                         'Git', 'React', 'JavaScript', 'API', 'Azure', 'Linux'],
            'soft_skills': ['Liderazgo', 'Comunicación', 'Trabajo en equipo', 
                           'Resolución de problemas', 'Gestión del tiempo'],
            'action_verbs': ['Desarrollé', 'Implementé', 'Lideré', 'Optimicé', 
                            'Automaticé', 'Analicé', 'Diseñé']
        }
    
    def extract_info_from_text(self, text: str) -> Dict:
        """
        Extrae información estructurada del texto usando IA
        
        Args:
            text: Texto con información profesional
        
        Returns:
            Diccionario con información estructurada
        """
        prompt = f"""
        Extrae la siguiente información del siguiente texto y devuélvela en formato JSON:
        
        1. Información personal (nombre, email, teléfono, LinkedIn, ubicación)
        2. Resumen profesional (máximo 3 líneas)
        3. Experiencia laboral (empresa, puesto, fechas, responsabilidades)
        4. Educación (institución, título, fechas)
        5. Habilidades técnicas
        6. Certificaciones (si existen)
        7. Idiomas (si existen)
        
        Texto: {text}
        
        Formato JSON esperado:
        {{
            "personal_info": {{"name": "", "email": "", "phone": "", "linkedin": "", "location": ""}},
            "summary": "",
            "experience": [{{"company": "", "position": "", "dates": "", "responsibilities": []}}],
            "education": [{{"institution": "", "degree": "", "dates": ""}}],
            "skills": [],
            "certifications": [],
            "languages": []
        }}
        """
        
        try:
            response = openai.ChatCompletion.create(
                model="gpt-3.5-turbo",
                messages=[
                    {"role": "system", "content": "Eres un experto en recursos humanos y análisis de CVs."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.3
            )
            
            content = response.choices[0].message.content
            # Extraer JSON del texto de respuesta
            json_match = re.search(r'\{.*\}', content, re.DOTALL)
            if json_match:
                return json.loads(json_match.group())
            else:
                return self._create_default_structure()
                
        except Exception as e:
            print(f"Error al extraer información: {e}")
            return self._create_default_structure()
    
    def _create_default_structure(self) -> Dict:
        """Crea una estructura por defecto"""
        return {
            "personal_info": {"name": "", "email": "", "phone": "", "linkedin": "", "location": ""},
            "summary": "",
            "experience": [],
            "education": [],
            "skills": [],
            "certifications": [],
            "languages": []
        }
    
    def optimize_for_ats(self, cv_data: Dict, job_description: str = "") -> Dict:
        """
        Optimiza el CV para sistemas ATS y una descripción de trabajo específica
        
        Args:
            cv_data: Datos del CV
            job_description: Descripción del trabajo objetivo
        
        Returns:
            CV optimizado
        """
        if job_description:
            # Extraer palabras clave del job description
            job_keywords = self._extract_keywords(job_description)
            
            # Optimizar el resumen
            cv_data["summary"] = self._optimize_summary(
                cv_data.get("summary", ""), 
                job_keywords
            )
            
            # Optimizar habilidades
            cv_data["skills"] = self._optimize_skills(
                cv_data.get("skills", []),
                job_keywords
            )
            
            # Añadir sección de palabras clave
            cv_data["keywords"] = job_keywords[:10]
        
        return cv_data
    
    def _extract_keywords(self, text: str) -> List[str]:
        """Extrae palabras clave relevantes del texto"""
        # Esta es una implementación básica - se puede mejorar con NLP
        words = re.findall(r'\b[A-Z][a-z]+\b|\b[A-Z]+\b', text)
        technical_terms = [word for word in words if word.lower() not in 
                         ['el', 'la', 'los', 'las', 'de', 'en', 'y', 'o', 'con']]
        
        return list(set(technical_terms))[:20]
    
    def _optimize_summary(self, summary: str, keywords: List[str]) -> str:
        """Optimiza el resumen profesional con palabras clave"""
        if not summary or not keywords:
            return summary
        
        # Añadir algunas palabras clave relevantes al resumen
        important_keywords = keywords[:3]
        enhanced_summary = summary
        
        for keyword in important_keywords:
            if keyword.lower() not in summary.lower():
                enhanced_summary += f" Experiencia en {keyword}."
        
        return enhanced_summary[:500]  # Limitar longitud
    
    def _optimize_skills(self, skills: List[str], keywords: List[str]) -> List[str]:
        """Ordena y prioriza habilidades según las palabras clave del trabajo"""
        if not skills or not keywords:
            return skills
        
        # Priorizar habilidades que coincidan con keywords
        prioritized = []
        remaining = []
        
        for skill in skills:
            if any(keyword.lower() in skill.lower() for keyword in keywords):
                prioritized.append(skill)
            else:
                remaining.append(skill)
        
        return prioritized + remaining
    
    def generate_docx(self, cv_data: Dict, filename: str = "cv_ats.docx"):
        """
        Genera un documento Word compatible con ATS
        
        Args:
            cv_data: Datos del CV estructurados
            filename: Nombre del archivo de salida
        """
        doc = Document()
        
        # Configuración de estilos
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Calibri'
        font.size = Pt(11)
        
        # 1. Encabezado con información personal
        personal = cv_data.get("personal_info", {})
        
        # Nombre
        name_para = doc.add_paragraph()
        name_run = name_para.add_run(personal.get("name", "Nombre Apellido").upper())
        name_run.font.size = Pt(16)
        name_run.font.bold = True
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Información de contacto
        contact_info = []
        if personal.get("email"):
            contact_info.append(personal["email"])
        if personal.get("phone"):
            contact_info.append(personal["phone"])
        if personal.get("location"):
            contact_info.append(personal["location"])
        if personal.get("linkedin"):
            contact_info.append(f"LinkedIn: {personal['linkedin']}")
        
        if contact_info:
            contact_para = doc.add_paragraph(" | ".join(contact_info))
            contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        doc.add_paragraph()  # Espacio
        
        # 2. Resumen profesional
        if cv_data.get("summary"):
            doc.add_heading("RESUMEN PROFESIONAL", level=1)
            summary_para = doc.add_paragraph(cv_data["summary"])
        
        # 3. Experiencia laboral
        if cv_data.get("experience"):
            doc.add_heading("EXPERIENCIA LABORAL", level=1)
            
            for exp in cv_data["experience"]:
                # Título del puesto
                exp_para = doc.add_paragraph()
                exp_run = exp_para.add_run(f"{exp.get('position', '')} | {exp.get('company', '')}")
                exp_run.font.bold = True
                
                # Fechas
                if exp.get("dates"):
                    date_para = doc.add_paragraph(exp["dates"])
                    date_para.italic = True
                
                # Responsabilidades
                if exp.get("responsibilities"):
                    for resp in exp["responsibilities"]:
                        doc.add_paragraph(f"• {resp}", style='List Bullet')
                
                doc.add_paragraph()  # Espacio
        
        # 4. Educación
        if cv_data.get("education"):
            doc.add_heading("EDUCACIÓN", level=1)
            
            for edu in cv_data["education"]:
                edu_para = doc.add_paragraph()
                edu_run = edu_para.add_run(f"{edu.get('degree', '')} - {edu.get('institution', '')}")
                edu_run.font.bold = True
                
                if edu.get("dates"):
                    date_para = doc.add_paragraph(edu["dates"])
                    date_para.italic = True
                
                doc.add_paragraph()  # Espacio
        
        # 5. Habilidades
        if cv_data.get("skills"):
            doc.add_heading("HABILIDADES TÉCNICAS", level=1)
            skills_text = ", ".join(cv_data["skills"])
            doc.add_paragraph(skills_text)
        
        # 6. Certificaciones
        if cv_data.get("certifications"):
            doc.add_heading("CERTIFICACIONES", level=1)
            for cert in cv_data["certifications"]:
                doc.add_paragraph(f"• {cert}", style='List Bullet')
        
        # 7. Idiomas
        if cv_data.get("languages"):
            doc.add_heading("IDIOMAS", level=1)
            for lang in cv_data["languages"]:
                doc.add_paragraph(f"• {lang}", style='List Bullet')
        
        # Guardar documento
        doc.save(filename)
        print(f"CV generado exitosamente: {filename}")
    
    def generate_plain_text(self, cv_data: Dict, filename: str = "cv_ats.txt"):
        """
        Genera versión en texto plano para ATS
        
        Args:
            cv_data: Datos del CV
            filename: Nombre del archivo de salida
        """
        with open(filename, 'w', encoding='utf-8') as f:
            # Información personal
            personal = cv_data.get("personal_info", {})
            f.write(f"{personal.get('name', '').upper()}\n")
            f.write("=" * 50 + "\n\n")
            
            contact = []
            if personal.get("email"): contact.append(personal["email"])
            if personal.get("phone"): contact.append(personal["phone"])
            if personal.get("location"): contact.append(personal["location"])
            
            f.write(" | ".join(contact) + "\n\n")
            
            # Resumen
            if cv_data.get("summary"):
                f.write("RESUMEN PROFESIONAL\n")
                f.write("-" * 20 + "\n")
                f.write(cv_data["summary"] + "\n\n")
            
            # Experiencia
            if cv_data.get("experience"):
                f.write("EXPERIENCIA LABORAL\n")
                f.write("-" * 20 + "\n")
                for exp in cv_data["experience"]:
                    f.write(f"{exp.get('position', '')} | {exp.get('company', '')}\n")
                    if exp.get("dates"):
                        f.write(f"{exp['dates']}\n")
                    if exp.get("responsibilities"):
                        for resp in exp["responsibilities"]:
                            f.write(f"• {resp}\n")
                    f.write("\n")
            
            # Habilidades
            if cv_data.get("skills"):
                f.write("HABILIDADES TÉCNICAS\n")
                f.write("-" * 20 + "\n")
                f.write(", ".join(cv_data["skills"]) + "\n\n")
        
        print(f"CV en texto plano generado: {filename}")

# Función principal de ejemplo
def main():
    """Ejemplo de uso del generador de CV ATS"""
    
    # Configura tu API key de OpenAI
    API_KEY = "tu-api-key-aqui"  # O usa variable de entorno OPENAI_API_KEY
    
    # Inicializar generador
    generator = ATS_CV_Generator(API_KEY)
    
    # Texto con información profesional (puede venir de cualquier fuente)
    raw_text = """
    Juan Pérez, Desarrollador Python con 5 años de experiencia.
    Email: juan.perez@email.com, Teléfono: +34 600 000 000
    Madrid, España. LinkedIn: linkedin.com/in/juanperez
    
    Experiencia como Senior Python Developer en TechSolutions (2020-2023)
    - Desarrollo de APIs REST con FastAPI y Django
    - Implementación de sistemas de machine learning
    - Gestión de bases de datos SQL y NoSQL
    
    Educación: Ingeniería Informática, Universidad Complutense (2015-2019)
    
    Habilidades: Python, Django, FastAPI, Machine Learning, SQL, MongoDB, Docker, AWS
    
    Certificaciones: AWS Certified Developer, Python Institute PCAP
    
    Idiomas: Español (nativo), Inglés (avanzado)
    """
    
    # Descripción de trabajo objetivo (opcional)
    job_description = """
    Buscamos Desarrollador Python Senior con experiencia en:
    - Python, Django, FastAPI
    - Machine Learning y Data Science
    - AWS y Docker
    - Bases de datos SQL
    - APIs REST
    """
    
    print("Procesando información...")
    
    # 1. Extraer información estructurada
    cv_data = generator.extract_info_from_text(raw_text)
    
    # 2. Optimizar para ATS y trabajo específico
    cv_optimized = generator.optimize_for_ats(cv_data, job_description)
    
    # 3. Guardar en diferentes formatos
    generator.generate_docx(cv_optimized, "mi_cv_ats.docx")
    generator.generate_plain_text(cv_optimized, "mi_cv_ats.txt")
    
    # 4. Guardar datos en JSON
    with open('cv_data.json', 'w', encoding='utf-8') as f:
        json.dump(cv_optimized, f, ensure_ascii=False, indent=2)
    
    print("\n✅ CV generado exitosamente!")
    print("Archivos creados:")
    print("- mi_cv_ats.docx (formato Word)")
    print("- mi_cv_ats.txt (texto plano para ATS)")
    print("- cv_data.json (datos estructurados)")

if __name__ == "__main__":
    main()