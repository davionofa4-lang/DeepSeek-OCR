from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Crear presentación
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

def add_title_slide(prs, title, subtitle):
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Formato del título
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    return slide

def add_content_slide(prs, title, content_list):
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    title_shape.text_frame.paragraphs[0].font.size = Pt(36)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body_shape = slide.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for item in content_list:
        p = text_frame.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = Pt(18)
        p.space_before = Pt(12)
        
    return slide

# Diapositiva 1: Portada
add_title_slide(prs, 
    "MI PROYECTO DE VIDA UNIVERSITARIO",
    "Ingeniería en Sistemas\nProyecto de Investigación - 3ro BGU")

# Diapositiva 2: Introducción
add_content_slide(prs, "INTRODUCCIÓN", [
    "La Ingeniería en Sistemas es una carrera que combina tecnología, innovación y resolución de problemas",
    "Permite desarrollar soluciones tecnológicas para mejorar procesos y sistemas",
    "Campo profesional en constante crecimiento y evolución",
    "Alta demanda laboral en el mercado actual"
])

# Diapositiva 3: ¿Por qué Ingeniería en Sistemas?
add_content_slide(prs, "¿POR QUÉ INGENIERÍA EN SISTEMAS?", [
    "Pasión por la tecnología y la innovación",
    "Interés en resolver problemas mediante soluciones digitales",
    "Oportunidad de crear aplicaciones y sistemas que impacten positivamente",
    "Carrera con excelentes perspectivas de futuro",
    "Posibilidad de trabajo remoto y flexibilidad laboral"
])

# Diapositiva 4: Perfil del Ingeniero en Sistemas
add_content_slide(prs, "PERFIL DEL INGENIERO EN SISTEMAS", [
    "Desarrollador de software y aplicaciones",
    "Administrador de bases de datos y sistemas",
    "Especialista en ciberseguridad",
    "Arquitecto de soluciones tecnológicas",
    "Analista de datos e inteligencia artificial",
    "Gestor de proyectos tecnológicos"
])

# Diapositiva 5: Áreas de Estudio
add_content_slide(prs, "ÁREAS DE ESTUDIO PRINCIPALES", [
    "Programación y desarrollo de software",
    "Bases de datos y gestión de información",
    "Redes y comunicaciones",
    "Inteligencia artificial y machine learning",
    "Ciberseguridad y protección de datos",
    "Desarrollo web y móvil",
    "Análisis y diseño de sistemas"
])

# Diapositiva 6: Competencias a Desarrollar
add_content_slide(prs, "COMPETENCIAS A DESARROLLAR", [
    "Pensamiento lógico y analítico",
    "Resolución de problemas complejos",
    "Trabajo en equipo y colaboración",
    "Creatividad e innovación tecnológica",
    "Comunicación efectiva",
    "Aprendizaje continuo y adaptabilidad",
    "Gestión de proyectos"
])

# Diapositiva 7: Oportunidades Laborales
add_content_slide(prs, "OPORTUNIDADES LABORALES", [
    "Empresas de tecnología (Google, Microsoft, Amazon, etc.)",
    "Startups y emprendimientos tecnológicos",
    "Instituciones financieras y bancarias",
    "Sector público y gobierno digital",
    "Consultoría tecnológica",
    "Desarrollo independiente (freelance)",
    "Investigación y docencia universitaria"
])

# Diapositiva 8: Requisitos de Ingreso
add_content_slide(prs, "REQUISITOS DE INGRESO", [
    "Título de bachiller",
    "Aprobar examen de admisión universitario",
    "Conocimientos básicos en matemáticas y lógica",
    "Habilidades en inglés (recomendado)",
    "Interés por la tecnología y la innovación",
    "Capacidad de análisis y resolución de problemas"
])

# Diapositiva 9: Plan de Estudios (Duración)
add_content_slide(prs, "PLAN DE ESTUDIOS", [
    "Duración: 8-10 semestres (4-5 años)",
    "Modalidad: Presencial, semipresencial o en línea",
    "Incluye prácticas pre-profesionales",
    "Proyecto de titulación o tesis",
    "Posibilidad de especializaciones",
    "Certificaciones internacionales complementarias"
])

# Diapositiva 10: Universidades en Ecuador
add_content_slide(prs, "UNIVERSIDADES DESTACADAS EN ECUADOR", [
    "Escuela Politécnica Nacional (EPN)",
    "Universidad de las Fuerzas Armadas (ESPE)",
    "Escuela Superior Politécnica del Litoral (ESPOL)",
    "Universidad Técnica Particular de Loja (UTPL)",
    "Universidad Central del Ecuador",
    "Universidad de Cuenca",
    "Universidades privadas con programas acreditados"
])

# Diapositiva 11: Proyección Salarial
add_content_slide(prs, "PROYECCIÓN SALARIAL", [
    "Salario inicial: $800 - $1,200 USD (Ecuador)",
    "Profesional con experiencia: $1,500 - $3,000 USD",
    "Especialistas senior: $3,000 - $5,000+ USD",
    "Trabajo remoto internacional: $2,000 - $8,000+ USD",
    "Emprendimiento tecnológico: Variable según proyecto",
    "Sector con mejores salarios en el mercado laboral"
])

# Diapositiva 12: Tendencias Tecnológicas
add_content_slide(prs, "TENDENCIAS TECNOLÓGICAS ACTUALES", [
    "Inteligencia Artificial y Machine Learning",
    "Cloud Computing y servicios en la nube",
    "Internet de las Cosas (IoT)",
    "Blockchain y criptomonedas",
    "Desarrollo de aplicaciones móviles",
    "Big Data y análisis de datos",
    "Ciberseguridad y ethical hacking"
])

# Diapositiva 13: Mis Objetivos Profesionales
add_content_slide(prs, "MIS OBJETIVOS PROFESIONALES", [
    "Corto plazo: Ingresar a una universidad de calidad",
    "Mediano plazo: Especializarme en desarrollo de software o IA",
    "Obtener certificaciones internacionales",
    "Realizar prácticas en empresas tecnológicas",
    "Largo plazo: Trabajar en proyectos innovadores",
    "Contribuir al desarrollo tecnológico del país",
    "Posibilidad de emprendimiento tecnológico"
])

# Diapositiva 14: Plan de Acción
add_content_slide(prs, "MI PLAN DE ACCIÓN", [
    "Preparación para examen de admisión universitaria",
    "Fortalecer conocimientos en matemáticas y lógica",
    "Aprender programación básica (Python, Java)",
    "Mejorar nivel de inglés técnico",
    "Investigar becas y ayudas financieras",
    "Participar en cursos y talleres de tecnología",
    "Networking con profesionales del área"
])

# Diapositiva 15: Desafíos y Soluciones
add_content_slide(prs, "DESAFÍOS Y CÓMO SUPERARLOS", [
    "Desafío: Carrera exigente académicamente",
    "Solución: Dedicación, disciplina y gestión del tiempo",
    "Desafío: Tecnología en constante cambio",
    "Solución: Aprendizaje continuo y actualización constante",
    "Desafío: Competencia laboral",
    "Solución: Especializaciones y desarrollo de habilidades únicas"
])

# Diapositiva 16: Conclusiones
add_content_slide(prs, "CONCLUSIONES", [
    "La Ingeniería en Sistemas es una carrera con gran futuro",
    "Ofrece múltiples oportunidades de desarrollo profesional",
    "Permite contribuir a la transformación digital",
    "Requiere compromiso, dedicación y pasión por la tecnología",
    "Es una inversión en mi futuro profesional y personal",
    "Alineada con mis intereses y habilidades"
])

# Diapositiva 17: Cierre
slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(slide_layout)
title_shape = slide.shapes.title
subtitle_shape = slide.placeholders[1]
title_shape.text = "¡GRACIAS!"
subtitle_shape.text = "Mi Proyecto de Vida: Ingeniería en Sistemas\n\n\"La tecnología es mejor cuando acerca a las personas\" - Matt Mullenweg"
title_shape.text_frame.paragraphs[0].font.size = Pt(54)
title_shape.text_frame.paragraphs[0].font.bold = True
title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

# Guardar presentación
prs.save('/vercel/sandbox/Proyecto_Vida_Ingenieria_Sistemas.pptx')
print("✅ Presentación creada exitosamente: Proyecto_Vida_Ingenieria_Sistemas.pptx")
print("\nLa presentación incluye 17 diapositivas sobre:")
print("- Introducción a Ingeniería en Sistemas")
print("- Perfil profesional y competencias")
print("- Oportunidades laborales y salarios")
print("- Plan de estudios y universidades")
print("- Objetivos y plan de acción personal")
print("- Tendencias tecnológicas actuales")
print("- Conclusiones y cierre")
