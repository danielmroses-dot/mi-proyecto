$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$outFile = Join-Path $PSScriptRoot 'Tesis_Riesgos_Psicosociales_ENTREGABLE_FINAL.docx'
$tmp = Join-Path $PSScriptRoot '_docx_build_final'
if (Test-Path $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force }
New-Item -ItemType Directory -Path $tmp | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tmp '_rels') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tmp 'word') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tmp 'word\_rels') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tmp 'docProps') | Out-Null

function X([string]$s) {
  if ($null -eq $s) { return '' }
  return [System.Security.SecurityElement]::Escape($s)
}

function Para([string]$text, [string]$style = 'Normal', [string]$jc = '') {
  $pPr = ''
  if ($style -ne 'Normal' -or $jc) {
    $styleXml = if ($style -ne 'Normal') { "<w:pStyle w:val=`"$(X $style)`"/>" } else { '' }
    $jcXml = if ($jc) { "<w:jc w:val=`"$jc`"/>" } else { '' }
    $pPr = "<w:pPr>$styleXml$jcXml</w:pPr>"
  }
  return "<w:p>$pPr<w:r><w:t xml:space=`"preserve`">$(X $text)</w:t></w:r></w:p>"
}

function PageBreak() {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
}

function Table($rows) {
  $xml = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/></w:tblBorders></w:tblPr>'
  foreach ($row in $rows) {
    $xml += '<w:tr>'
    foreach ($cell in $row) {
      $xml += '<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>' + (Para $cell 'Normal') + '</w:tc>'
    }
    $xml += '</w:tr>'
  }
  $xml += '</w:tbl>'
  return $xml
}

$body = New-Object System.Collections.Generic.List[string]

$body.Add((Para 'UNIVERSIDAD NACIONAL DE SAN AGUSTÍN DE AREQUIPA' 'Title' 'center'))
$body.Add((Para 'ESCUELA DE POSGRADO' 'Subtitle' 'center'))
$body.Add((Para 'UNIDAD DE POSGRADO DE LA FACULTAD DE INGENIERÍA INDUSTRIAL' 'Subtitle' 'center'))
$body.Add((Para '' 'Normal'))
$body.Add((Para 'Evaluación de riesgos psicosociales mediante el método CENSOPAS-COPSOQ y propuesta de intervención psicosocial digital en los trabajadores de UNISPAN PERÚ S.A., 2026' 'Title' 'center'))
$body.Add((Para '' 'Normal'))
$body.Add((Para 'Proyecto de tesis presentado por:' 'Normal' 'center'))
$body.Add((Para 'Rosas Jimenez, Daniel Mauricio' 'Subtitle' 'center'))
$body.Add((Para 'Para optar el Grado Académico de Maestro en Ciencias con mención en Seguridad y Medio Ambiente' 'Normal' 'center'))
$body.Add((Para 'Asesor: Dr. Fredy Nicolás Molina Rodríguez' 'Normal' 'center'))
$body.Add((Para 'Lima - Perú' 'Normal' 'center'))
$body.Add((Para '2026' 'Normal' 'center'))
$body.Add((PageBreak))

$body.Add((Para 'ÍNDICE' 'Heading1'))
$body.Add((Para 'GENERALIDADES' 'Normal'))
$body.Add((Para 'I. DESCRIPCIÓN DEL PROYECTO' 'Normal'))
$body.Add((Para '1. Planteamiento del problema' 'Normal'))
$body.Add((Para '2. Formulación del problema' 'Normal'))
$body.Add((Para '3. Objetivos' 'Normal'))
$body.Add((Para '4. Justificación' 'Normal'))
$body.Add((Para '5. Hipótesis' 'Normal'))
$body.Add((Para '6. Variables y operacionalización' 'Normal'))
$body.Add((Para 'II. MARCO TEÓRICO' 'Normal'))
$body.Add((Para 'III. METODOLOGÍA' 'Normal'))
$body.Add((Para 'IV. CRONOGRAMA Y PRESUPUESTO' 'Normal'))
$body.Add((Para 'REFERENCIAS' 'Normal'))
$body.Add((Para 'ANEXOS' 'Normal'))
$body.Add((PageBreak))

$body.Add((Para 'GENERALIDADES' 'Heading1'))
$body.Add((Para 'Datos del proyecto' 'Heading2'))
$body.Add((Table @(
  @('Título del proyecto', 'Evaluación de riesgos psicosociales mediante el método CENSOPAS-COPSOQ y propuesta de intervención psicosocial digital en los trabajadores de UNISPAN PERÚ S.A., 2026'),
  @('Línea de investigación', 'Seguridad, salud ocupacional, gestión preventiva y medio ambiente de trabajo'),
  @('Tipo de investigación por finalidad', 'Aplicada'),
  @('Enfoque', 'Cuantitativo'),
  @('Diseño', 'Preexperimental de un solo grupo con pretest y postest'),
  @('Localización', 'UNISPAN PERÚ S.A.'),
  @('Duración estimada', '12 meses'),
  @('Tesista', 'Rosas Jimenez, Daniel Mauricio'),
  @('Asesor', 'Dr. Fredy Nicolás Molina Rodríguez')
)))

$body.Add((Para 'I. DESCRIPCIÓN DEL PROYECTO' 'Heading1'))
$body.Add((Para '1. Planteamiento del problema' 'Heading2'))
$body.Add((Para 'Los factores de riesgo psicosocial en el trabajo se vinculan con la organización de las tareas, las exigencias del puesto, el grado de autonomía, la calidad del liderazgo, el apoyo social, el reconocimiento, la justicia organizacional y el conflicto entre la vida laboral y familiar. Cuando estas condiciones no son gestionadas de manera preventiva, pueden afectar la salud psicológica, la satisfacción laboral, el clima organizacional y la continuidad operativa de la empresa. La ISO 45003:2021 reconoce que la gestión de los riesgos psicosociales forma parte del sistema de seguridad y salud en el trabajo y debe orientarse a prevenir daños, promover bienestar y mejorar de forma continua los lugares de trabajo (ISO, 2021).'))
$body.Add((Para 'En el contexto internacional, el cuestionario COPSOQ se ha consolidado como una herramienta técnica para evaluar dimensiones psicosociales laborales. Su desarrollo original propuso un instrumento integral para diagnosticar y mejorar el ambiente psicosocial en el trabajo (Kristensen et al., 2005). Posteriormente, la red internacional COPSOQ actualizó el instrumento para favorecer su uso comparativo, su adaptación cultural y su aplicación preventiva en organizaciones de distintos sectores (Burr et al., 2019).'))
$body.Add((Para 'En el Perú, la Ley N.° 29783, Ley de Seguridad y Salud en el Trabajo, establece el deber de prevención del empleador y la obligación de gestionar los riesgos vinculados con la seguridad y la salud de los trabajadores (Congreso de la República del Perú, 2011). Asimismo, el Reglamento de la Ley N.° 29783 exige una gestión sistemática de peligros y riesgos dentro del sistema de seguridad y salud en el trabajo (Presidencia del Consejo de Ministros, 2012). En ese marco, la evaluación de riesgos psicosociales debe ser entendida como una actividad preventiva y organizacional, no como una medición aislada ni individualizante.'))
$body.Add((Para 'UNISPAN PERÚ S.A. cuenta con una población aproximada de 88 trabajadores. Por su composición operativa y administrativa, la empresa requiere una evaluación psicosocial que permita identificar dimensiones críticas y traducir los resultados en medidas concretas de intervención. El problema no se limita a conocer el nivel de exposición inicial, sino a establecer un ciclo de diagnóstico, intervención digital, seguimiento y reevaluación que permita verificar cambios entre dos momentos de medición.'))
$body.Add((Para '2. Formulación del problema' 'Heading2'))
$body.Add((Para 'Problema general' 'Heading3'))
$body.Add((Para '¿De qué manera la implementación de un programa de intervención psicosocial digital, basado en el método CENSOPAS-COPSOQ, contribuye a mejorar la exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A., 2026?'))
$body.Add((Para 'Problemas específicos' 'Heading3'))
$body.Add((Para '1. ¿Cuál es el nivel inicial de exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A. mediante el método CENSOPAS-COPSOQ?'))
$body.Add((Para '2. ¿Qué dimensiones psicosociales presentan mayor nivel de exposición y requieren priorización preventiva?'))
$body.Add((Para '3. ¿Cómo debe estructurarse un programa de intervención psicosocial digital según los resultados del diagnóstico inicial?'))
$body.Add((Para '4. ¿Qué cambios se observan en la exposición a factores de riesgo psicosocial después de la intervención digital?'))
$body.Add((Para '5. ¿Existen diferencias estadísticamente significativas entre los resultados del pretest y del postest?'))

$body.Add((Para '3. Objetivos' 'Heading2'))
$body.Add((Para 'Objetivo general' 'Heading3'))
$body.Add((Para 'Determinar de qué manera la implementación de un programa de intervención psicosocial digital, basado en el método CENSOPAS-COPSOQ, contribuye a mejorar la exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A., 2026.'))
$body.Add((Para 'Objetivos específicos' 'Heading3'))
$body.Add((Para '1. Identificar el nivel inicial de exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A. mediante el método CENSOPAS-COPSOQ.'))
$body.Add((Para '2. Determinar las dimensiones psicosociales con mayor nivel de exposición para priorizar la intervención preventiva.'))
$body.Add((Para '3. Diseñar un programa de intervención psicosocial digital en función de los resultados del diagnóstico inicial.'))
$body.Add((Para '4. Implementar el programa de intervención digital durante el periodo establecido por la investigación.'))
$body.Add((Para '5. Comparar los resultados del pretest y del postest para verificar cambios en la exposición a factores de riesgo psicosocial.'))

$body.Add((Para '4. Justificación de la investigación' 'Heading2'))
$body.Add((Para 'Justificación práctica' 'Heading3'))
$body.Add((Para 'La investigación permitirá a UNISPAN PERÚ S.A. contar con un diagnóstico psicosocial organizado y con una propuesta digital de intervención orientada al seguimiento preventivo. El valor práctico se encuentra en transformar los resultados del CENSOPAS-COPSOQ en acciones de gestión que puedan ser monitoreadas y reevaluadas.'))
$body.Add((Para 'Justificación teórica' 'Heading3'))
$body.Add((Para 'El estudio se sustenta en modelos y herramientas reconocidas de evaluación psicosocial, particularmente el COPSOQ y la ISO 45003:2021. Estos enfoques permiten comprender los riesgos psicosociales como condiciones del trabajo y no como características personales del trabajador (Burr et al., 2019; ISO, 2021; Kristensen et al., 2005).'))
$body.Add((Para 'Justificación metodológica' 'Heading3'))
$body.Add((Para 'El diseño preexperimental con pretest y postest es pertinente porque permite medir a un mismo grupo antes y después de una intervención. Aunque no incorpora grupo control, resulta adecuado para investigaciones aplicadas en una organización concreta, especialmente cuando se busca evaluar cambios iniciales y proponer mejoras preventivas.'))
$body.Add((Para 'Justificación social' 'Heading3'))
$body.Add((Para 'La prevención de riesgos psicosociales favorece el bienestar de los trabajadores y contribuye a un entorno laboral más saludable. La Organización Mundial de la Salud recomienda intervenciones organizacionales y acciones de protección de la salud mental en el trabajo, por lo que la presente investigación se alinea con una preocupación actual de salud pública y gestión empresarial (WHO, 2022).'))
$body.Add((Para 'Justificación legal' 'Heading3'))
$body.Add((Para 'La investigación se vincula con el deber de prevención establecido por la Ley N.° 29783 y su reglamento. Además, considera los formatos referenciales del sistema de gestión de seguridad y salud en el trabajo aprobados por la Resolución Ministerial N.° 050-2013-TR, en tanto orientan el registro, la documentación y el seguimiento de acciones preventivas (Congreso de la República del Perú, 2011; Ministerio de Trabajo y Promoción del Empleo, 2013).'))

$body.Add((Para '5. Hipótesis' 'Heading2'))
$body.Add((Para 'Hipótesis general' 'Heading3'))
$body.Add((Para 'La implementación de un programa de intervención psicosocial digital, basado en el método CENSOPAS-COPSOQ, mejora significativamente la exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A., 2026.'))
$body.Add((Para 'Hipótesis específicas' 'Heading3'))
$body.Add((Para '1. El nivel inicial de exposición a factores de riesgo psicosocial en los trabajadores de UNISPAN PERÚ S.A. presenta dimensiones críticas que requieren intervención.'))
$body.Add((Para '2. Las dimensiones con mayor exposición permiten priorizar acciones preventivas dentro del programa digital.'))
$body.Add((Para '3. El programa de intervención psicosocial digital puede estructurarse coherentemente a partir del diagnóstico inicial.'))
$body.Add((Para '4. Después de la intervención digital se observan mejoras en la exposición a factores de riesgo psicosocial.'))
$body.Add((Para '5. Existen diferencias estadísticamente significativas entre los resultados del pretest y del postest.'))

$body.Add((Para '6. Variables y operacionalización' 'Heading2'))
$body.Add((Table @(
  @('Variable', 'Definición operacional', 'Dimensiones', 'Indicadores', 'Técnica', 'Instrumento', 'Escala'),
  @('Variable independiente: Programa de intervención psicosocial digital', 'Conjunto organizado de acciones digitales orientadas a informar, monitorear y promover mejoras preventivas sobre dimensiones psicosociales priorizadas.', 'Diagnóstico inicial; diseño de intervención; implementación; seguimiento; reevaluación.', 'Aplicación del pretest; selección de dimensiones críticas; módulos o acciones digitales; registro de participación; aplicación del postest.', 'Encuesta y registro documental.', 'Ficha de intervención y CENSOPAS-COPSOQ.', 'Nominal y ordinal.'),
  @('Variable dependiente: Exposición a factores de riesgo psicosocial', 'Nivel grupal de exposición a condiciones laborales que pueden afectar la salud psicológica y social de los trabajadores.', 'Exigencias psicológicas; doble presencia; control sobre el trabajo; apoyo social y liderazgo; compensaciones; capital social.', 'Exigencias cuantitativas y emocionales; conflicto trabajo-familia; influencia y desarrollo; apoyo de superiores y compañeros; reconocimiento e inseguridad; justicia y confianza.', 'Encuesta.', 'CENSOPAS-COPSOQ, versión aplicable al centro de trabajo.', 'Ordinal.')
)))

$body.Add((Para 'II. MARCO TEÓRICO' 'Heading1'))
$body.Add((Para '1. Antecedentes y bases conceptuales' 'Heading2'))
$body.Add((Para 'Los riesgos psicosociales laborales comprenden aquellas condiciones relacionadas con el diseño, la organización y la gestión del trabajo que pueden afectar la salud mental, física y social de los trabajadores. La literatura reconoce que estos riesgos no deben tratarse como problemas individuales, sino como condiciones de exposición que requieren evaluación colectiva y medidas preventivas en el centro laboral.'))
$body.Add((Para 'El COPSOQ fue desarrollado como un cuestionario multidimensional para evaluar factores psicosociales laborales y promover mejoras en el ambiente de trabajo. Su fortaleza consiste en integrar dimensiones vinculadas con exigencias, influencia, apoyo, liderazgo, inseguridad, reconocimiento y salud, lo que permite una lectura amplia del entorno psicosocial (Kristensen et al., 2005). La tercera versión del instrumento refuerza su carácter internacional y su orientación comparativa para distintos contextos organizacionales (Burr et al., 2019).'))
$body.Add((Para 'La ISO 45003:2021 complementa este enfoque porque plantea que la salud psicológica debe gestionarse dentro del sistema de seguridad y salud en el trabajo. En esa lógica, identificar los peligros psicosociales, evaluar riesgos, implementar controles y revisar resultados forma parte de una gestión preventiva sistemática (ISO, 2021).'))
$body.Add((Para '2. Programa de intervención psicosocial digital' 'Heading2'))
$body.Add((Para 'Para la presente investigación, el programa de intervención psicosocial digital se define como una estrategia organizada que usa recursos digitales para comunicar resultados generales, priorizar dimensiones críticas, ejecutar acciones preventivas y facilitar el seguimiento. Su propósito no es diagnosticar clínicamente a los trabajadores, sino apoyar la gestión organizacional de condiciones psicosociales.'))
$body.Add((Para 'El programa puede incluir módulos de información preventiva, recomendaciones por dimensión, reportes grupales, alertas de seguimiento, compromisos de mejora y reevaluación posterior. Su diseño debe respetar anonimato, confidencialidad y enfoque grupal, evitando decisiones individuales basadas en respuestas personales.'))

$body.Add((Para 'III. METODOLOGÍA' 'Heading1'))
$body.Add((Para '1. Enfoque, tipo y diseño' 'Heading2'))
$body.Add((Para 'La investigación presenta un enfoque cuantitativo, porque medirá la exposición a factores de riesgo psicosocial mediante puntajes obtenidos con el CENSOPAS-COPSOQ. Es aplicada, porque busca resolver una necesidad preventiva concreta en UNISPAN PERÚ S.A. El diseño es preexperimental de un solo grupo con pretest y postest, representado de la siguiente manera: G: O1 - X - O2. En este esquema, G corresponde al grupo de trabajadores, O1 al pretest, X a la intervención psicosocial digital y O2 al postest.'))
$body.Add((Para '2. Población, muestra y muestreo' 'Heading2'))
$body.Add((Para 'La población está conformada por 88 trabajadores de UNISPAN PERÚ S.A. Debido al tamaño accesible de la población y al propósito preventivo del estudio, se trabajará con muestra censal, es decir, con la totalidad de trabajadores que cumplan los criterios de inclusión. El muestreo será no probabilístico por conveniencia y censal, porque el interés de la investigación es intervenir y evaluar al grupo laboral disponible, no generalizar a una población externa.'))
$body.Add((Para 'Criterios de inclusión' 'Heading3'))
$body.Add((Para 'Se incluirá a los trabajadores con vínculo laboral activo durante el pretest y el postest, que acepten participar voluntariamente y que completen ambos momentos de evaluación.'))
$body.Add((Para 'Criterios de exclusión' 'Heading3'))
$body.Add((Para 'Se excluirá a los trabajadores que no completen alguno de los dos momentos de evaluación, se encuentren con ausencia prolongada durante la aplicación o presenten registros incompletos que impidan el análisis.'))
$body.Add((Para '3. Técnica e instrumento' 'Heading2'))
$body.Add((Para 'La técnica principal será la encuesta. El instrumento será el CENSOPAS-COPSOQ en la versión aplicable al tamaño y características del centro laboral. La aplicación se realizará bajo condiciones de anonimato, confidencialidad y orientación grupal.'))
$body.Add((Para '4. Procedimiento de recolección de datos' 'Heading2'))
$body.Add((Para 'Primero, se solicitará autorización institucional y se informará a los trabajadores sobre los objetivos, la voluntariedad y la confidencialidad del estudio. Segundo, se aplicará el pretest con el CENSOPAS-COPSOQ. Tercero, se procesarán los resultados por dimensiones para identificar exposiciones prioritarias. Cuarto, se diseñará e implementará el programa de intervención psicosocial digital. Quinto, se aplicará el postest bajo condiciones equivalentes. Finalmente, se compararán los resultados para determinar cambios entre ambos momentos.'))
$body.Add((Para '5. Técnica de análisis de datos' 'Heading2'))
$body.Add((Para 'Los datos serán organizados en una base estadística y analizados mediante estadística descriptiva e inferencial. La estadística descriptiva presentará frecuencias, porcentajes, medias y desviaciones estándar por dimensión. Para comparar el pretest y el postest se verificará primero la normalidad de los datos. Si se cumplen supuestos paramétricos, se aplicará la prueba t de Student para muestras relacionadas; si no se cumplen, se utilizará la prueba no paramétrica de Wilcoxon. El nivel de significancia será 0.05.'))

$body.Add((Para 'IV. CRONOGRAMA Y PRESUPUESTO' 'Heading1'))
$body.Add((Para 'Cronograma referencial' 'Heading2'))
$body.Add((Table @(
  @('Actividad', 'Mes 1-2', 'Mes 3-4', 'Mes 5-6', 'Mes 7-8', 'Mes 9-10', 'Mes 11-12'),
  @('Revisión bibliográfica y ajuste del proyecto', 'X', '', '', '', '', ''),
  @('Validación operativa del instrumento y permisos', '', 'X', '', '', '', ''),
  @('Aplicación del pretest', '', 'X', '', '', '', ''),
  @('Diseño del programa digital', '', '', 'X', '', '', ''),
  @('Implementación de la intervención', '', '', '', 'X', '', ''),
  @('Aplicación del postest y análisis estadístico', '', '', '', '', 'X', ''),
  @('Redacción final y sustentación', '', '', '', '', '', 'X')
)))
$body.Add((Para 'Presupuesto referencial' 'Heading2'))
$body.Add((Table @(
  @('Concepto', 'Monto estimado (S/)'),
  @('Materiales, impresiones y empastado', '300.00'),
  @('Diseño funcional del aplicativo o tablero digital', '3,500.00'),
  @('Procesamiento estadístico y soporte técnico', '1,200.00'),
  @('Movilidad y coordinación interna', '500.00'),
  @('Contingencias', '500.00'),
  @('Total estimado', '6,000.00')
)))

$body.Add((Para 'V. MATRIZ DE CONSISTENCIA' 'Heading1'))
$body.Add((Table @(
  @('Título', 'Problema general', 'Objetivo general', 'Hipótesis general', 'Variables', 'Diseño'),
  @('Evaluación de riesgos psicosociales mediante el método CENSOPAS-COPSOQ y propuesta de intervención psicosocial digital en los trabajadores de UNISPAN PERÚ S.A., 2026', '¿De qué manera la implementación de un programa de intervención psicosocial digital contribuye a mejorar la exposición a factores de riesgo psicosocial?', 'Determinar de qué manera la implementación del programa contribuye a mejorar la exposición a factores de riesgo psicosocial.', 'La implementación del programa mejora significativamente la exposición a factores de riesgo psicosocial.', 'Independiente: programa de intervención psicosocial digital. Dependiente: exposición a factores de riesgo psicosocial.', 'Preexperimental de un solo grupo con pretest y postest.')
)))

$body.Add((Para 'REFERENCIAS' 'Heading1'))
$refs = @(
  'Burr, H., Berthelsen, H., Moncada, S., Nübling, M., Dupret, E., Demiral, Y., Oudyk, J., Kristensen, T. S., Llorens, C., Navarro, A., Lincke, H.-J., Bocéréan, C., Sahan, C., Smith, P., Pohrt, A., & the International COPSOQ Network. (2019). The third version of the Copenhagen Psychosocial Questionnaire. Safety and Health at Work, 10(4), 482-503. https://doi.org/10.1016/j.shaw.2019.10.002',
  'Congreso de la República del Perú. (2011). Ley N.° 29783, Ley de Seguridad y Salud en el Trabajo. Plataforma del Estado Peruano. https://www.gob.pe/institucion/congreso-de-la-republica/normas-legales/462576-29783',
  'International Organization for Standardization. (2021). ISO 45003:2021 Occupational health and safety management - Psychological health and safety at work - Guidelines for managing psychosocial risks. https://www.iso.org/standard/64283.html',
  'Kristensen, T. S., Hannerz, H., Høgh, A., & Borg, V. (2005). The Copenhagen Psychosocial Questionnaire: A tool for the assessment and improvement of the psychosocial work environment. Scandinavian Journal of Work, Environment & Health, 31(6), 438-449. https://doi.org/10.5271/sjweh.948',
  'Ministerio de Trabajo y Promoción del Empleo. (2013). Resolución Ministerial N.° 050-2013-TR. Plataforma del Estado Peruano. https://www.gob.pe/institucion/mtpe/normas-legales/288031-050-2013-tr',
  'Presidencia del Consejo de Ministros. (2012). Decreto Supremo N.° 005-2012-TR, Reglamento de la Ley N.° 29783, Ley de Seguridad y Salud en el Trabajo.',
  'World Health Organization. (2022). WHO guidelines on mental health at work. https://www.who.int/publications/i/item/9789240053052'
)
foreach ($r in $refs) { $body.Add((Para $r 'Reference')) }

$body.Add((Para 'ANEXOS' 'Heading1'))
$body.Add((Para 'Anexo 1. Instrumento CENSOPAS-COPSOQ aplicable al centro laboral.' 'Normal'))
$body.Add((Para 'Anexo 2. Consentimiento informado y comunicación de confidencialidad.' 'Normal'))
$body.Add((Para 'Anexo 3. Ficha de intervención psicosocial digital.' 'Normal'))
$body.Add((Para 'Anexo 4. Base de datos anonimizada del pretest y postest.' 'Normal'))
$body.Add((Para 'Anexo 5. Evidencia de autorización institucional.' 'Normal'))

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:body>
$($body -join "`n")
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>
</w:body>
</w:document>
"@

$stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="120" w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="240"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="180"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:b/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="100"/></w:pPr><w:rPr><w:b/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="2"/><w:spacing w:before="160" w:after="80"/></w:pPr><w:rPr><w:b/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Reference"><w:name w:val="Reference"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720" w:hanging="720"/><w:spacing w:after="160" w:line="360" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/></w:tblBorders></w:tblPr></w:style>
</w:styles>
"@

$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
'@

$rels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@

$wordRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>
'@

$settings = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:updateFields w:val="true"/></w:settings>
'@

$created = (Get-Date).ToUniversalTime().ToString('s') + 'Z'
$core = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>Tesis Riesgos Psicosociales - Entregable final</dc:title>
<dc:creator>Codex</dc:creator>
<cp:lastModifiedBy>Codex</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">$created</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">$created</dcterms:modified>
</cp:coreProperties>
"@

$app = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Codex OpenXML</Application></Properties>
'@

[System.IO.File]::WriteAllText((Join-Path $tmp '[Content_Types].xml'), $contentTypes, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp '_rels\.rels'), $rels, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'word\_rels\document.xml.rels'), $wordRels, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'word\document.xml'), $documentXml, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'word\styles.xml'), $stylesXml, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'word\settings.xml'), $settings, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'docProps\core.xml'), $core, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText((Join-Path $tmp 'docProps\app.xml'), $app, [System.Text.Encoding]::UTF8)

if (Test-Path $outFile) { Remove-Item -LiteralPath $outFile -Force }
$fs = [System.IO.File]::Open($outFile, [System.IO.FileMode]::CreateNew)
try {
  $archive = [System.IO.Compression.ZipArchive]::new($fs, [System.IO.Compression.ZipArchiveMode]::Create)
  try {
    Get-ChildItem -LiteralPath $tmp -Recurse -File | ForEach-Object {
      $relative = $_.FullName.Substring($tmp.Length + 1).Replace('\', '/')
      [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $relative) | Out-Null
    }
  } finally {
    $archive.Dispose()
  }
} finally {
  $fs.Dispose()
}
Remove-Item -LiteralPath $tmp -Recurse -Force
Write-Output $outFile
