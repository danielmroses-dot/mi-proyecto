$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$outFile = Join-Path $PSScriptRoot 'Tesis_Riesgos_Psicosociales_TIPO_UNSA.docx'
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
$body.Add((Para 'IV. PROPUESTA DE INTERVENCIÓN PSICOSOCIAL DIGITAL' 'Normal'))
$body.Add((Para 'V. RESULTADOS ESPERADOS Y DISCUSIÓN PROYECTADA' 'Normal'))
$body.Add((Para 'VI. CRONOGRAMA Y PRESUPUESTO' 'Normal'))
$body.Add((Para 'VII. MATRIZ DE CONSISTENCIA' 'Normal'))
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

$body.Add((Para '3. Antecedentes internacionales' 'Heading2'))
$body.Add((Para 'A nivel internacional, la investigación sobre factores psicosociales en el trabajo ha evolucionado desde enfoques centrados en el estrés individual hacia modelos organizacionales de prevención. El desarrollo del Copenhagen Psychosocial Questionnaire representó un avance importante porque integró dimensiones de exigencias psicológicas, influencia, posibilidades de desarrollo, apoyo social, liderazgo, inseguridad, reconocimiento y salud, permitiendo que la evaluación psicosocial se realice con una mirada multidimensional y preventiva (Kristensen et al., 2005).'))
$body.Add((Para 'La tercera versión del COPSOQ reforzó su utilidad en contextos multiculturales y en estudios comparativos. Esta versión recoge la experiencia de la red internacional COPSOQ y mantiene una lógica de evaluación que permite identificar dimensiones problemáticas y orientar intervenciones en los centros de trabajo (Burr et al., 2019). Para una empresa como UNISPAN PERÚ S.A., esta perspectiva es pertinente porque permite transformar los resultados del cuestionario en prioridades de gestión preventiva.'))
$body.Add((Para 'La Organización Mundial de la Salud ha señalado que la salud mental en el trabajo requiere acciones sobre la organización, la protección frente a riesgos psicosociales y la promoción de entornos laborales saludables. Esto significa que las intervenciones no deben limitarse a brindar información general al trabajador, sino que deben atender condiciones de trabajo que pueden incrementar la exposición a estrés, agotamiento o malestar psicológico (WHO, 2022).'))
$body.Add((Para 'La Organización Internacional del Trabajo también ha resaltado que el estrés laboral y los riesgos psicosociales constituyen desafíos relevantes para la seguridad y salud en el trabajo. Estos riesgos se relacionan con altas demandas, escaso control, relaciones laborales deterioradas, inseguridad y deficiente organización del trabajo. Por ello, la gestión preventiva requiere identificar fuentes de riesgo, establecer medidas de control y hacer seguimiento a los cambios implementados (ILO, 2016).'))

$body.Add((Para '4. Antecedentes nacionales' 'Heading2'))
$body.Add((Para 'En el Perú, la gestión de los riesgos psicosociales se vincula directamente con el sistema de seguridad y salud en el trabajo. La Ley N.° 29783 establece el deber de prevención y la responsabilidad del empleador de garantizar condiciones laborales seguras y saludables (Congreso de la República del Perú, 2011). Este marco legal permite ubicar la evaluación psicosocial como parte de la gestión preventiva empresarial.'))
$body.Add((Para 'El Reglamento de la Ley N.° 29783 desarrolla obligaciones relacionadas con la identificación de peligros, evaluación de riesgos, controles, capacitación, documentación y mejora continua. Desde esa perspectiva, el estudio de riesgos psicosociales en UNISPAN PERÚ S.A. debe articularse con el sistema de gestión de seguridad y salud en el trabajo y no tratarse como una acción aislada.'))
$body.Add((Para 'La Resolución Ministerial N.° 050-2013-TR aporta formatos referenciales para la documentación del sistema de gestión, lo que resulta útil para ordenar registros de evaluación, planificación, acciones preventivas y seguimiento. En una investigación aplicada, estos elementos fortalecen la trazabilidad metodológica de la intervención y facilitan que los resultados puedan ser utilizados por el área de seguridad y salud en el trabajo.'))

$body.Add((Para '5. Bases teóricas' 'Heading2'))
$body.Add((Para '5.1 Modelo demanda-control' 'Heading3'))
$body.Add((Para 'El modelo demanda-control sostiene que el riesgo de tensión laboral aumenta cuando las exigencias psicológicas son altas y el trabajador dispone de bajo control o poca autonomía para decidir cómo realizar su trabajo. Este enfoque ayuda a interpretar dimensiones como ritmo de trabajo, carga cuantitativa, influencia, posibilidades de desarrollo y sentido del trabajo. En el caso de UNISPAN PERÚ S.A., el modelo permite analizar si las demandas operativas o administrativas se acompañan de suficiente margen de decisión y recursos para responder a ellas.'))
$body.Add((Para '5.2 Modelo esfuerzo-recompensa' 'Heading3'))
$body.Add((Para 'El modelo esfuerzo-recompensa plantea que el malestar laboral puede aumentar cuando existe desequilibrio entre el esfuerzo invertido por el trabajador y las recompensas recibidas, sean económicas, de reconocimiento, estabilidad o desarrollo. Este enfoque es compatible con dimensiones del COPSOQ vinculadas con reconocimiento, inseguridad laboral, justicia organizacional y confianza vertical.'))
$body.Add((Para '5.3 Modelo organizacional de prevención psicosocial' 'Heading3'))
$body.Add((Para 'La prevención psicosocial moderna se centra en las condiciones de organización del trabajo. Bajo este enfoque, los resultados de una encuesta no deben usarse para etiquetar personas, sino para identificar dimensiones colectivas de exposición. Por ello, el presente estudio asume que la intervención digital debe operar a nivel grupal, con reportes agregados, recomendaciones preventivas y seguimiento de acciones por dimensión.'))
$body.Add((Para '5.4 Gestión de riesgos psicosociales según ISO 45003' 'Heading3'))
$body.Add((Para 'La ISO 45003:2021 propone directrices para gestionar la salud psicológica dentro de los sistemas de seguridad y salud en el trabajo. Sus principios son útiles para esta tesis porque establecen una secuencia lógica: identificar peligros psicosociales, evaluar riesgos, implementar controles, consultar a los trabajadores, monitorear resultados y mejorar continuamente. Esta secuencia coincide con el diseño preexperimental de pretest, intervención y postest.'))

$body.Add((Para '6. Dimensiones de evaluación psicosocial' 'Heading2'))
$body.Add((Para 'Exigencias psicológicas del trabajo' 'Heading3'))
$body.Add((Para 'Comprenden condiciones relacionadas con la cantidad de trabajo, presión temporal, ritmo, exigencias emocionales y necesidad de ocultar emociones. Cuando estas exigencias superan los recursos disponibles, pueden incrementar la exposición a estrés y agotamiento.'))
$body.Add((Para 'Doble presencia' 'Heading3'))
$body.Add((Para 'Hace referencia al conflicto entre las demandas laborales y las responsabilidades familiares o personales. En contextos donde los trabajadores afrontan jornadas extensas, turnos o dificultades para conciliar tiempos, esta dimensión puede adquirir especial importancia preventiva.'))
$body.Add((Para 'Control sobre el trabajo' 'Heading3'))
$body.Add((Para 'Incluye influencia, posibilidades de desarrollo, sentido del trabajo y margen de decisión. Un bajo control puede aumentar la percepción de tensión cuando se combina con altas demandas.'))
$body.Add((Para 'Apoyo social y calidad de liderazgo' 'Heading3'))
$body.Add((Para 'Considera el apoyo de compañeros y superiores, la calidad del liderazgo, previsibilidad, claridad de rol, conflicto de rol y sentimiento de grupo. Esta dimensión es clave porque el liderazgo puede funcionar como factor protector o como fuente de exposición psicosocial.'))
$body.Add((Para 'Compensaciones del trabajo' 'Heading3'))
$body.Add((Para 'Incluye reconocimiento, inseguridad sobre el empleo e inseguridad sobre las condiciones de trabajo. La percepción de bajo reconocimiento o incertidumbre puede afectar el compromiso y el bienestar laboral.'))
$body.Add((Para 'Capital social' 'Heading3'))
$body.Add((Para 'Comprende justicia organizacional y confianza vertical. Cuando los trabajadores perciben decisiones justas y comunicación confiable, se fortalece el clima preventivo y la disposición a participar en acciones de mejora.'))

$body.Add((Para '7. Definición de términos básicos' 'Heading2'))
$body.Add((Para 'Riesgo psicosocial laboral: condición de la organización del trabajo, del contenido de la tarea o de las relaciones laborales que puede afectar la salud psicológica, física o social del trabajador.'))
$body.Add((Para 'Exposición psicosocial: nivel en que un grupo laboral se encuentra sometido a factores psicosociales evaluados mediante dimensiones y subdimensiones del instrumento aplicado.'))
$body.Add((Para 'CENSOPAS-COPSOQ: método de evaluación de factores psicosociales laborales basado en la tradición COPSOQ y adaptado para su aplicación preventiva en centros de trabajo peruanos.'))
$body.Add((Para 'Intervención psicosocial digital: conjunto de acciones preventivas apoyadas en recursos digitales para informar, monitorear, priorizar y acompañar mejoras organizacionales frente a riesgos psicosociales.'))
$body.Add((Para 'Pretest: medición inicial realizada antes de la intervención digital.'))
$body.Add((Para 'Postest: medición posterior aplicada después de la intervención digital para comparar cambios en las dimensiones evaluadas.'))
$body.Add((Para 'Muestra censal: selección de la totalidad de integrantes de una población accesible, utilizada cuando el número de participantes permite incluir a todo el grupo laboral.'))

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

$body.Add((Para '6. Validez y confiabilidad' 'Heading2'))
$body.Add((Para 'La validez del estudio se apoyará en el uso de un instrumento reconocido para la evaluación de factores psicosociales laborales. Asimismo, se verificará que la versión empleada sea pertinente para el tamaño del centro laboral y para los objetivos de la investigación. Antes de la aplicación formal, se revisará la comprensión de las instrucciones, la pertinencia del procedimiento y las condiciones de confidencialidad.'))
$body.Add((Para 'La confiabilidad se abordará mediante la revisión de consistencia interna de las dimensiones del instrumento cuando la base de datos lo permita. Para ello, podrá calcularse el alfa de Cronbach por dimensión o escala, siempre que el número de ítems y la naturaleza de los datos lo justifiquen. En caso de que el instrumento oficial ya establezca criterios técnicos de interpretación, estos serán respetados para no alterar la metodología de evaluación.'))
$body.Add((Para '7. Consideraciones éticas' 'Heading2'))
$body.Add((Para 'La investigación se desarrollará respetando la participación voluntaria, el anonimato, la confidencialidad y el uso exclusivo de la información con fines académicos y preventivos. Los resultados serán reportados de manera agregada, evitando la identificación individual de trabajadores. Ningún resultado individual será utilizado para decisiones disciplinarias, evaluación de desempeño o acciones laborales particulares.'))
$body.Add((Para 'Antes de aplicar el cuestionario, los participantes recibirán información sobre los objetivos del estudio, el carácter voluntario de su participación, la posibilidad de no responder y las condiciones de protección de datos. La empresa recibirá resultados generales por dimensión, junto con recomendaciones preventivas orientadas a la mejora del ambiente de trabajo.'))
$body.Add((Para '8. Limitaciones metodológicas' 'Heading2'))
$body.Add((Para 'El diseño preexperimental permite observar cambios entre el pretest y el postest, pero no ofrece el mismo nivel de control causal que un diseño experimental con grupo control. Por ello, los resultados deberán interpretarse como evidencia aplicada de mejora o variación en el grupo evaluado, sin atribuir causalidad absoluta.'))
$body.Add((Para 'Otra limitación posible es la pérdida de participantes entre el pretest y el postest, especialmente si existen rotaciones, licencias, ausencias o cambios de puesto durante el periodo de intervención. Para reducir este riesgo, se programará la aplicación en coordinación con la empresa y se establecerán criterios de inclusión y exclusión claros.'))
$body.Add((Para '9. Estructura del programa de intervención psicosocial digital' 'Heading2'))
$body.Add((Para 'El programa de intervención psicosocial digital se organizará en cinco fases. La primera fase será el diagnóstico, donde se aplicará el pretest y se identificarán dimensiones críticas. La segunda fase será la priorización, donde se seleccionarán las dimensiones que requieren intervención inmediata. La tercera fase será el diseño de acciones digitales, que podrá incluir módulos informativos, recomendaciones por dimensión, reportes ejecutivos y recordatorios preventivos. La cuarta fase será la implementación, donde se ejecutarán las acciones acordadas. La quinta fase será la reevaluación mediante postest.'))
$body.Add((Table @(
  @('Fase', 'Propósito', 'Actividad principal', 'Producto esperado'),
  @('Diagnóstico', 'Conocer la exposición inicial.', 'Aplicación del CENSOPAS-COPSOQ.', 'Reporte de pretest por dimensiones.'),
  @('Priorización', 'Seleccionar dimensiones críticas.', 'Análisis de niveles de exposición.', 'Lista de dimensiones priorizadas.'),
  @('Diseño digital', 'Traducir hallazgos en acciones.', 'Construcción de módulos, alertas o reportes.', 'Plan de intervención digital.'),
  @('Implementación', 'Ejecutar acciones preventivas.', 'Difusión, seguimiento y registro.', 'Evidencia de intervención.'),
  @('Reevaluación', 'Medir cambios posteriores.', 'Aplicación del postest.', 'Comparación pretest-postest.')
)))
$body.Add((Para '10. Plan de análisis estadístico' 'Heading2'))
$body.Add((Table @(
  @('Objetivo específico', 'Análisis descriptivo', 'Análisis inferencial', 'Resultado esperado'),
  @('Identificar nivel inicial de exposición.', 'Frecuencias, porcentajes y medidas de tendencia central por dimensión.', 'No aplica en la fase descriptiva inicial.', 'Perfil psicosocial inicial.'),
  @('Determinar dimensiones críticas.', 'Comparación de puntajes y niveles por dimensión.', 'No aplica o contraste exploratorio según datos.', 'Priorización de dimensiones.'),
  @('Comparar pretest y postest.', 'Medias, desviaciones estándar y variaciones porcentuales.', 't de Student para muestras relacionadas o Wilcoxon.', 'Evidencia de cambio posterior a la intervención.'),
  @('Evaluar significancia estadística.', 'Resumen de diferencias por dimensión.', 'p valor con significancia de 0.05.', 'Aceptación o rechazo de hipótesis.')
)))

$body.Add((Para 'IV. PROPUESTA DE INTERVENCIÓN PSICOSOCIAL DIGITAL' 'Heading1'))
$body.Add((Para '1. Fundamentación de la propuesta' 'Heading2'))
$body.Add((Para 'La propuesta de intervención psicosocial digital se fundamenta en la necesidad de convertir el diagnóstico en acciones preventivas verificables. En muchas organizaciones, la evaluación de riesgos psicosociales se limita a la aplicación de cuestionarios y a la presentación de resultados generales; sin embargo, ese procedimiento es insuficiente si no se acompaña de medidas de mejora, responsables, plazos y seguimiento. Por ello, la presente tesis plantea que la herramienta digital no reemplace la gestión humana del sistema de seguridad y salud en el trabajo, sino que la fortalezca mediante organización de información, trazabilidad y comunicación preventiva.'))
$body.Add((Para 'La intervención digital debe respetar tres principios. Primero, anonimato: los datos individuales no deben ser visibles para jefaturas ni usarse para decisiones laborales. Segundo, enfoque grupal: la interpretación debe centrarse en dimensiones y áreas agregadas, no en perfiles personales. Tercero, acción preventiva: cada dimensión priorizada debe asociarse con actividades concretas que puedan ejecutarse, monitorearse y reevaluarse.'))
$body.Add((Para '2. Objetivo de la propuesta digital' 'Heading2'))
$body.Add((Para 'Diseñar e implementar un programa digital de apoyo a la prevención psicosocial que permita registrar el diagnóstico inicial, priorizar dimensiones críticas, comunicar medidas preventivas, hacer seguimiento a compromisos y comparar los resultados del pretest y postest en los trabajadores de UNISPAN PERÚ S.A.'))
$body.Add((Para '3. Alcance funcional' 'Heading2'))
$body.Add((Para 'El aplicativo o tablero digital tendrá un alcance preventivo, informativo y de seguimiento. No tendrá finalidad clínica ni sustituirá evaluaciones médicas, psicológicas o legales. Su uso estará orientado al área de seguridad y salud en el trabajo, recursos humanos y responsables de gestión, quienes deberán revisar reportes agregados y coordinar medidas de mejora.'))
$body.Add((Table @(
  @('Módulo', 'Función', 'Usuario responsable', 'Producto'),
  @('Registro de diagnóstico', 'Cargar o consolidar resultados del pretest por dimensión.', 'SST', 'Perfil inicial de exposición.'),
  @('Priorización', 'Identificar dimensiones con mayor exposición.', 'SST / Gerencia', 'Ranking de dimensiones críticas.'),
  @('Plan de acción', 'Asignar acciones, responsables y plazos.', 'SST / RR. HH. / Jefaturas', 'Plan preventivo digital.'),
  @('Comunicación preventiva', 'Difundir mensajes, pautas y recomendaciones.', 'SST / RR. HH.', 'Registro de comunicaciones.'),
  @('Seguimiento', 'Monitorear avance de compromisos.', 'SST / Gerencia', 'Tablero de cumplimiento.'),
  @('Reevaluación', 'Comparar pretest y postest.', 'SST / Tesista', 'Reporte comparativo.')
)))
$body.Add((Para '4. Requisitos de confidencialidad y protección de información' 'Heading2'))
$body.Add((Para 'La información del programa deberá almacenarse de forma anonimizada. El código de participante, si se utiliza, deberá impedir la identificación directa por parte de jefaturas. Los reportes deberán presentarse por dimensiones y grupos suficientemente amplios para evitar inferencias personales. Cuando una unidad o área tenga pocos trabajadores, sus resultados podrán integrarse a un grupo mayor para preservar la confidencialidad.'))
$body.Add((Para 'El acceso a la información deberá definirse por roles. El tesista podrá manejar la base anonimizada para fines académicos; el área de seguridad y salud en el trabajo podrá acceder a reportes consolidados; la gerencia recibirá indicadores generales y avances de intervención; y los trabajadores recibirán comunicaciones preventivas sin exposición de datos individuales.'))
$body.Add((Para '5. Componentes de intervención por dimensión' 'Heading2'))
$body.Add((Table @(
  @('Dimensión', 'Riesgo organizacional asociado', 'Acción digital preventiva', 'Indicador de seguimiento'),
  @('Exigencias psicológicas', 'Carga elevada, ritmo intenso o presión temporal.', 'Registro de alertas por carga y recomendaciones de priorización.', 'Número de acciones de ajuste revisadas.'),
  @('Doble presencia', 'Conflicto entre trabajo y responsabilidades familiares.', 'Mensajes sobre planificación, horarios y coordinación preventiva.', 'Número de comunicaciones y acuerdos revisados.'),
  @('Control sobre el trabajo', 'Baja autonomía o escasa participación.', 'Encuestas breves de percepción y registro de propuestas de mejora.', 'Número de propuestas recibidas y atendidas.'),
  @('Apoyo social y liderazgo', 'Débil acompañamiento de superiores o compañeros.', 'Microcontenidos de liderazgo preventivo y seguimiento de reuniones.', 'Reuniones ejecutadas frente a reuniones programadas.'),
  @('Compensaciones', 'Bajo reconocimiento o inseguridad percibida.', 'Comunicación de criterios de reconocimiento y canales de consulta.', 'Acciones de reconocimiento registradas.'),
  @('Capital social', 'Baja confianza o percepción de injusticia.', 'Tablero de compromisos y avance de mejoras.', 'Porcentaje de compromisos cumplidos.')
)))
$body.Add((Para '6. Flujo operativo de la intervención' 'Heading2'))
$body.Add((Para 'El flujo operativo inicia con la aplicación del pretest. Luego se consolidan resultados por dimensiones y se elabora un reporte inicial. Con base en ese reporte se realiza una reunión técnica con los responsables de seguridad y salud en el trabajo, recursos humanos y gerencia para definir prioridades. Posteriormente, se cargan las acciones en el tablero digital, asignando responsables y plazos. Durante la implementación se registran evidencias de comunicación, reuniones o acciones ejecutadas. Finalmente, se aplica el postest y se comparan los resultados.'))
$body.Add((Para 'El flujo debe documentarse porque la trazabilidad es una condición necesaria para interpretar los cambios observados. Si una dimensión mejora, será importante revisar qué acciones se implementaron y con qué nivel de cumplimiento. Si una dimensión no mejora, deberá analizarse si la acción fue insuficiente, si el tiempo de intervención fue corto o si existieron factores organizacionales externos que limitaron el cambio.'))
$body.Add((Para '7. Indicadores de gestión de la propuesta' 'Heading2'))
$body.Add((Table @(
  @('Indicador', 'Fórmula o criterio', 'Finalidad'),
  @('Cobertura del pretest', 'Trabajadores que respondieron / población total x 100.', 'Medir participación inicial.'),
  @('Cobertura del postest', 'Trabajadores que respondieron postest / población total x 100.', 'Medir participación final.'),
  @('Cumplimiento de acciones', 'Acciones ejecutadas / acciones programadas x 100.', 'Evaluar ejecución de la intervención.'),
  @('Variación por dimensión', 'Puntaje postest - puntaje pretest.', 'Identificar cambios posteriores.'),
  @('Dimensiones priorizadas atendidas', 'Dimensiones con acción ejecutada / dimensiones priorizadas x 100.', 'Verificar cobertura preventiva.'),
  @('Participación en comunicaciones', 'Comunicaciones visualizadas o registradas / comunicaciones emitidas x 100.', 'Medir alcance informativo.')
)))
$body.Add((Para '8. Productos esperados de la propuesta' 'Heading2'))
$body.Add((Para 'Los productos esperados son: reporte de diagnóstico inicial, matriz de dimensiones priorizadas, plan digital de intervención, tablero de seguimiento, evidencias de ejecución, reporte comparativo pretest-postest y recomendaciones de mejora. Estos productos permitirán que la investigación tenga utilidad práctica para UNISPAN PERÚ S.A. y no se limite a una evaluación académica.'))
$body.Add((Para '9. Sostenibilidad de la propuesta' 'Heading2'))
$body.Add((Para 'La sostenibilidad dependerá de que el programa pueda integrarse al sistema de gestión de seguridad y salud en el trabajo. Para ello, se recomienda que las acciones digitales se vinculen con reuniones periódicas del comité o responsable de SST, registros de capacitación, inspecciones internas, comunicaciones preventivas y revisión por la dirección. De esta forma, la propuesta puede mantenerse después del periodo de tesis como una práctica de mejora continua.'))

$body.Add((Para 'V. RESULTADOS ESPERADOS Y DISCUSIÓN PROYECTADA' 'Heading1'))
$body.Add((Para '1. Resultados esperados' 'Heading2'))
$body.Add((Para 'Al tratarse de un proyecto que requiere levantamiento de información, los resultados estadísticos definitivos deberán elaborarse después de aplicar el pretest y el postest. Sin embargo, se espera obtener un perfil inicial de exposición psicosocial por dimensiones, identificar áreas críticas de intervención y verificar si las acciones digitales producen cambios favorables en la medición posterior.'))
$body.Add((Para 'Se espera que el diagnóstico inicial permita reconocer dimensiones prioritarias, tales como exigencias psicológicas, apoyo social, liderazgo, compensaciones, doble presencia o capital social, dependiendo de los resultados reales del grupo evaluado. La intervención digital deberá diseñarse únicamente después de conocer esas prioridades, evitando acciones genéricas que no respondan al diagnóstico.'))
$body.Add((Para '2. Discusión proyectada' 'Heading2'))
$body.Add((Para 'La discusión deberá contrastar los resultados obtenidos con los enfoques teóricos y antecedentes revisados. Si se observan mejoras entre el pretest y el postest, estas deberán analizarse considerando el alcance limitado del diseño preexperimental. Si no se observan cambios significativos, la discusión deberá revisar la duración de la intervención, el nivel de participación, la pertinencia de las acciones y las condiciones organizacionales que pudieron influir en los resultados.'))
$body.Add((Para 'La interpretación deberá mantener el enfoque preventivo y grupal del método. Por ello, los hallazgos no deberán traducirse en juicios individuales, sino en recomendaciones organizacionales relacionadas con carga de trabajo, comunicación, liderazgo, claridad de rol, reconocimiento, justicia, participación y seguimiento.'))
$body.Add((Para '3. Conclusiones preliminares esperadas' 'Heading2'))
$body.Add((Para 'Como conclusión preliminar, la investigación plantea que la evaluación psicosocial mediante CENSOPAS-COPSOQ puede integrarse con una intervención digital para fortalecer la gestión preventiva en UNISPAN PERÚ S.A. Esta conclusión deberá confirmarse o ajustarse con los resultados reales del pretest y postest.'))
$body.Add((Para 'También se espera concluir que la estrategia digital puede facilitar el seguimiento, la comunicación preventiva y la trazabilidad de acciones de mejora, siempre que se mantenga el enfoque grupal, anónimo y organizacional de la evaluación psicosocial.'))

$body.Add((Para 'VI. CRONOGRAMA Y PRESUPUESTO' 'Heading1'))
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

$body.Add((Para 'VII. MATRIZ DE CONSISTENCIA' 'Heading1'))
$body.Add((Table @(
  @('Título', 'Problema general', 'Objetivo general', 'Hipótesis general', 'Variables', 'Diseño'),
  @('Evaluación de riesgos psicosociales mediante el método CENSOPAS-COPSOQ y propuesta de intervención psicosocial digital en los trabajadores de UNISPAN PERÚ S.A., 2026', '¿De qué manera la implementación de un programa de intervención psicosocial digital contribuye a mejorar la exposición a factores de riesgo psicosocial?', 'Determinar de qué manera la implementación del programa contribuye a mejorar la exposición a factores de riesgo psicosocial.', 'La implementación del programa mejora significativamente la exposición a factores de riesgo psicosocial.', 'Independiente: programa de intervención psicosocial digital. Dependiente: exposición a factores de riesgo psicosocial.', 'Preexperimental de un solo grupo con pretest y postest.')
)))

$body.Add((Para 'REFERENCIAS' 'Heading1'))
$refs = @(
  'Burr, H., Berthelsen, H., Moncada, S., Nübling, M., Dupret, E., Demiral, Y., Oudyk, J., Kristensen, T. S., Llorens, C., Navarro, A., Lincke, H.-J., Bocéréan, C., Sahan, C., Smith, P., Pohrt, A., & the International COPSOQ Network. (2019). The third version of the Copenhagen Psychosocial Questionnaire. Safety and Health at Work, 10(4), 482-503. https://doi.org/10.1016/j.shaw.2019.10.002',
  'Congreso de la República del Perú. (2011). Ley N.° 29783, Ley de Seguridad y Salud en el Trabajo. Plataforma del Estado Peruano. https://www.gob.pe/institucion/congreso-de-la-republica/normas-legales/462576-29783',
  'International Organization for Standardization. (2021). ISO 45003:2021 Occupational health and safety management - Psychological health and safety at work - Guidelines for managing psychosocial risks. https://www.iso.org/standard/64283.html',
  'International Labour Organization. (2016). Workplace stress: A collective challenge. International Labour Office. https://www.ilo.org/publications/workplace-stress-collective-challenge',
  'Kristensen, T. S., Hannerz, H., Høgh, A., & Borg, V. (2005). The Copenhagen Psychosocial Questionnaire: A tool for the assessment and improvement of the psychosocial work environment. Scandinavian Journal of Work, Environment & Health, 31(6), 438-449. https://doi.org/10.5271/sjweh.948',
  'Ministerio de Trabajo y Promoción del Empleo. (2013). Resolución Ministerial N.° 050-2013-TR. Plataforma del Estado Peruano. https://www.gob.pe/institucion/mtpe/normas-legales/288031-050-2013-tr',
  'Presidencia del Consejo de Ministros. (2012). Decreto Supremo N.° 005-2012-TR, Reglamento de la Ley N.° 29783, Ley de Seguridad y Salud en el Trabajo.',
  'World Health Organization. (2022). WHO guidelines on mental health at work. https://www.who.int/publications/i/item/9789240053052'
)
foreach ($r in $refs) { $body.Add((Para $r 'Reference')) }

$body.Add((Para 'ANEXOS' 'Heading1'))
$body.Add((Para 'Anexo 1. Instrumento CENSOPAS-COPSOQ aplicable al centro laboral' 'Heading2'))
$body.Add((Para 'El instrumento oficial deberá incorporarse en la versión autorizada para el centro laboral. La aplicación se realizará de forma anónima y los resultados serán consolidados por dimensiones para preservar el enfoque preventivo y grupal.'))
$body.Add((Para 'Anexo 2. Ficha técnica del instrumento' 'Heading2'))
$body.Add((Table @(
  @('Elemento', 'Descripción'),
  @('Nombre del instrumento', 'CENSOPAS-COPSOQ, versión aplicable al centro laboral.'),
  @('Finalidad', 'Identificar y evaluar la exposición a factores de riesgo psicosocial laboral.'),
  @('Población objetivo', 'Trabajadores de UNISPAN PERÚ S.A.'),
  @('Forma de aplicación', 'Encuesta anónima individual con análisis grupal.'),
  @('Dimensiones', 'Exigencias psicológicas, doble presencia, control, apoyo social y liderazgo, compensaciones y capital social.'),
  @('Uso de resultados', 'Priorización preventiva, diseño de intervención digital y reevaluación posterior.')
)))
$body.Add((Para 'Anexo 3. Consentimiento informado y comunicación de confidencialidad' 'Heading2'))
$body.Add((Para 'Se informará a los trabajadores que la participación es voluntaria, que los datos se analizarán de manera agrupada y que no se reportarán respuestas individuales. La información será utilizada únicamente con fines académicos y preventivos.'))
$body.Add((Para 'Anexo 4. Ficha de intervención psicosocial digital' 'Heading2'))
$body.Add((Table @(
  @('Dimensión priorizada', 'Acción digital propuesta', 'Responsable', 'Frecuencia', 'Evidencia'),
  @('Exigencias psicológicas', 'Mensaje preventivo, recomendación de priorización de tareas y seguimiento de carga.', 'SST / Jefatura', 'Semanal', 'Registro de comunicación y acuerdos.'),
  @('Apoyo social y liderazgo', 'Microcapacitaciones de liderazgo preventivo y canal de consultas.', 'SST / RR. HH.', 'Quincenal', 'Lista de difusión y acta de seguimiento.'),
  @('Compensaciones', 'Reporte de reconocimiento y comunicación de criterios organizacionales.', 'RR. HH.', 'Mensual', 'Reporte consolidado.'),
  @('Capital social', 'Comunicación de compromisos y avance de mejoras.', 'Gerencia / SST', 'Mensual', 'Tablero de seguimiento.')
)))
$body.Add((Para 'Anexo 5. Estructura de base de datos anonimizada' 'Heading2'))
$body.Add((Table @(
  @('Campo', 'Descripción'),
  @('Código', 'Identificador anónimo del participante.'),
  @('Área', 'Área laboral agrupada, evitando identificación individual.'),
  @('Momento', 'Pretest o postest.'),
  @('Dimensión', 'Dimensión psicosocial evaluada.'),
  @('Puntaje', 'Resultado según criterios del instrumento.'),
  @('Nivel', 'Clasificación de exposición según baremo aplicable.')
)))
$body.Add((Para 'Anexo 6. Matriz de consistencia ampliada' 'Heading2'))
$body.Add((Para 'La matriz de consistencia deberá actualizarse con los resultados reales una vez aplicado el pretest y postest. En la fase de proyecto, la matriz vincula título, problema, objetivos, hipótesis, variables, dimensiones y diseño.'))
$body.Add((Para 'Anexo 7. Evidencia de autorización institucional' 'Heading2'))
$body.Add((Para 'Se incorporará la carta o constancia de autorización de UNISPAN PERÚ S.A. para la aplicación del instrumento y ejecución de la intervención digital.'))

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
