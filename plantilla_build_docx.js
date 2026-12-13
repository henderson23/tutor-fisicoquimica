const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
  BorderStyle, AlignmentType, HeadingLevel, LevelFormat, Header, Footer, PageNumber, VerticalAlign,
} = require("docx");

const W = 9072; // ancho útil A4 con márgenes de 2.5 cm
const NAVY = "1F3864", BLUE = "2E75B6";
const numConfigs = [];
let numCount = 0;

// ---------- utilidades ----------
function runs(t, base = {}) {
  const out = [];
  t.split(/(\*\*[^*]+\*\*)/).filter((x) => x !== "").forEach((seg) => {
    let bold = false;
    if (seg.startsWith("**") && seg.endsWith("**") && seg.length > 4) { bold = true; seg = seg.slice(2, -2); }
    seg.split(/(_\{[^}]+\}|\^\{[^}]+\})/).filter((x) => x !== "").forEach((x) => {
      const o = { ...base, ...(bold ? { bold: true } : {}) };
      if (x.startsWith("_{")) out.push(new TextRun({ ...o, text: x.slice(2, -1), subScript: true }));
      else if (x.startsWith("^{")) out.push(new TextRun({ ...o, text: x.slice(2, -1), superScript: true }));
      else out.push(new TextRun({ ...o, text: x }));
    });
  });
  return out;
}
const P = (t, o = {}) =>
  new Paragraph({
    children: runs(t, o.run || {}),
    spacing: { after: o.after ?? 120, line: 276 },
    alignment: o.align || AlignmentType.JUSTIFIED,
    keepNext: o.keepNext,
  });
const eq = (t) =>
  new Paragraph({
    children: runs(t, { font: "Cambria Math", italics: true }),
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 120 },
  });
const bul = (t) =>
  new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(t), spacing: { after: 60 }, alignment: AlignmentType.LEFT });
function numbered(list, start = 1) {
  const ref = "num" + ++numCount;
  numConfigs.push({
    reference: ref,
    levels: [{ level: 0, start, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720, hanging: 360 } } } }],
  });
  return list.map((t) =>
    new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 60 }, alignment: AlignmentType.LEFT }));
}
const ref = (t) => P(t, { run: { size: 19, italics: true, color: "595959" }, align: AlignmentType.LEFT, after: 100 });
const sp = () => new Paragraph({ spacing: { after: 120 }, children: [] });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: runs(t) });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(t), keepNext: true });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: runs(t), keepNext: true });

function box(title, lines, fill = "EAF1FB", color = BLUE) {
  const kids = [];
  if (title) kids.push(new Paragraph({ children: [new TextRun({ text: title, bold: true, color })], spacing: { after: 60 }, keepNext: true }));
  lines.forEach((l) => kids.push(new Paragraph({ children: runs(l), spacing: { after: 60 }, alignment: AlignmentType.LEFT })));
  const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      width: { size: W, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, fill, color: "auto" },
      margins: { top: 100, bottom: 100, left: 160, right: 160 },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color } },
      children: kids })] })],
  });
}
const idea = (t) => [box("Idea clave", [t]), sp()];
const err = (t) => [box("Error común", [t], "FDEFE6", "C55A11"), sp()];

function tbl(headers, rows, widths, centerFrom = 99) {
  const b = { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" };
  const borders = { top: b, bottom: b, left: b, right: b };
  const cell = (t, i, head) =>
    new TableCell({
      width: { size: widths[i], type: WidthType.DXA }, borders,
      shading: head ? { type: ShadingType.CLEAR, fill: NAVY, color: "auto" } : undefined,
      margins: { top: 60, bottom: 60, left: 100, right: 100 }, verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({
        alignment: head || i >= centerFrom ? AlignmentType.CENTER : AlignmentType.LEFT,
        children: runs(String(t), head ? { bold: true, color: "FFFFFF", size: 20 } : { size: 20 }) })],
    });
  return new Table({
    width: { size: widths.reduce((a, c) => a + c, 0), type: WidthType.DXA }, columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false)) })),
    ],
  });
}

function ex(n, title, o) {
  const out = [H3(`Ejemplo ${n}. ${title}`)];
  out.push(P("**1. Enunciado.** " + o.enun));
  out.push(P("**2. Sistema y supuestos.**", { after: 40, keepNext: true }));
  o.sup.forEach((s) => out.push(bul(s)));
  out.push(P("**3. Fundamento teórico.** " + o.fund, { after: 60 }));
  o.fundEq.forEach((e) => out.push(eq(e)));
  out.push(P("**4. Análisis dimensional.** " + o.dim));
  out.push(P("**5. Cálculo.**", { after: 40, keepNext: true }));
  o.calc.forEach((c) => out.push(c.startsWith("EQ:") ? eq(c.slice(3)) : P(c)));
  out.push(box("6. Resultado", [o.res], "E2F0D9", "548235"));
  out.push(sp());
  out.push(P("**7. Interpretación física.** " + o.interp));
  out.push(P("**8. Verificación.** " + o.ver));
  return out;
}

// ---------- portada ----------
const cp = (t, size, o = {}) =>
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: o.before || 0, after: o.after ?? 120 },
    children: [new TextRun({ text: t, size, bold: o.bold, color: o.color || NAVY, italics: o.italics })] });
const noB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noB, bottom: noB, left: noB, right: noB };
const cvRow = (a, b) =>
  new TableRow({ children: [
    new TableCell({ width: { size: 2600, type: WidthType.DXA }, borders: noBorders, margins: { top: 50, bottom: 50, left: 100, right: 100 },
      children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: a, bold: true, color: NAVY, size: 22 })] })] }),
    new TableCell({ width: { size: 4800, type: WidthType.DXA }, borders: noBorders, margins: { top: 50, bottom: 50, left: 100, right: 100 },
      children: [new Paragraph({ children: [new TextRun({ text: b, size: 22 })] })] }),
  ] });
const cover = [
  cp("UNIVERSIDAD TÉCNICA DE MACHALA", 36, { bold: true, before: 1200, after: 60 }),
  cp("Facultad de Ciencias Químicas y de la Salud", 26, { after: 40 }),
  cp("Carrera de Ingeniería Química", 26, { after: 1200 }),
  cp("GUÍA DIDÁCTICA DE ESTUDIO AUTÓNOMO", 30, { bold: true, color: BLUE, after: 200 }),
  cp("FÍSICO QUÍMICA", 44, { bold: true, after: 60 }),
  cp("Unidad I: Introducción a la Fisicoquímica", 32, { bold: true, color: BLUE, after: 80 }),
  cp("Energías de Gibbs y Helmholtz · Energía molar estándar de formación", 24, { italics: true, after: 900 }),
  new Table({ width: { size: 7400, type: WidthType.DXA }, columnWidths: [2600, 4800], alignment: AlignmentType.CENTER, rows: [
    cvRow("Código:", "IQ.04.04"), cvRow("Nivel / Paralelo:", "Cuarto · A (jornada matutina)"),
    cvRow("Periodo académico:", "2026-2"), cvRow("Semanas de la unidad:", "1 a 4 (07/09/2026 – 03/10/2026)"),
    cvRow("Docente:", "Ing. Quím. Gary Muñoz Bravo, Mgs."),
  ] }),
];

// ---------- cómo usar + mapa ----------
const intro = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun("Cómo usar esta guía")] }),
  P("Esta guía cubre la Unidad I del sílabo en cuatro semanas. Está pensada para que puedas estudiar sin ayuda: cada concepto se explica con su significado físico, los ejemplos muestran todos los pasos y al final puedes comprobar si lograste los resultados de aprendizaje."),
  P("**Texto de referencia.** La notación (Δ_{r}G°, Δ_{f}G°) y los datos termodinámicos siguen a Chang (2008), Fisicoquímica para las ciencias químicas y biológicas, 3.ª ed. En cada apartado del marco teórico se indica dónde profundizar."),
  P("**Ritmo sugerido por semana:** 3 h de clase, 2 h de práctica y 2 a 3 h de estudio autónomo (ver sílabo)."),
  ...numbered([
    "Lee el apartado del marco teórico de la semana **antes** de la clase y anota tus dudas.",
    "Cubre la solución de cada ejemplo resuelto e intenta resolverlo solo; luego compara paso a paso.",
    "Resuelve los ejercicios propuestos sin mirar las respuestas y compáralas al final.",
    "Contesta la autoevaluación y marca qué temas necesitas repasar.",
  ]),
  sp(),
  H2("Mapa de la guía"),
  tbl(["Sección", "Contenido", "Semana"], [
    ["1. Objetivos y resultados de aprendizaje", "Qué lograrás y conocimientos previos", "—"],
    ["2.1 Fisicoquímica, estados de la materia y propiedades", "Conceptos de partida", "1"],
    ["2.2 Espontaneidad y equilibrio", "Criterio de la segunda ley", "1"],
    ["2.3 Energía de Gibbs", "Definición, deducción, criterios, fórmulas", "2"],
    ["2.4 Energía de Helmholtz", "Definición, criterios, comparación con Gibbs", "3"],
    ["2.5 Energía molar estándar de formación", "Cálculo de Δ_{r}G° de reacción y datos", "4"],
    ["3. Ejemplos resueltos", "Cinco ejemplos paso a paso", "1 a 4"],
    ["4. Ejercicios y autoevaluación", "Ocho problemas, preguntas de repaso y respuestas", "1 a 4"],
    ["Cierre", "Errores comunes, glosario y bibliografía", "—"],
  ], [3700, 3972, 1400], 2),
];

// ---------- 1. objetivos ----------
const sec1 = [
  H1("1. Objetivos y resultados de aprendizaje"),
  H2("Objetivo de la unidad"),
  P("Explicar los fundamentos del comportamiento de las energías de Gibbs y Helmholtz y aplicarlos para decidir si un proceso físico o una reacción es espontánea, utilizando datos termodinámicos estándar de formación."),
  H2("Resultados de aprendizaje"),
  P("Al terminar la unidad podrás:", { after: 60 }),
  ...numbered([
    "**Identificar** los estados de la materia, las propiedades termodinámicas y los conceptos de espontaneidad y equilibrio en sistemas físicos.",
    "**Explicar** el significado y las condiciones de aplicación de las energías de Gibbs y de Helmholtz.",
    "**Calcular** ΔG y ΔA en procesos isotérmicos y en reacciones, a partir de ΔH, ΔS o de propiedades de gas ideal.",
    "**Resolver** problemas de cambios de energía en reacciones usando las energías molares estándar de formación, y determinar la temperatura a partir de la cual un proceso es espontáneo.",
  ]),
  H2("Conocimientos previos"),
  bul("Primera ley y entalpía (asignatura de Termodinámica): U, H, calor y trabajo."),
  bul("Ley del gas ideal y conversión de unidades de presión, volumen y temperatura."),
  bul("Estequiometría y balance de ecuaciones; logaritmos naturales."),
  sp(),
  H2("Distribución de la unidad"),
  tbl(["Sem.", "Fechas 2026", "Tema", "Docencia", "Práctico", "Autónomo"], [
    ["1", "07/09 – 12/09", "Introducción. Estados de la materia. Propiedades. Espontaneidad y equilibrio", "3 h", "2 h", "3 h"],
    ["2", "14/09 – 19/09", "Energía de Gibbs: definición, fórmulas, ejercicios", "3 h", "2 h", "2 h"],
    ["3", "21/09 – 26/09", "Energía de Helmholtz: definición, fórmulas, ejercicios", "3 h", "2 h", "3 h"],
    ["4", "28/09 – 03/10", "Energía molar estándar de formación: aplicaciones y ejercicios", "3 h", "2 h", "2 h"],
    ["", "", "**Total**", "**12 h**", "**8 h**", "**10 h**"],
  ], [750, 1500, 3622, 1000, 1000, 1200], 3),
];

// ---------- 2. marco teórico ----------
const sec2 = [
  H1("2. Marco teórico"),
  H2("2.1 Fisicoquímica, estados de la materia y propiedades (semana 1)"),
  ref("Para profundizar: Chang (2008), cap. 1 (secc. 1.1, p. 1) y cap. 2 (secc. 2.1, \"Algunas definiciones básicas\", p. 9)."),
  P("La fisicoquímica aplica los principios de la física y la termodinámica para explicar **por qué** ocurren las transformaciones de la materia y **hasta dónde** avanzan. En ingeniería química esto se traduce en decisiones de diseño: ¿a qué temperatura conviene operar un reactor?, ¿se evaporará este líquido a la presión de trabajo?, ¿qué porcentaje de reactivo podrá convertirse en producto?"),
  P("Para describir cualquier proceso necesitamos tres ideas básicas:", { after: 60 }),
  bul("**Sistema** es la porción de materia que estudiamos; **entorno** es todo lo demás. Un sistema puede ser abierto (intercambia materia y energía), cerrado (solo energía) o aislado (ninguno)."),
  bul("**Propiedades intensivas** no dependen de la cantidad de materia (T, P, densidad); **extensivas** sí dependen (V, n, U, H, S, G, A)."),
  bul("**Funciones de estado** son propiedades cuyo cambio depende solo del estado inicial y final, no del camino recorrido (U, H, S, G, A). Calor y trabajo **no** son funciones de estado."),
  sp(),
  tbl(["Estado", "Orden molecular", "Forma y volumen", "Compresibilidad"], [
    ["Sólido", "Ordenado, partículas en posiciones casi fijas", "Forma y volumen propios", "Muy baja"],
    ["Líquido", "Orden de corto alcance; las partículas se deslizan", "Volumen propio; toma la forma del recipiente", "Baja"],
    ["Gas", "Desordenado; grandes distancias entre partículas", "Ocupa todo el recipiente", "Alta"],
  ], [1300, 3000, 3000, 1772]),
  sp(),
  P("Una **fase** es una porción de materia físicamente homogénea y separada del resto por una frontera definida. Un sistema de agua líquida y hielo tiene dos fases pero una sola sustancia; esta diferencia será clave en la Unidad II (equilibrio de fases)."),
  ...err("Confundir *estado de la materia* con *estado termodinámico*. El primero describe cómo se agrupan las partículas (sólido, líquido, gas); el segundo es el conjunto de valores de T, P, V y n que definen al sistema en un instante.".replace(/\*/g, "")),

  H2("2.2 Espontaneidad y equilibrio (semana 1)"),
  ref("Para profundizar: Chang (2008), cap. 5, secc. 5.1 \"Procesos espontáneos\" (p. 125) y secc. 5.4 \"Segunda ley de la termodinámica\" (p. 138)."),
  P("Un proceso es **espontáneo** cuando ocurre por sí solo, sin que haya que suministrar trabajo externo de forma continua. El hielo se funde a 10 °C y el calor fluye de lo caliente a lo frío; los procesos inversos no ocurren por sí solos."),
  P("El criterio general lo da la segunda ley: la entropía del universo (sistema más entorno) nunca disminuye."),
  eq("ΔS_{univ} = ΔS_{sis} + ΔS_{ent} ≥ 0"),
  P("Si ΔS_{univ} > 0 el proceso es espontáneo; si ΔS_{univ} = 0 el sistema está en **equilibrio**; si ΔS_{univ} < 0 el proceso no ocurre en ese sentido (su inverso sí). El **equilibrio** es un estado en el que las propiedades macroscópicas no cambian con el tiempo y no hay flujo neto de materia ni de energía; a nivel molecular es dinámico, porque los procesos directo e inverso siguen ocurriendo con igual rapidez."),
  P("El inconveniente práctico es que calcular ΔS_{ent} exige conocer el entorno. Las energías de Gibbs y de Helmholtz resuelven esto: expresan el mismo criterio usando solo propiedades del **sistema**, bajo condiciones de operación concretas."),
  ...idea("Espontáneo no significa rápido. La termodinámica dice **si** un proceso puede ocurrir; la rapidez con que ocurre es tema de la cinética. Por ejemplo, el diamante tiende termodinámicamente a convertirse en grafito, pero a temperatura ambiente lo hace con una lentitud imperceptible."),

  H2("2.3 Energía de Gibbs (semana 2)"),
  ref("Para profundizar: Chang (2008), cap. 6, secc. 6.1 (p. 165), secc. 6.2 \"Energía de Gibbs\" (p. 169) y secc. 6.4 (p. 175). Sus ecuaciones 6.1 a 6.3, 6.10 y 6.17 son las que se usan aquí."),
  P("La energía de Gibbs se define con la entalpía y la entropía del sistema:"),
  eq("G = H − TS        con        H = U + PV"),
  P("Es una función de estado extensiva. Se mide en J o kJ (o kJ/mol en base molar). Su utilidad aparece cuando el proceso ocurre a **temperatura y presión constantes**, que es la situación de la mayoría de procesos de laboratorio y de planta abiertos a la atmósfera."),
  H3("Deducción del criterio de espontaneidad"),
  ...numbered([
    "A T y P constantes, el calor que gana el sistema es q = ΔH. El entorno pierde ese calor: q_{ent} = −ΔH.",
    "El entorno es tan grande que mantiene T constante, así que ΔS_{ent} = q_{ent}/T = −ΔH/T.",
    "Sustituimos en el criterio general: ΔS_{univ} = ΔS_{sis} − ΔH/T.",
    "Multiplicamos por −T: −T·ΔS_{univ} = ΔH − T·ΔS_{sis}. El miembro derecho es, por definición, ΔG.",
    "Como ΔS_{univ} ≥ 0, resulta ΔG ≤ 0 para un proceso espontáneo.",
  ]),
  eq("ΔG = ΔH − TΔS        (T y P constantes)"),
  tbl(["Signo de ΔG", "Interpretación"], [
    ["ΔG < 0", "Proceso espontáneo en el sentido escrito (exergónico)"],
    ["ΔG = 0", "Sistema en equilibrio"],
    ["ΔG > 0", "No espontáneo en el sentido escrito (endergónico); el proceso inverso sí lo es"],
  ], [2200, 6872]),
  sp(),
  P("Los signos de ΔH y ΔS determinan cómo influye la temperatura. La **temperatura de cruce** es T = ΔH/ΔS, donde ΔG = 0:"),
  tbl(["ΔH", "ΔS", "Comportamiento de ΔG = ΔH − TΔS"], [
    ["−", "+", "Siempre negativo: espontáneo a cualquier temperatura"],
    ["+", "−", "Siempre positivo: nunca espontáneo (sí lo es el proceso inverso)"],
    ["−", "−", "Espontáneo a temperaturas bajas (T < ΔH/ΔS)"],
    ["+", "+", "Espontáneo a temperaturas altas (T > ΔH/ΔS)"],
  ], [1300, 1300, 6472], 0),
  sp(),
  H3("Cambios de G con la temperatura y la presión"),
  P("Para un sistema cerrado que solo realiza trabajo de expansión, la forma diferencial es:"),
  eq("dG = V dP − S dT"),
  P("A temperatura constante dG = V dP. Para n moles de **gas ideal** (V = nRT/P) la integración entre P_{1} y P_{2} da:"),
  eq("ΔG = nRT ln(P_{2}/P_{1})        (isotérmico, gas ideal)"),
  P("A T y P constantes, **−ΔG** es el **trabajo útil máximo** (distinto del trabajo de expansión PV) que el sistema puede entregar; por eso G se llama a veces energía libre: es la parte de la energía aprovechable como trabajo."),
  ...err("Pensar que ΔG < 0 implica reacción rápida, o confundir Δ_{r}G° (condiciones estándar) con ΔG (condiciones reales de composición y presión). En esta unidad trabajamos con Δ_{r}G° y con procesos de un solo componente; el efecto de la composición se estudia en la Unidad IV."),

  H2("2.4 Energía de Helmholtz (semana 3)"),
  ref("Para profundizar: Chang (2008), cap. 6, secc. 6.1 (ecs. 6.4 a 6.6, p. 167) y secc. 6.2 \"Energía de Helmholtz\" (p. 168)."),
  P("Cuando el proceso ocurre en un recipiente rígido (volumen constante) en lugar de a presión constante, la función adecuada es la energía de Helmholtz, A:"),
  eq("A = U − TS        ΔA = ΔU − TΔS        (T y V constantes)"),
  P("La deducción es análoga a la de Gibbs: a V constante el calor intercambiado es q = ΔU, luego ΔS_{ent} = −ΔU/T y −T·ΔS_{univ} = ΔU − TΔS = ΔA. De nuevo, la espontaneidad exige ΔA ≤ 0. Su diferencial es:"),
  eq("dA = −S dT − P dV"),
  P("A temperatura constante, −ΔA es el **trabajo máximo total** (incluido el de expansión) que el sistema puede entregar. Para un gas ideal en un proceso isotérmico:"),
  eq("ΔA = −nRT ln(V_{2}/V_{1}) = nRT ln(P_{2}/P_{1})"),
  P("Observa que, para un gas ideal en un proceso isotérmico, ΔA = ΔG, porque Δ(PV) = Δ(nRT) = 0. En general G = A + PV, y para reacciones con gases ideales a temperatura constante:"),
  eq("ΔG − ΔA = Δn_{gas}·RT"),
  tbl(["", "Energía de Gibbs, G", "Energía de Helmholtz, A"], [
    ["Definición", "H − TS", "U − TS"],
    ["Condiciones constantes", "T y P", "T y V"],
    ["Criterio de espontaneidad", "ΔG ≤ 0", "ΔA ≤ 0"],
    ["Trabajo máximo (a T cte.)", "−ΔG: trabajo útil, sin PV", "−ΔA: trabajo total"],
    ["Uso típico", "Reacciones y cambios de fase a presión constante", "Procesos en recipientes rígidos, autoclaves, cálculo de trabajo máximo"],
  ], [2400, 3336, 3336]),
  sp(),
  ...idea("Elige la función según lo que se mantiene constante: **P constante → Gibbs**, **V constante → Helmholtz**. Para líquidos y sólidos la diferencia entre ΔG y ΔA es pequeña porque Δ(PV) es despreciable."),

  H2("2.5 Energía molar estándar de formación (semana 4)"),
  ref("Para profundizar: Chang (2008), cap. 6, secc. 6.3 (p. 172), tabla 6.2 (p. 174) y apéndice B (pp. 986-990)."),
  P("Medir ΔG de cada reacción sería imposible, así que se tabulan valores de referencia. La **energía molar estándar de Gibbs de formación**, Δ_{f}G°, es el cambio de energía de Gibbs cuando se forma **1 mol** de un compuesto a partir de sus **elementos en su forma más estable**, estando todas las sustancias en estado estándar (presión de 1 bar y, por convención de las tablas, temperatura de 298 K)."),
  bul("Para un elemento en su forma estable (O_{2}(g), H_{2}(g), N_{2}(g), C grafito, etc.) se define Δ_{f}G° = 0 y Δ_{f}H° = 0."),
  bul("La entropía molar estándar S° **no** es cero para los elementos: se mide respecto del cero absoluto."),
  bul("El estado físico importa: Δ_{f}G°[H_{2}O(l)] ≠ Δ_{f}G°[H_{2}O(g)]."),
  P("Con estos datos, el cambio estándar de cualquier reacción es la diferencia entre productos y reactivos, ponderada por los coeficientes estequiométricos ν:", { after: 60 }),
  eq("Δ_{r}G° = Σ ν_{p}·Δ_{f}G°(productos) − Σ ν_{r}·Δ_{f}G°(reactivos)"),
  eq("Δ_{r}H° = Σ ν Δ_{f}H°(prod.) − Σ ν Δ_{f}H°(react.)        Δ_{r}S° = Σ ν S°(prod.) − Σ ν S°(react.)"),
  eq("Δ_{r}G° = Δ_{r}H° − T·Δ_{r}S°"),
  P("Las dos rutas (con Δ_{f}G° directamente, o con Δ_{r}H° y Δ_{r}S°) deben dar el mismo resultado a 298 K, y esa coincidencia sirve como verificación. La segunda ruta además permite estimar Δ_{r}G° a otra temperatura **suponiendo que Δ_{r}H° y Δ_{r}S° no cambian con T**; es una buena aproximación en rangos moderados y pierde precisión lejos de 298 K."),
  P("**Datos termodinámicos a 298 K usados en esta guía**", { after: 60, keepNext: true }),
  tbl(["Sustancia", "Δ_{f}H° (kJ/mol)", "Δ_{f}G° (kJ/mol)", "S° (J/mol·K)"], [
    ["N_{2}(g)", "0", "0", "191.6"],
    ["H_{2}(g)", "0", "0", "130.6"],
    ["O_{2}(g)", "0", "0", "205.0"],
    ["Cl_{2}(g)", "0", "0", "223.0"],
    ["NH_{3}(g)", "−46.3", "−16.6", "192.5"],
    ["NO(g)", "90.4", "86.7", "210.6"],
    ["NO_{2}(g)", "33.9", "51.84", "240.5"],
    ["N_{2}O_{4}(g)", "9.7", "98.29", "304.3"],
    ["HCl(g)", "−92.3", "−95.3", "186.5"],
    ["CO(g)", "−110.5", "−137.3", "197.9"],
    ["CO_{2}(g)", "−393.5", "−394.4", "213.6"],
    ["H_{2}O(l)", "−285.8", "−237.2", "69.9"],
    ["CaO(s)", "−635.6", "−604.2", "39.8"],
    ["CaCO_{3}(s)", "−1206.9", "−1128.8", "92.9"],
    ["C_{2}H_{5}OH(l)", "−277.0", "−174.2", "161.0"],
    ["CH_{3}OH(l)", "−238.7", "−166.3", "126.8"],
  ], [2772, 2100, 2100, 2100], 1),
  P("Datos de Chang (2008), apéndice B (pp. 986-990), a 1 bar y 298 K; provienen de las tablas del NBS (1982).", { run: { size: 18, italics: true }, after: 120 }),
  ...err("(1) Olvidar multiplicar Δ_{f}G° por el coeficiente estequiométrico. (2) Restar al revés: siempre **productos − reactivos**. (3) Mezclar unidades: Δ_{r}H° y Δ_{r}G° vienen en kJ/mol, pero S° en J/(mol·K); convierte antes de calcular TΔS."),
];

// ---------- 3. ejemplos ----------
const sec3 = [
  H1("3. Ejemplos resueltos"),
  P("Los cinco ejemplos siguen siempre la misma secuencia de ocho pasos. Adopta ese orden en tus propias soluciones: es la forma de no olvidar los supuestos, las unidades ni la verificación final."),

  ...ex(1, "Síntesis de amoníaco: Δ_{r}G° a partir de Δ_{r}H° y Δ_{r}S°", {
    enun: "Para la reacción N_{2}(g) + 3 H_{2}(g) → 2 NH_{3}(g) calcule Δ_{r}H°, Δ_{r}S° y Δ_{r}G° a 298 K, e indique a qué temperaturas es espontánea.",
    sup: ["Sistema: mezcla reaccionante a P constante de 1 bar; todas las especies en estado estándar.", "Δ_{r}H° y Δ_{r}S° se consideran independientes de la temperatura.", "Los datos son los de la tabla de la sección 2.5."],
    fund: "A T y P constantes la espontaneidad la decide ΔG = ΔH − TΔS, con Δ_{r}H° y Δ_{r}S° obtenidos de las propiedades de formación y absolutas.",
    fundEq: ["Δ_{r}H° = Σ ν Δ_{f}H°(prod.) − Σ ν Δ_{f}H°(react.)", "Δ_{r}S° = Σ ν S°(prod.) − Σ ν S°(react.)"],
    dim: "Δ_{r}H° en kJ; S° en J/(mol·K), así que Δ_{r}S° sale en J/K y se divide entre 1000 para trabajar en kJ/K. En TΔS: K × kJ/K = kJ, consistente con ΔH.",
    calc: [
      "EQ:Δ_{r}H° = 2(−46.3) − [0 + 3(0)] = −92.6 kJ",
      "EQ:Δ_{r}S° = 2(192.5) − [191.6 + 3(130.6)] = 385.0 − 583.4 = −198.4 J/K",
      "EQ:Δ_{r}G° = Δ_{r}H° − TΔ_{r}S° = −92.6 kJ − (298 K)(−0.1984 kJ/K) = −92.6 + 59.1 = −33.5 kJ",
      "Temperatura de cruce: T = Δ_{r}H°/Δ_{r}S° = (−92.6 kJ)/(−0.1984 kJ/K) = 467 K (≈ 194 °C).",
    ],
    res: "**Δ_{r}H° = −92.6 kJ; Δ_{r}S° = −198.4 J/K; Δ_{r}G°(298 K) = −33.5 kJ.** Espontánea para T < 467 K.",
    interp: "La reacción libera calor (ΔH < 0) y a la vez ordena el sistema: cuatro moles de gas se convierten en dos (ΔS < 0). Es el caso ΔH < 0, ΔS < 0: la energía favorece la reacción y el orden la frena, y gana la energía solo a temperaturas bajas. Por eso el amoníaco se favorece termodinámicamente en frío, aunque las velocidades a baja temperatura son demasiado lentas; ese compromiso es el que se resuelve en la industria con catalizador (tema de la Unidad IV).",
    ver: "Por la otra ruta, Δ_{r}G° = 2(−16.6) − 0 = −33.2 kJ, que coincide con el resultado dentro del redondeo de las tablas (diferencia de 0.3 kJ, menos del 1 %). El signo es coherente con la tabla de signos de la sección 2.3 para ΔH < 0 y ΔS < 0.",
  }),

  ...ex(2, "Expansión isotérmica de un gas ideal: ΔG", {
    enun: "Dos moles de un gas ideal a 300 K se expanden isotérmicamente desde 10 bar hasta 1 bar. Calcule ΔG.",
    sup: ["Sistema: 2 mol de gas ideal en cilindro con pistón; proceso isotérmico.", "El gas obedece PV = nRT; R = 8.314 J/(mol·K)."],
    fund: "Para un gas ideal a temperatura constante, dG = V dP con V = nRT/P. Al integrar entre los dos estados:",
    fundEq: ["ΔG = nRT ln(P_{2}/P_{1})"],
    dim: "mol × J/(mol·K) × K = J. La razón P_{2}/P_{1} es adimensional, así que no importa la unidad de presión (bar) mientras sea la misma en ambos estados.",
    calc: ["EQ:ΔG = (2 mol)(8.314 J/mol·K)(300 K) ln(1/10)", "EQ:ΔG = 4988.4 J × (−2.3026) = −11 486 J ≈ −11.49 kJ"],
    res: "**ΔG = −11.49 kJ.**",
    interp: "Al expandirse, el gas pasa a una presión menor y su energía de Gibbs disminuye: el gas \"quiere\" ocupar más volumen, igual que un neumático tiende a vaciarse hacia la atmósfera. El valor negativo indica que la expansión es espontánea.",
    ver: "Como ΔH = 0 para un gas ideal isotérmico, ΔG = −TΔS. El cambio de entropía es ΔS = nR ln(P_{1}/P_{2}) = 2(8.314)ln 10 = 38.29 J/K, y −TΔS = −(300)(38.29) ≈ −11.49 kJ, igual al resultado. El signo es el esperado: expansión → ΔS > 0 → ΔG < 0.",
  }),

  ...ex(3, "Expansión reversible de un gas y trabajo máximo: ΔA", {
    enun: "Un mol de gas ideal a 298 K se expande de forma reversible e isotérmica desde 5 L hasta 25 L. Calcule ΔA y el trabajo máximo que puede entregar el gas.",
    sup: ["Sistema: 1 mol de gas ideal; proceso isotérmico y reversible (trabajo máximo).", "Ambos estados se describen con V, por lo que Helmholtz es la función natural."],
    fund: "A T constante, el trabajo reversible total del sistema es −ΔA. Para un gas ideal:",
    fundEq: ["ΔA = −nRT ln(V_{2}/V_{1})"],
    dim: "mol × J/(mol·K) × K = J; V_{2}/V_{1} es adimensional (L/L).",
    calc: ["EQ:ΔA = −(1 mol)(8.314 J/mol·K)(298 K) ln(25/5)", "EQ:ΔA = −2477.6 J × 1.6094 = −3987 J ≈ −3.99 kJ", "El trabajo máximo entregado es w_{max} = −ΔA = 3.99 kJ."],
    res: "**ΔA = −3.99 kJ; el gas puede entregar como máximo 3.99 kJ de trabajo.**",
    interp: "Es como un gas comprimido en un cilindro que empuja un pistón: cuanto más lentamente (reversiblemente) se deja expandir, más trabajo útil se obtiene. Cualquier expansión real, más rápida, entregaría menos de 3.99 kJ.",
    ver: "En un gas ideal isotérmico ΔU = 0, así que ΔA = −TΔS. Con ΔS = R ln(V_{2}/V_{1}) = 8.314 ln 5 = 13.38 J/K, −TΔS = −(298)(13.38) = −3987 J. Coincide con el cálculo directo.",
  }),

  ...ex(4, "Combustión del etanol con energías de formación", {
    enun: "Calcule Δ_{r}G° a 298 K para la combustión del etanol líquido, C_{2}H_{5}OH(l) + 3 O_{2}(g) → 2 CO_{2}(g) + 3 H_{2}O(l), y establezca si la reacción es espontánea.",
    sup: ["Sistema: reacción en condiciones estándar (1 bar, 298 K).", "El agua se produce como líquido; el O_{2} es un elemento en su forma estable."],
    fund: "Δ_{r}G° de reacción es la suma de las energías de formación de productos menos la de reactivos, cada una por su coeficiente estequiométrico.",
    fundEq: ["Δ_{r}G° = Σ ν Δ_{f}G°(prod.) − Σ ν Δ_{f}G°(react.)"],
    dim: "Todas las Δ_{f}G° están en kJ/mol y los coeficientes ν son adimensionales (mol de la ecuación balanceada por mol de reacción), así que el resultado queda en kJ por mol de reacción.",
    calc: ["EQ:Δ_{r}G° = [2(−394.4) + 3(−237.2)] − [(−174.2) + 3(0)]", "EQ:Δ_{r}G° = −1500.4 + 174.2 = −1326.2 kJ"],
    res: "**Δ_{r}G° = −1326.2 kJ** por mol de etanol. Reacción fuertemente espontánea.",
    interp: "La combustión libera una enorme cantidad de energía aprovechable, por eso el etanol sirve como combustible. Recuerda que \"espontánea\" no dice nada de la rapidez: el etanol y el oxígeno del aire conviven sin reaccionar hasta que una chispa inicia el proceso (Chang, secc. 6.3, hace la misma advertencia con la glucosa y el metano).",
    ver: "Segunda ruta: Δ_{r}H° = 2(−393.5) + 3(−285.8) − (−277.0) = −1367.4 kJ y Δ_{r}S° = 2(213.6) + 3(69.9) − 161.0 − 3(205.0) = −139.1 J/K. Entonces Δ_{r}G° = −1367.4 − (298)(−0.1391) = −1325.9 kJ, que coincide con −1326.2 kJ dentro del redondeo de las tablas (0.3 kJ). El orden de magnitud (más de un millar de kJ) es el esperable para la combustión de un compuesto de dos carbonos.",
  }),

  ...ex(5, "Fusión del hielo: ¿a qué temperatura es espontánea?", {
    enun: "Para la fusión del hielo, H_{2}O(s) → H_{2}O(l), ΔH_{fus} = 6010 J/mol a 273.15 K y 1 atm. Calcule ΔG por mol a 263.15 K (−10 °C) y a 283.15 K (+10 °C), y determine a qué temperatura el sistema está en equilibrio.",
    sup: ["Presión constante de 1 atm.", "ΔH y ΔS de fusión se suponen constantes en el intervalo de 20 K considerado."],
    fund: "A la temperatura de fusión las dos fases coexisten en equilibrio y ΔG = 0, de modo que ΔS_{fus} = ΔH_{fus}/T_{f}. A otra temperatura se aplica ΔG = ΔH − TΔS.",
    fundEq: ["ΔS_{fus} = ΔH_{fus}/T_{f}        ΔG = ΔH_{fus} − T·ΔS_{fus}"],
    dim: "J/mol dividido entre K da J/(mol·K); al multiplicar por T en K se recupera J/mol, igual que ΔH.",
    calc: [
      "EQ:ΔS_{fus} = 6010/273.15 = 22.00 J/(mol·K)",
      "EQ:a 263.15 K: ΔG = 6010 − (263.15)(22.00) = +220 J/mol",
      "EQ:a 283.15 K: ΔG = 6010 − (283.15)(22.00) = −220 J/mol",
    ],
    res: "**ΔG(−10 °C) = +220 J/mol (no espontánea); ΔG(+10 °C) = −220 J/mol (espontánea); equilibrio a 273.15 K (0 °C).**",
    interp: "Es el caso ΔH > 0, ΔS > 0: fundir cuesta energía pero aumenta el desorden, y solo por encima de 0 °C gana el término entrópico. Por eso un cubo de hielo se derrite en un día cálido y el agua se congela en uno frío.",
    ver: "La simetría de los resultados (±220 J/mol) es esperable: ΔG varía linealmente con T y vale cero en 273.15 K, con 10 K a cada lado. Comprobación: ΔG = ΔH(1 − T/T_{f}) = 6010(10/273.15) = 220 J/mol. Las magnitudes son pequeñas (≈ 4 % de ΔH) porque estamos cerca del equilibrio.",
  }),
];

// ---------- 4. ejercicios ----------
const sec4 = [
  H1("4. Ejercicios y autoevaluación"),
  H2("4.1 Ejercicios propuestos"),
  P("Resuélvelos con el formato de los ejemplos (supuestos, análisis dimensional, resultado, verificación). Las respuestas están en la sección 4.3. Usa los datos de la tabla de la sección 2.5 cuando lo necesites."),
  H3("Nivel básico"),
  ...numbered([
    "Para H_{2}(g) + Cl_{2}(g) → 2 HCl(g) se tiene Δ_{r}H° = −184.6 kJ y Δ_{r}S° = +19.4 J/K. Calcule Δ_{r}G° a 298 K e indique si la reacción es espontánea a cualquier temperatura.",
    "Para N_{2}O_{4}(g) → 2 NO_{2}(g): Δ_{r}H° = +58.1 kJ y Δ_{r}S° = +176.7 J/K. (a) Calcule Δ_{r}G° a 298 K. (b) Determine la temperatura a partir de la cual la descomposición es espontánea.",
    "Calcule Δ_{r}G° a 298 K para la oxidación del óxido nítrico en el aire, 2 NO(g) + O_{2}(g) → 2 NO_{2}(g), e indique si es espontánea.",
  ]),
  H3("Nivel intermedio"),
  ...numbered(["Tres moles de gas ideal a 350 K se comprimen isotérmicamente desde 1 bar hasta 20 bar. Calcule ΔG e interprete el signo.",
    "Medio mol de gas ideal a 320 K se comprime de forma reversible e isotérmica desde 40 L hasta 8 L. Calcule ΔA y el trabajo mínimo que hay que suministrar.",
    "Para la vaporización del agua, ΔH_{vap} = 40.79 kJ/mol a 373.15 K y 1 atm. Suponiendo ΔH y ΔS constantes, calcule ΔG por mol a 363.15 K (90 °C) e indique si el agua hierve a esa temperatura y presión."], 4),
  H3("Nivel de aplicación industrial"),
  ...numbered([
    "En la fabricación de cemento, la calcinación CaCO_{3}(s) → CaO(s) + CO_{2}(g) ocurre en el horno. Calcule Δ_{r}H°, Δ_{r}S° y Δ_{r}G° a 298 K; la temperatura mínima para que sea espontánea (en K y °C); y ΔG a 1200 K.",
    "En la síntesis de metanol, CO(g) + 2 H_{2}(g) → CH_{3}OH(l), calcule Δ_{r}G° a 298 K con los datos de la sección 2.5 y comente por qué la planta usa un catalizador aunque la reacción ya sea favorable.",
  ], 7),
  H2("4.2 Preguntas de repaso"),
  ...numbered([
    "**Verdadero o falso (justifique):** una reacción con ΔG < 0 ocurre siempre con rapidez.",
    "**Verdadero o falso (justifique):** la energía de formación de un elemento en su forma estable es cero, y su entropía molar estándar también.",
    "¿Por qué en el laboratorio se usa ΔG y no ΔS_{univ} como criterio de espontaneidad?",
    "Una reacción se lleva a cabo en un autoclave sellado, a volumen y temperatura constantes. ¿Qué función (G o A) corresponde usar? Justifique.",
    "Una reacción tiene ΔH > 0 y ΔS > 0. ¿Cómo cambia su espontaneidad al aumentar la temperatura?",
    "¿Por qué para un gas ideal en un proceso isotérmico ΔG = ΔA?",
  ]),
  H2("4.3 Respuestas"),
  tbl(["N.º", "Respuesta"], [
    ["1", "Δ_{r}G° = −190.4 kJ (con Δ_{f}G°: −190.6 kJ); espontánea a cualquier temperatura (ΔH < 0 y ΔS > 0)."],
    ["2", "(a) Δ_{r}G° = +5.4 kJ (no espontánea a 298 K). (b) T = ΔH/ΔS = 329 K (≈ 56 °C); espontánea para T > 329 K."],
    ["3", "Δ_{r}G° = −69.7 kJ: espontánea."],
    ["4", "ΔG = +26.2 kJ. Positivo: la compresión no es espontánea; hay que suministrar trabajo."],
    ["5", "ΔA = +2.14 kJ; hay que suministrar como mínimo 2.14 kJ de trabajo."],
    ["6", "ΔS_{vap} = 109.3 J/(mol·K); ΔG = +1.09 kJ/mol > 0: a 90 °C y 1 atm el agua no hierve (el líquido es estable)."],
    ["7", "Δ_{r}H° = +177.8 kJ; Δ_{r}S° = +160.5 J/K; Δ_{r}G°(298 K) = +130.0 kJ; T mín. ≈ 1108 K (835 °C); ΔG(1200 K) = −14.8 kJ."],
    ["8", "Δ_{r}G° = −29.0 kJ: favorable. El catalizador acelera la reacción, pero no cambia Δ_{r}G° (la influencia de la presión se verá en la Unidad IV)."],
  ], [900, 8172]),
  sp(),
  P("**Preguntas de repaso:** (1) Falso: ΔG indica si es posible, no la velocidad. (2) Verdadero para Δ_{f}G°; falso para S°, que no es cero. (3) Porque ΔG se calcula solo con propiedades del sistema, mientras ΔS_{univ} exige conocer el entorno. (4) Helmholtz (A), porque V y T son constantes. (5) Se vuelve más espontánea al subir T: ΔG = ΔH − TΔS disminuye y cambia de signo en T = ΔH/ΔS. (6) Porque Δ(PV) = Δ(nRT) = 0 a T constante, y ΔG = ΔA + Δ(PV).", { align: AlignmentType.LEFT }),
  H2("4.4 Lista de autoevaluación"),
  tbl(["Puedo…", "Sí", "Repasar"], [
    ["Distinguir sistema, entorno, propiedades intensivas/extensivas y funciones de estado", "☐", "☐"],
    ["Explicar por qué espontáneo no significa rápido", "☐", "☐"],
    ["Deducir ΔG = ΔH − TΔS a partir de la segunda ley", "☐", "☐"],
    ["Decidir cuándo usar Gibbs y cuándo Helmholtz", "☐", "☐"],
    ["Calcular ΔG y ΔA isotérmicos de un gas ideal", "☐", "☐"],
    ["Calcular Δ_{r}G° de una reacción con energías de formación", "☐", "☐"],
    ["Encontrar la temperatura de cruce T = ΔH/ΔS e interpretarla", "☐", "☐"],
  ], [6672, 1000, 1400], 1),
];

// ---------- cierre ----------
const sec5 = [
  H1("Cierre"),
  H2("Errores comunes de la unidad"),
  bul("Usar °C en lugar de K en las fórmulas con T."),
  bul("Mezclar kJ con J (por ejemplo, restar ΔH en kJ con TΔS en J)."),
  bul("Restar reactivos menos productos en lugar de productos menos reactivos."),
  bul("Olvidar los coeficientes estequiométricos al sumar energías de formación."),
  bul("Tomar S° de un elemento como cero."),
  bul("Aplicar ΔG = ΔH − TΔS fuera de T y P constantes, o usar Gibbs cuando el proceso es a volumen constante."),
  sp(),
  H2("Glosario breve"),
  tbl(["Término", "Significado"], [
    ["Espontáneo", "Proceso que ocurre sin suministro continuo de trabajo externo; no implica rapidez."],
    ["Función de estado", "Propiedad cuyo cambio depende solo de los estados inicial y final."],
    ["Estado estándar", "Sustancia pura a 1 bar (y la temperatura indicada en las tablas, 298 K)."],
    ["Temperatura de cruce", "Temperatura a la que ΔG = 0 por competencia entre ΔH y TΔS: T = ΔH/ΔS."],
    ["Trabajo útil máximo", "Trabajo aprovechable, distinto del de expansión; es −ΔG a T y P constantes."],
  ], [2400, 6672]),
  sp(),
  H2("Bibliografía"),
  P("**Básica**", { after: 40 }),
  bul("Palacios, A., Ríos, K., Paredes, A. (2024). *Introducción a la termodinámica de equilibrio de fases: ejercicios y soluciones.* Editorial UDLAP.".replace(/\*/g, "")),
  bul("Picos, L., Cuador, J., Martínez, C. (2022). Problemas de Física, Mecánica Molecular y Termodinámica para Carreras de Ingeniería. Editorial Ciudad Educativa."),
  bul("Moreno, C., Elías, F., Quintana, B. (2021). Estrategia de enseñanza-aprendizaje sustentada en un modelo académico integral para la resolución de problemas contextualizados de la termodinámica. Universidad Señor de Sipán."),
  P("**Complementaria**", { after: 40 }),
  bul("Chang, R. (2008). Fisicoquímica para las ciencias químicas y biológicas (3.ª ed.). McGraw-Hill Interamericana. Texto de referencia de esta guía para la notación y los datos termodinámicos."),
  bul("Ruiz Rosales, S. (2020). Cuestiones y problemas resueltos de termodinámica técnica. Universidad Politécnica de Valencia."),
];

// ---------- documento ----------
const doc = new Document({
  creator: "Gary Muñoz Bravo",
  title: "Guía didáctica Fisicoquímica - Unidad I",
  styles: {
    default: { document: { run: { font: "Calibri", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 34, bold: true, color: NAVY, font: "Calibri" },
        paragraph: { spacing: { before: 120, after: 200 }, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: BLUE, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 27, bold: true, color: BLUE, font: "Calibri" },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, color: NAVY, font: "Calibri" },
        paragraph: { spacing: { before: 280, after: 100 }, outlineLevel: 2 } },
    ],
  },
  numbering: {
    config: [
      { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      ...numConfigs,
    ],
  },
  sections: [{
    properties: {
      titlePage: true,
      page: { size: { width: 11906, height: 16838 }, margin: { top: 1417, right: 1417, bottom: 1417, left: 1417 } },
    },
    headers: {
      default: new Header({ children: [new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 2 } },
        children: [new TextRun({ text: "UTMACH · Ingeniería Química · Físico Química (IQ.04.04) · Guía didáctica, Unidad I", size: 18, color: "7F7F7F" })] })] }),
      first: new Header({ children: [new Paragraph({ children: [] })] }),
    },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Página ", size: 18, color: "7F7F7F" }),
          new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "7F7F7F" }),
          new TextRun({ text: " de ", size: 18, color: "7F7F7F" }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18, color: "7F7F7F" })] })] }),
      first: new Footer({ children: [new Paragraph({ children: [] })] }),
    },
    children: [...cover, ...intro, ...sec1, ...sec2, ...sec3, ...sec4, ...sec5],
  }],
});

// ---------- servidor web: entrega la guía como archivo Word ----------
const express = require("express");
const cors = require("cors");
const { GoogleGenAI } = 
require("@google/genai");
const app = express();
app.use(cors());
app.use(express.json({ limit: "2mb" }));
const PORT = process.env.PORT || 3000;
const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY
});
app.get("/", (_req, res) => {
  res.json({
    estado: "activo",
    proyecto: "Tutor Inteligente de Fisicoquímica",
    instrucciones: "Visita /generar-guia para descargar la guía Word de ejemplo."
  });
});

app.get("/generar-guia", async (_req, res) => {
  try {
    const buf = await Packer.toBuffer(doc);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", 'attachment; filename="Guia_Didactica_Fisicoquimica_Unidad_I.docx"');
    res.send(buf);
  } catch (error) {
    console.error("Error al generar el documento:", error);
    res.status(500).json({ error: "No se pudo generar el documento Word." });
  }
});

// Recibe contenido escrito por ChatGPT/Gemini y crea un Word personalizado.
app.post("/generar-documento", async (req, res) => {
  try {
    const titulo = String(req.body?.titulo || "Material de Fisicoquímica").slice(0, 180);
    const contenido = req.body?.contenido;
    if (typeof contenido !== "string" || !contenido.trim()) {
      return res.status(400).json({ error: "Envía un campo 'contenido' con el texto que deseas convertir a Word." });
    }
    if (contenido.length > 150000) {
      return res.status(413).json({ error: "El contenido supera el límite de 150000 caracteres." });
    }
    const lineas = contenido.replace(/\r\n/g, "\n").split("\n");
    const children = [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
        children: [new TextRun({ text: titulo, bold: true, size: 32, color: NAVY })] }),
    ];
    for (const lineaOriginal of lineas) {
      const linea = lineaOriginal.trim();
      if (!linea) { children.push(new Paragraph({ text: "", spacing: { after: 100 } })); continue; }
      if (linea.startsWith("### ")) children.push(new Paragraph({ heading: HeadingLevel.HEADING_3, children: runs(linea.slice(4)) }));
      else if (linea.startsWith("## ")) children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(linea.slice(3)) }));
      else if (linea.startsWith("# ")) children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: runs(linea.slice(2)) }));
      else if (/^[-•]\s+/.test(linea)) children.push(new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(linea.replace(/^[-•]\s+/, "")), spacing: { after: 80 } }));
      else children.push(new Paragraph({ children: runs(linea), spacing: { after: 120, line: 276 }, alignment: AlignmentType.JUSTIFIED }));
    }
    const documento = new Document({
      creator: "Tutor Inteligente de Fisicoquímica",
      title: titulo,
      styles: { default: { document: { run: { font: "Calibri", size: 22 } } } },
      numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1417, right: 1417, bottom: 1417, left: 1417 } } }, children }],
    });
    const buffer = await Packer.toBuffer(documento);
    const nombre = titulo.normalize("NFKD").replace(/[^a-zA-Z0-9_-]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 60) || "material_fisicoquimica";
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", `attachment; filename="${nombre}.docx"`);
    res.send(buffer);
  } catch (error) {
    console.error("Error al generar documento personalizado:", error);
    res.status(500).json({ error: "No se pudo generar el documento personalizado." });
  }
});

app.post("/generar-con-gemini", async (req, res) => {
  try {
    const token = req.headers.authorization;

    if (
      !process.env.TUTOR_ACCESS_TOKEN ||
      token !== `Bearer ${process.env.TUTOR_ACCESS_TOKEN}`
    ) {
      return res.status(401).json({
        error: "Acceso no autorizado."
      });
    }

    const titulo = String(
      req.body?.titulo || "Material de Fisicoquímica"
    ).slice(0, 180);

    const solicitud = req.body?.solicitud;

    if (
      typeof solicitud !== "string" ||
      !solicitud.trim()
    ) {
      return res.status(400).json({
        error: "Debes indicar qué documento deseas generar."
      });
    }

    if (solicitud.length > 12000) {
      return res.status(413).json({
        error: "La solicitud supera el límite permitido."
      });
    }

    const respuesta = await ai.models.generateContent({
      model: "gemini-3.8-flash",
      contents: solicitud,
      config: {
        systemInstruction:
          "Eres un tutor universitario experto en Fisicoquímica para Ingeniería Química. Elabora materiales académicos rigurosos y didácticos. Explica conceptos, ecuaciones, unidades y procedimientos paso a paso. No inventes datos ni referencias. Organiza la respuesta con títulos Markdown y listas.",
        temperature: 0.3
      }
    });

    const contenido = respuesta.text;

    if (!contenido || !contenido.trim()) {
      return res.status(502).json({
        error: "Gemini no devolvió contenido."
      });
    }

    const respuestaWord = await fetch(
      `http://127.0.0.1:${PORT}/generar-documento`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          titulo,
          contenido
        })
      }
    );

    if (!respuestaWord.ok) {
      const error = await respuestaWord.text();
      console.error("Error al crear Word:", error);

      return res.status(500).json({
        error: "No se pudo crear el documento Word."
      });
    }

    const archivo = Buffer.from(
      await respuestaWord.arrayBuffer()
    );

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    );

    res.setHeader(
      "Content-Disposition",
      'attachment; filename="Material_Fisicoquimica.docx"'
    );

    res.send(archivo);

  } catch (error) {
    console.error("Error en Gemini:", error);

    res.status(500).json({
      error: "Error al generar el documento con Gemini."
    });
  }
});

app.listen(PORT, "0.0.0.0", () => {
  console.log(`Tutor Fisicoquímica API activo en el puerto ${PORT}`);
});
