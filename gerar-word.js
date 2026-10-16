const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  BorderStyle,
  LevelFormat,
  Table,
  TableRow,
  TableCell,
  WidthType,
  VerticalAlign,
} = require("docx");
const fs = require("fs");
const path = require("path");

const navy = "1B2A4A";
const muted = "5A5A5A";
const accent = "8B6914";
const soft = "F4F1EC";
const thin = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorder = { top: thin, bottom: thin, left: thin, right: thin };

function cell(children, width, opts = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders: noBorder,
    verticalAlign: opts.verticalAlign || VerticalAlign.TOP,
    shading: opts.shading ? { fill: opts.shading } : undefined,
    margins: { top: opts.mt ?? 40, bottom: opts.mb ?? 40, left: opts.ml ?? 60, right: opts.mr ?? 60 },
    children,
  });
}

function sectionTitle(text) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 10, color: accent, space: 4 },
    },
    children: [new TextRun({ text: text.toUpperCase(), bold: true, color: navy, font: "Calibri", size: 20 })],
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: opts.after ?? 60, line: 240, before: opts.before ?? 0 },
    alignment: opts.align,
    children: [
      new TextRun({
        text,
        font: "Calibri",
        size: opts.size ?? 18,
        color: opts.color ?? "222222",
        bold: opts.bold,
        italics: opts.italics,
      }),
    ],
  });
}

function jobHeader(company, place, period) {
  return new Paragraph({
    spacing: { before: 120, after: 20 },
    children: [
      new TextRun({ text: company, bold: true, font: "Calibri", size: 19, color: navy }),
      new TextRun({ text: `  ·  ${place}`, font: "Calibri", size: 17, color: muted }),
      new TextRun({ text: `  ·  ${period}`, font: "Calibri", size: 17, color: muted }),
    ],
  });
}

function roleLine(title, dates) {
  return new Paragraph({
    spacing: { before: 40, after: 20 },
    children: [
      new TextRun({ text: title, bold: true, font: "Calibri", size: 18, color: "222222" }),
      new TextRun({ text: `  |  ${dates}`, font: "Calibri", size: 16, color: muted, italics: true }),
    ],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 20, line: 230 },
    children: [new TextRun({ text, font: "Calibri", size: 17, color: "222222" })],
  });
}

function compactJob(company, role, period, oneLiner) {
  return new Paragraph({
    spacing: { after: 40, line: 230 },
    children: [
      new TextRun({ text: `${company} — ${role}`, bold: true, font: "Calibri", size: 17, color: navy }),
      new TextRun({ text: ` (${period}). `, font: "Calibri", size: 16, color: muted, italics: true }),
      new TextRun({ text: oneLiner, font: "Calibri", size: 17, color: "222222" }),
    ],
  });
}

const PAGE = 12240;
const MARGIN = 540;
const CONTENT = PAGE - MARGIN * 2; // 11160
const COL_L = 3600;
const COL_R = CONTENT - COL_L;

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 280, hanging: 160 } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
        },
      },
      children: [
        // Header
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 20 },
          children: [new TextRun({ text: "TAÍS REIS", bold: true, font: "Calibri", size: 36, color: navy })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 20 },
          children: [
            new TextRun({
              text: "Coordenadora de Desenvolvimento  ·  Gestão de Times Multidisciplinares  ·  Agile",
              font: "Calibri",
              size: 18,
              color: accent,
              bold: true,
            }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 160 },
          border: {
            bottom: { style: BorderStyle.SINGLE, size: 12, color: accent, space: 1 },
          },
          children: [
            new TextRun({
              text: "Santa Catarina, Brasil  ·  linkedin.com/in/tais-reis-sc",
              font: "Calibri",
              size: 16,
              color: muted,
            }),
          ],
        }),

        // Two-column: perfil + lateral
        new Table({
          width: { size: CONTENT, type: WidthType.DXA },
          columnWidths: [COL_R, COL_L],
          rows: [
            new TableRow({
              children: [
                cell(
                  [
                    sectionTitle("Perfil"),
                    p(
                      "Coordenadora de Desenvolvimento com 20+ anos em tecnologia. Há 7+ anos na Netprecision no ciclo de requisitos, produto e entrega de soluções para gestão de documentos de engenharia. Lidero times de Dev, QA, Suporte e Análise, com KPIs e cultura Agile para reduzir retrabalho e fortalecer o SDLC.",
                      { after: 80, size: 17 }
                    ),
                    p(
                      "Na Softplan, atuei como Product Owner e em qualidade: implantei o SCCD, conduzi certificações ISO e liderei time de correção com 95% de SLA (Scrum/Kanban).",
                      { after: 40, size: 17 }
                    ),

                    sectionTitle("Experiência"),
                    jobHeader("Netprecision Ltda", "São José, SC", "atual"),
                    roleLine("Coordenadora", "Set 2025 — presente"),
                    bullet(
                      "Lidero times multidisciplinares (Dev, QA, Suporte e Analistas), com foco em cultura Agile, fluxos sem desperdício e resolução de problemas complexos."
                    ),
                    bullet(
                      "Uso KPIs estratégicos para orientar crescimento técnico/operacional e excelência no SDLC."
                    ),
                    roleLine("Analista de Sistemas / Business Analyst", "Jul 2019 — Set 2025"),
                    bullet(
                      "Levantamento de requisitos para gestão de engenharia; conceitos de funcionalidades, usabilidade, documentação de escopo e coordenação de desenvolvimento."
                    ),

                    jobHeader("Softplan Planejamento de Sistemas", "Florianópolis, SC", "9a 2m"),
                    roleLine("Product Owner", "Dez 2016 — Fev 2019"),
                    bullet("Gestão de requisitos de clientes; base prévia como Scrum Master e Project Manager."),
                    roleLine("Analista de Qualidade de Software", "Mar 2014 — Nov 2016"),
                    bullet("Auditorias/certificações ISO; implantação do SCCD; liderança do time de correção com 95% de SLA."),
                    bullet("Métodos que elevaram qualidade e processos de uma unidade inteira."),
                    roleLine("Analista de Sistemas / Suporte", "Jan 2010 — Mar 2014"),
                    bullet(
                      "Análise de sistemas e dados, liderança técnica com Scrum/Kanban; requisitos, fluxos e suporte 2º nível."
                    ),

                    jobHeader("Alterdata Tecnologia", "Florianópolis", "4a 4m"),
                    roleLine("Business System Analyst", "Set 2005 — Dez 2009"),
                    bullet("Virei a filial de negativo para positivo em 6 meses; gestão de equipes e operação."),
                    bullet(
                      "Sistema de aprendizagem para 12 softwares de automação; +250 clientes pagantes; responsabilidades administrativas/jurídicas da filial."
                    ),

                    sectionTitle("Experiência anterior (resumo)"),
                    compactJob(
                      "IBM Brasil",
                      "Help Desk Analyst",
                      "2005",
                      "Atendimento interno em microinformática com alta resolução no 1º contato."
                    ),
                    compactJob(
                      "Market Analysis Brasil",
                      "Webdesigner / Designer",
                      "2004–2005",
                      "Análise de dados, web design e diagramação."
                    ),
                    compactJob(
                      "Ifx Network",
                      "Monitoring Specialist",
                      "2002–2004",
                      "Monitoramento de falhas e decisões em situações de alto risco."
                    ),
                    compactJob(
                      "Net Multicanal / Matrix Internet",
                      "Coord./Supervisora Help Desk",
                      "1998–2001",
                      "Liderança de operação, manuais e treinamento; promoção rápida a coordenação."
                    ),
                  ],
                  COL_R,
                  { mr: 120 }
                ),
                cell(
                  [
                    sectionTitle("Competências"),
                    p("Gestão de times", { after: 20, size: 16 }),
                    p("Agile / Scrum / Kanban", { after: 20, size: 16 }),
                    p("Product Owner", { after: 20, size: 16 }),
                    p("Levantamento de requisitos", { after: 20, size: 16 }),
                    p("Desenvolvimento de produtos", { after: 20, size: 16 }),
                    p("Qualidade de software", { after: 20, size: 16 }),
                    p("KPIs e SDLC", { after: 20, size: 16 }),
                    p("Gestão de processos", { after: 20, size: 16 }),
                    p("Treinamento · Escuta ativa", { after: 40, size: 16 }),

                    sectionTitle("Idiomas"),
                    p("Português — Nativo", { after: 20, size: 16 }),
                    p("Inglês — Nativo / Bilíngue", { after: 20, size: 16 }),
                    p("Francês — Intermediário", { after: 20, size: 16 }),
                    p("Espanhol — Básico", { after: 40, size: 16 }),

                    sectionTitle("Formação"),
                    p("Pós em Estratégia e Soluções em IA", { bold: true, size: 16, after: 10 }),
                    p("Anhanguera · 2026–2027 (andamento)", { size: 15, color: muted, after: 60 }),
                    p("Letras — Inglês e Literaturas", { bold: true, size: 16, after: 10 }),
                    p("Estácio · 2022–2025", { size: 15, color: muted, after: 60 }),
                    p("Design de Animação (Bach.)", { bold: true, size: 16, after: 10 }),
                    p("Anhembi Morumbi · 2019–2023", { size: 15, color: muted, after: 60 }),
                    p("MBA Gestão de Projetos", { bold: true, size: 16, after: 10 }),
                    p("Estácio · 2015–2016", { size: 15, color: muted, after: 60 }),
                    p("Esp. Gestão de Pessoas", { bold: true, size: 16, after: 10 }),
                    p("Senac SC · 2011–2012", { size: 15, color: muted, after: 60 }),
                    p("Esp. Gestão de TI", { bold: true, size: 16, after: 10 }),
                    p("Newton Paiva · 2008–2010", { size: 15, color: muted, after: 40 }),

                    sectionTitle("Certificações"),
                    p("AI in Project Management", { after: 20, size: 16 }),
                    p("Jornada da Inteligência Profissional", { after: 20, size: 16 }),
                    p("Duolingo Francês — Intermediário", { after: 40, size: 16 }),

                    sectionTitle("Destaques"),
                    p("Cultura Agile", { bold: true, size: 16, after: 10 }),
                    p("Rituais, fluxos e indicadores com menos retrabalho e mais previsibilidade no SDLC.", {
                      size: 15,
                      after: 50,
                    }),
                    p("95% de SLA", { bold: true, size: 16, after: 10 }),
                    p("Liderança do time de correção na Softplan com alto cumprimento de ANS.", {
                      size: 15,
                      after: 50,
                    }),
                    p("Virada financeira", { bold: true, size: 16, after: 10 }),
                    p("Filial Alterdata: negativo → positivo em 6 meses.", { size: 15, after: 50 }),
                    p("Produto e qualidade", { bold: true, size: 16, after: 10 }),
                    p("PO ao QA: requisitos, ISO, SCCD e usabilidade com impacto no cliente.", {
                      size: 15,
                      after: 20,
                    }),
                  ],
                  COL_L,
                  { shading: soft, ml: 100, mr: 80, mt: 60, mb: 60 }
                ),
              ],
            }),
          ],
        }),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  const preferred = path.join(__dirname, "Curriculo-Tais-Reis.docx");
  const fallback = path.join(__dirname, "Curriculo-Tais-Reis-compacto.docx");
  try {
    fs.writeFileSync(preferred, buffer);
    console.log("Gerado:", preferred);
  } catch (err) {
    if (err.code === "EBUSY" || err.code === "EPERM") {
      fs.writeFileSync(fallback, buffer);
      console.log("Arquivo original aberto. Gerado:", fallback);
    } else {
      throw err;
    }
  }
});
