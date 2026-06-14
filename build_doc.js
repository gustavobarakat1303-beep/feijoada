var docx = require('docx');
var Document = docx.Document;
var Packer = docx.Packer;
var Paragraph = docx.Paragraph;
var TextRun = docx.TextRun;
var Table = docx.Table;
var TableRow = docx.TableRow;
var TableCell = docx.TableCell;
var AlignmentType = docx.AlignmentType;
var HeadingLevel = docx.HeadingLevel;
var BorderStyle = docx.BorderStyle;
var WidthType = docx.WidthType;
var ShadingType = docx.ShadingType;
var fs = require('fs');

var BDR = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
var BDRS = { top: BDR, bottom: BDR, left: BDR, right: BDR };
var NOBDR = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
var NODRS = { top: NOBDR, bottom: NOBDR, left: NOBDR, right: NOBDR };
var NOSHD = { type: ShadingType.CLEAR, color: "auto", fill: "FFFFFF" };

function sp(n) {
  return new Paragraph({ spacing: { before: n, after: 0 }, children: [] });
}

function h1(text, color) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 300, after: 120 },
    children: [new TextRun({ text: text, bold: true, size: 28, color: color || "1A1A2E", font: "Arial" })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text: text, bold: true, size: 22, color: "2D6A4F", font: "Arial" })]
  });
}

function p(text, opts) {
  opts = opts || {};
  return new Paragraph({
    alignment: opts.center ? AlignmentType.CENTER : AlignmentType.LEFT,
    spacing: { before: 60, after: 60 },
    children: [new TextRun({
      text: text,
      size: opts.size || 20,
      color: opts.color || "333333",
      bold: opts.bold || false,
      italic: opts.italic || false,
      font: "Arial"
    })]
  });
}

function divider() {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "DDDDDD" } },
    spacing: { before: 200, after: 200 },
    children: []
  });
}

function alertBox(text, fill, textColor) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    borders: NODRS,
    rows: [new TableRow({
      children: [new TableCell({
        borders: NODRS,
        shading: { type: ShadingType.CLEAR, color: "auto", fill: fill || "FFF3CD" },
        margins: { top: 140, bottom: 140, left: 200, right: 200 },
        children: [new Paragraph({
          spacing: { before: 0, after: 0 },
          children: [new TextRun({ text: text, size: 18, color: textColor || "856404", bold: true, font: "Arial" })]
        })]
      })]
    })]
  });
}

function infoRow(label, value, shade) {
  return new TableRow({
    children: [
      new TableCell({
        width: { size: 2800, type: WidthType.DXA },
        borders: BDRS,
        shading: { type: ShadingType.CLEAR, color: "auto", fill: shade || "F0F0F0" },
        margins: { top: 100, bottom: 100, left: 160, right: 160 },
        children: [new Paragraph({
          spacing: { before: 0, after: 0 },
          children: [new TextRun({ text: label, bold: true, size: 18, color: "444444", font: "Arial" })]
        })]
      }),
      new TableCell({
        width: { size: 6560, type: WidthType.DXA },
        borders: BDRS,
        shading: NOSHD,
        margins: { top: 100, bottom: 100, left: 160, right: 160 },
        children: [new Paragraph({
          spacing: { before: 0, after: 0 },
          children: [new TextRun({ text: value, size: 18, color: "222222", font: "Arial" })]
        })]
      })
    ]
  });
}

function twoColTable(rows, col1w, col2w) {
  col1w = col1w || 2800;
  col2w = col2w || 6560;
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    borders: NODRS,
    rows: rows
  });
}

function resumoTable() {
  return twoColTable([
    infoRow("Produto", "Feijoada Buffet — todo sábado"),
    infoRow("Período", "17 de junho a 31 de julho de 2026"),
    infoRow("Preço", "R$ 90,00 por pessoa"),
    infoRow("Cortesia", "1 feijoada gratuita por acompanhante pagante"),
    infoRow("Canais", "Instagram Feed · Instagram Stories · Facebook Feed · Facebook Stories"),
    infoRow("Ferramenta", "Metricool (agendamento manual — web)"),
    infoRow("Imagem Feed", "Post.png (1080×1080 px)"),
    infoRow("Imagem Stories", "Stories.png (1080×1920 px)")
  ]);
}

function statusTable() {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    borders: NODRS,
    rows: [
      new TableRow({
        children: [
          new TableCell({ width: { size: 2800, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Canal", bold: true, size: 18, color: "FFFFFF", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Status", bold: true, size: 18, color: "FFFFFF", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3560, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Método", bold: true, size: 18, color: "FFFFFF", font: "Arial" })] })] })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({ width: { size: 2800, type: WidthType.DXA }, borders: BDRS, shading: NOSHD, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Instagram Feed", size: 18, color: "333333", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "FFF3CD" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "⚠ Manual necessário", size: 18, color: "856404", bold: true, font: "Arial" })] })] }),
          new TableCell({ width: { size: 3560, type: WidthType.DXA }, borders: BDRS, shading: NOSHD, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Metricool web (app.metricool.com)", size: 18, color: "333333", font: "Arial" })] })] })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({ width: { size: 2800, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "F8F8F8" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Facebook Feed", size: 18, color: "333333", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "FFF3CD" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "⚠ Manual necessário", size: 18, color: "856404", bold: true, font: "Arial" })] })] }),
          new TableCell({ width: { size: 3560, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "F8F8F8" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Metricool web (app.metricool.com)", size: 18, color: "333333", font: "Arial" })] })] })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({ width: { size: 2800, type: WidthType.DXA }, borders: BDRS, shading: NOSHD, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Instagram Stories", size: 18, color: "333333", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "FFF3CD" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "⚠ Manual necessário", size: 18, color: "856404", bold: true, font: "Arial" })] })] }),
          new TableCell({ width: { size: 3560, type: WidthType.DXA }, borders: BDRS, shading: NOSHD, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Metricool web (app.metricool.com)", size: 18, color: "333333", font: "Arial" })] })] })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({ width: { size: 2800, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "F8F8F8" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Facebook Stories", size: 18, color: "333333", font: "Arial" })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "FFF3CD" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "⚠ Manual necessário", size: 18, color: "856404", bold: true, font: "Arial" })] })] }),
          new TableCell({ width: { size: 3560, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "F8F8F8" }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Metricool web (app.metricool.com)", size: 18, color: "333333", font: "Arial" })] })] })
        ]
      })
    ]
  });
}

function captionBlock(num, date, time, lines) {
  var elements = [];
  elements.push(new Table({
    width: { size: 9360, type: WidthType.DXA },
    borders: NODRS,
    rows: [new TableRow({
      children: [new TableCell({
        borders: NODRS,
        shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" },
        margins: { top: 120, bottom: 120, left: 200, right: 200 },
        children: [new Paragraph({
          spacing: { before: 0, after: 0 },
          children: [new TextRun({ text: "POST " + num + "  |  " + date + "  |  " + time, bold: true, size: 20, color: "FFFFFF", font: "Arial" })]
        })]
      })]
    })]
  }));
  var lineArr = lines.split('\n');
  lineArr.forEach(function(line) {
    elements.push(new Paragraph({
      spacing: { before: 40, after: 40 },
      children: [new TextRun({ text: line, size: 19, color: "222222", font: "Arial" })]
    }));
  });
  return elements;
}

var captions = [
  {
    num: 1, date: "Ter 17/jun", time: "12h00",
    text: "Você sabia que a gente faz feijoada todo sábado?\n\nNão é evento. Não é data especial. É toda semana, aqui no Nômade.\n\nBuffet completo de feijoada autoral — carnes selecionadas, acompanhamentos impecáveis, farofa da casa, laranja, couve e tudo que esse prato merece.\n\nR$ 90 por pessoa. E o melhor: você traz um acompanhante, a feijoada dele é por nossa conta.\n\n📍 Nômade Bar & Restaurante — Pinheiros/Faria Lima\n📅 Todo sábado | Horário: almoço\n🔗 Reserve pelo link na bio\n\n#Nômade #Feijoada #FeijoadadoNomade #Pinheiros #FariaLima #SabadoNoNomade"
  },
  {
    num: 2, date: "Qui 19/jun", time: "18h00",
    text: "Feijoada de restaurante bonito costuma decepcionar. A nossa não.\n\nA gente sabe que existe um preconceito: lugar com design bonito geralmente entrega mais ambiente do que comida. No Nômade a gente fez questão de não ser assim.\n\nNossa feijoada é feita com carnes selecionadas, caldeirão no ponto certo, acompanhamentos que completam — não que enchem o prato pra disfarçar.\n\nBuffet completo. R$ 90/pessoa. 1 feijoada cortesia pro seu acompanhante.\n\nTodo sábado. Reserve com antecedência.\n\n📍 Nômade — Pinheiros/Faria Lima\n🔗 Link na bio\n\n#Nômade #Feijoada #AlmocoSabado #FoodLovers #Pinheiros"
  },
  {
    num: 3, date: "Sex 20/jun", time: "10h00",
    text: "Tudo que você precisa saber antes de vir na feijoada do Nômade:\n\n✅ É todo sábado — não precisa esperar data especial\n✅ Buffet completo: feijão, carnes, arroz, farofa, couve, laranja, vinagrete\n✅ R$ 90 por pessoa\n✅ 1 acompanhante com feijoada cortesia\n✅ Reserve pelo link na bio\n✅ Ambiente interno + área externa\n✅ Drinks autorais disponíveis pra acompanhar\n\nAmanhã é sábado. Sua mesa ainda tá disponível?\n\n📍 Nômade Bar & Restaurante | Pinheiros/Faria Lima\n\n#Nômade #FeijoadadeSabado #Feijoada #Pinheiros #FariaLima #AlmocoSabado"
  },
  {
    num: 4, date: "Sex 20/jun", time: "17h00",
    text: "Sábado tá chegando. Você ainda não garantiu sua mesa na feijoada do Nômade?\n\nAmanhã — feijoada buffet, R$ 90 por pessoa, 1 cortesia pro seu acompanhante.\n\nCarnes selecionadas. Caldeirão no ponto. Ambiente do Nômade — que você já conhece, ou vai querer conhecer.\n\nReserve agora pelo link na bio. Amanhã esgota.\n\n📍 Nômade Bar & Restaurante | Pinheiros\n\n#Nômade #Feijoada #SabadoDoNomade #Pinheiros #ReserveAgora"
  },
  {
    num: 5, date: "Sáb 21/jun", time: "10h00",
    text: "Sábado no Nômade é assim:\n\n☀️ Mesa garantida\n🫕 Feijoada no caldeirão\n🥂 Um drink pra começar\n🌿 Ambiente que faz você querer ficar\n\nBom sábado pra quem já está com a reserva. Ainda dá tempo de garantir a sua.\n\nBuffet completo | R$ 90/pessoa | 1 cortesia pro acompanhante\n\n📍 Nômade — Pinheiros/Faria Lima\n🔗 Reserve pelo link na bio\n\n#Nômade #Feijoada #SabadoNoNomade #Pinheiros #BomSabado"
  },
  {
    num: 6, date: "Seg 22/jun", time: "12h00",
    text: "Essa é a feijoada que o seu grupo merecia.\n\nSábado passado o salão encheu. As mesas do jardim esgotaram antes das 11h. A feijoada acabou com elogios que não esperávamos ouvir — e a gente ouviu muito.\n\nSe você veio, obrigado. Se ficou de vir, o próximo sábado já chegou.\n\nBuffet completo | R$ 90/pessoa | 1 cortesia\nTodo sábado | Reserve com antecedência\n\n📍 Nômade Bar & Restaurante | Pinheiros/Faria Lima\n🔗 Link na bio\n\n#Nômade #Feijoada #Pinheiros #FariaLima #SabadoNoNomade"
  },
  {
    num: 7, date: "Qua 24/jun", time: "12h00",
    text: "Por trás da feijoada do Nômade tem muita gente trabalhando desde cedo.\n\nO caldeirão começa antes do sol raiar. As carnes são selecionadas na véspera. A farofa é feita na hora. O ambiente é preparado com calma.\n\nTudo isso pra você chegar no sábado e só se preocupar em aproveitar.\n\nBuffet completo de feijoada | R$ 90/pessoa | 1 cortesia pro acompanhante\n\nTodo sábado. Reserve com antecedência pelo link na bio.\n\n📍 Nômade | Pinheiros/Faria Lima\n\n#Nômade #Feijoada #BastidoresDaCozinha #Pinheiros #AlmocoDeVerdade"
  },
  {
    num: 8, date: "Sex 26/jun", time: "12h00",
    text: "R$ 90 de feijoada. Você gasta mais no delivery.\n\nE no delivery você não tem:\n❌ Ambiente do Nômade\n❌ Caldeirão no ponto certo\n❌ Carnes selecionadas no buffet\n❌ 1 feijoada cortesia pro seu acompanhante\n❌ Drink autoral pra acompanhar\n\nAmanhã é sábado. Última chance de garantir sua mesa.\n\n📍 Nômade Bar & Restaurante | Pinheiros/Faria Lima\n🔗 Reserve agora pelo link na bio\n\n#Nômade #Feijoada #FeijoadadeSabado #Pinheiros #FariaLima #ValeAPena"
  }
];

function calendarTable() {
  var headerRow = new TableRow({
    children: [
      new TableCell({ width: { size: 500, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "#", bold: true, size: 16, color: "FFFFFF", font: "Arial" })] })] }),
      new TableCell({ width: { size: 1400, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Data", bold: true, size: 16, color: "FFFFFF", font: "Arial" })] })] }),
      new TableCell({ width: { size: 900, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Hora", bold: true, size: 16, color: "FFFFFF", font: "Arial" })] })] }),
      new TableCell({ width: { size: 2200, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Canal", bold: true, size: 16, color: "FFFFFF", font: "Arial" })] })] }),
      new TableCell({ width: { size: 4360, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Início da legenda", bold: true, size: 16, color: "FFFFFF", font: "Arial" })] })] })
    ]
  });

  var schedule = [
    ["1", "Ter 17/jun", "12h00", "IG Feed + FB Feed", "Você sabia que a gente faz feijoada..."],
    ["2", "Qui 19/jun", "18h00", "IG Feed + FB Feed", "Feijoada de restaurante bonito..."],
    ["3", "Sex 20/jun", "10h00", "IG Feed + FB Feed", "Tudo que você precisa saber antes..."],
    ["4", "Sex 20/jun", "17h00", "IG Feed + FB Feed", "Sábado tá chegando. Você ainda não..."],
    ["5", "Sáb 21/jun", "10h00", "IG Feed + FB Feed", "Sábado no Nômade é assim..."],
    ["S1","Sex 20/jun", "16h00", "IG Stories + FB Stories", "Stories campanha — usar Stories.png"],
    ["6", "Seg 22/jun", "12h00", "IG Feed + FB Feed", "Essa é a feijoada que o seu grupo..."],
    ["7", "Qua 24/jun", "12h00", "IG Feed + FB Feed", "Por trás da feijoada do Nômade..."],
    ["8", "Sex 26/jun", "12h00", "IG Feed + FB Feed", "R$90 de feijoada. Você gasta mais..."],
    ["S2","Sex 26/jun", "16h00", "IG Stories + FB Stories", "Stories reforço — usar Stories.png"]
  ];

  var rows = [headerRow];
  schedule.forEach(function(item, idx) {
    var fill = idx % 2 === 0 ? "FFFFFF" : "F8F8F8";
    rows.push(new TableRow({
      children: [
        new TableCell({ width: { size: 500, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: item[0], size: 16, color: "333333", font: "Arial" })] })] }),
        new TableCell({ width: { size: 1400, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: item[1], size: 16, color: "333333", font: "Arial" })] })] }),
        new TableCell({ width: { size: 900, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: item[2], size: 16, color: "333333", font: "Arial" })] })] }),
        new TableCell({ width: { size: 2200, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: item[3], size: 16, color: "333333", font: "Arial" })] })] }),
        new TableCell({ width: { size: 4360, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: item[4], size: 16, color: "555555", font: "Arial" })] })] })
      ]
    }));
  });

  return new Table({ width: { size: 9360, type: WidthType.DXA }, borders: NODRS, rows: rows });
}

function coverTable() {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    borders: NODRS,
    rows: [new TableRow({
      children: [new TableCell({
        borders: NODRS,
        shading: { type: ShadingType.CLEAR, color: "auto", fill: "1A1A2E" },
        margins: { top: 600, bottom: 600, left: 400, right: 400 },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 120 }, children: [new TextRun({ text: "NÔMADE BAR & RESTAURANTE", bold: true, size: 36, color: "C8A96E", font: "Arial" })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 200 }, children: [new TextRun({ text: "Campanha Feijoada de Sábado", size: 28, color: "FFFFFF", font: "Arial" })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Conteúdo Orgânico — Instagram & Facebook", size: 22, color: "AAAAAA", font: "Arial" })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "17 jun – 31 jul 2026  |  @no.madebar", size: 20, color: "888888", font: "Arial" })] })
        ]
      })]
    })]
  });
}

function metricoolSteps() {
  var steps = [
    "Acesse app.metricool.com e faça login na conta @no.madebar",
    "No painel lateral, clique em Planejador (Planner)",
    "Clique em + Novo Post",
    "Selecione o canal: Instagram Feed (ou Facebook Feed)",
    "Faça upload da imagem: Post.png (para feed) ou Stories.png (para stories)",
    "Cole a legenda completa do post correspondente (veja Seção 5)",
    "Defina a data e hora conforme o calendário da Seção 8",
    "Clique em Agendar — confirme o horário e o canal",
    "Repita para cada post. Stories: selecione canal Stories e imagem Stories.png"
  ];
  var rows = steps.map(function(step, i) {
    var fill = i % 2 === 0 ? "FFFFFF" : "F8F8F8";
    return new TableRow({
      children: [
        new TableCell({ width: { size: 400, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "2D6A4F" }, margins: { top: 100, bottom: 100, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: String(i+1), bold: true, size: 20, color: "FFFFFF", font: "Arial" })] })] }),
        new TableCell({ width: { size: 8960, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 100, bottom: 100, left: 200, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: step, size: 18, color: "333333", font: "Arial" })] })] })
      ]
    });
  });
  return new Table({ width: { size: 9360, type: WidthType.DXA }, borders: NODRS, rows: rows });
}

function imageUrlTable() {
  return twoColTable([
    infoRow("Post.png (Feed)", "https://v3b.fal.media/files/b/0a9e518b/N492K9ag4UPgDl3ZMyFre_501ef8ff1453.png"),
    infoRow("Stories.png (Stories)", "https://v3b.fal.media/files/b/0a9e5191/lTrEegIpAGCn0fxJLeeTs_d8ae40771d0f.png"),
    infoRow("Tamanho Feed", "1080 × 1080 px (quadrado)"),
    infoRow("Tamanho Stories", "1080 × 1920 px (vertical)")
  ]);
}

function bmStepsTable() {
  var steps = [
    "Acesse business.facebook.com e faça login",
    "No menu lateral, vá em Configurações do Negócio",
    "Clique em Contas → Contas do Instagram",
    "Clique em Adicionar e insira: @no.madebar",
    "Aguarde confirmação por e-mail ou no app do Instagram",
    "Após vincular, volte ao Gerenciador de Anúncios para confirmar que a conta aparece"
  ];
  var rows = steps.map(function(step, i) {
    var fill = i % 2 === 0 ? "FFFFFF" : "F8F8F8";
    return new TableRow({
      children: [
        new TableCell({ width: { size: 400, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: "C0392B" }, margins: { top: 100, bottom: 100, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: String(i+1), bold: true, size: 20, color: "FFFFFF", font: "Arial" })] })] }),
        new TableCell({ width: { size: 8960, type: WidthType.DXA }, borders: BDRS, shading: { type: ShadingType.CLEAR, color: "auto", fill: fill }, margins: { top: 100, bottom: 100, left: 200, right: 120 }, children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: step, size: 18, color: "333333", font: "Arial" })] })] })
      ]
    });
  });
  return new Table({ width: { size: 9360, type: WidthType.DXA }, borders: NODRS, rows: rows });
}

// Build all caption elements
var captionElements = [];
captions.forEach(function(c, i) {
  var blocks = captionBlock(c.num, c.date, c.time, c.text);
  blocks.forEach(function(b) { captionElements.push(b); });
  captionElements.push(sp(200));
});

// Stories content
var storiesElements = [
  p("Use a imagem Stories.png para todos os stories da campanha.", { bold: true }),
  sp(80),
  p("VERSÃO 1 — Stories simples (sem link)", { bold: true }),
  p("Texto sobreposto na imagem:\n\"Feijoada todo sábado no Nômade\nR$ 90/pessoa | 1 cortesia pro acompanhante\nReserve pelo link na bio\""),
  sp(80),
  p("VERSÃO 2 — Stories com link no sticker", { bold: true }),
  p("Texto sobreposto na imagem:\n\"Feijoada de sábado no Nômade\nBuffet completo por R$ 90\"\nSticker Link: cole o link de reservas"),
  sp(80),
  alertBox("Dica: Para adicionar texto ou link ao stories no Metricool, use a opção de edição de imagem dentro do criador de post. Alternativamente, publique direto pelo Instagram com o sticker de link.", "E8F5E9", "1B5E20")
];

var children = [
  coverTable(),
  sp(400),

  h1("1. Visão Geral da Campanha"),
  resumoTable(),
  sp(300),
  divider(),

  h1("2. Status dos Canais Orgânicos"),
  alertBox("ATENÇÃO: Todos os canais requerem agendamento manual via Metricool (app.metricool.com). APIs automáticas estão bloqueadas para esta conta.", "FFF3CD", "856404"),
  sp(160),
  statusTable(),
  sp(300),
  divider(),

  h1("3. Imagens da Campanha — URLs CDN"),
  p("Use os links abaixo para fazer upload das imagens no Metricool ou em qualquer plataforma."),
  sp(80),
  imageUrlTable(),
  sp(300),
  divider(),

  h1("4. Como Agendar no Metricool — Passo a Passo"),
  metricoolSteps(),
  sp(300),
  divider(),

  h1("5. Legendas — Feed Instagram & Facebook")
].concat(captionElements).concat([
  divider(),

  h1("6. Conteúdo de Stories"),
  storiesElements[0],
  storiesElements[1],
  storiesElements[2],
  storiesElements[3],
  storiesElements[4],
  storiesElements[5],
  storiesElements[6],
  storiesElements[7],
  sp(300),
  divider(),

  h1("7. AÇÃO URGENTE — Vincular @no.madebar no Business Manager"),
  alertBox("BLOQUEIO IDENTIFICADO: @no.madebar não está vinculada à página Nômade no Meta Business Manager. Isso impede publicação via API. Resolva ANTES de tentar qualquer automação futura.", "FFDDDD", "8B0000"),
  sp(160),
  bmStepsTable(),
  sp(300),
  divider(),

  h1("8. Calendário de Agendamento"),
  calendarTable(),
  sp(400),
  divider(),

  p("Documento gerado automaticamente — Campanha Feijoada Nômade 2026 — Casa dos Bares", { center: true, size: 16, color: "999999", italic: true })
]);

var doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Arial", size: 20 } }
    }
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1280, bottom: 1440, left: 1280 }
      }
    },
    children: children
  }]
});

Packer.toBuffer(doc).then(function(buf) {
  fs.writeFileSync("/sessions/fervent-lucid-tesla/mnt/Feijoada/Feijoada_Conteudo_Organico.docx", buf);
  console.log("OK — arquivo salvo em G:\\Meu Drive\\Feijoada\\Feijoada_Conteudo_Organico.docx");
}).catch(function(err) {
  console.error("ERRO:", err.message);
  console.error(err.stack);
  process.exit(1);
});
