const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
        LevelFormat, PageBreak, ExternalHyperlink } = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h1(text, color = "1A1A1A") {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold: true, color: "2E2E2E" })]
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 20, ...opts })]
  });
}

function label(text) {
  return new Paragraph({
    spacing: { before: 160, after: 40 },
    children: [new TextRun({ text, font: "Arial", size: 18, bold: true, color: "555555" })]
  });
}

function mono(text) {
  return new Paragraph({
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Courier New", size: 18, color: "1A1A1A" })]
  });
}

function divider() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "C8A96A" } },
    children: []
  });
}

function badge(text, fill = "FFF3DC") {
  return new Table({
    width: { size: 2200, type: WidthType.DXA },
    columnWidths: [2200],
    rows: [new TableRow({ children: [
      new TableCell({
        borders,
        width: { size: 2200, type: WidthType.DXA },
        shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
          new TextRun({ text, font: "Arial", size: 18, bold: true, color: "7A5000" })
        ]})]
      })
    ]})]
  });
}

function captionBox(num, date, time, caption) {
  const headerFill = "1A1A1A";
  const bodyFill = "FAFAFA";

  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      // Header row
      new TableRow({ children: [
        new TableCell({
          borders,
          width: { size: 9360, type: WidthType.DXA },
          shading: { fill: headerFill, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 160, right: 160 },
          children: [new Paragraph({ children: [
            new TextRun({ text: `POST ${num}   `, font: "Arial", size: 20, bold: true, color: "C8A96A" }),
            new TextRun({ text: `${date}  •  ${time}`, font: "Arial", size: 20, color: "AAAAAA" })
          ]})]
        })
      ]]),
      // Caption row
      new TableRow({ children: [
        new TableCell({
          borders,
          width: { size: 9360, type: WidthType.DXA },
          shading: { fill: bodyFill, type: ShadingType.CLEAR },
          margins: { top: 120, bottom: 120, left: 160, right: 160 },
          children: caption.split('\n').map(line =>
            new Paragraph({
              spacing: { before: 40, after: 40 },
              children: [new TextRun({ text: line, font: "Arial", size: 19, color: "1A1A1A" })]
            })
          )
        })
      ]])
    ]
  });
}

function stepTable(steps) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [560, 8800],
    rows: steps.map((step, i) => new TableRow({ children: [
      new TableCell({
        borders,
        width: { size: 560, type: WidthType.DXA },
        shading: { fill: "C8A96A", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 80, right: 80 },
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
          new TextRun({ text: `${i+1}`, font: "Arial", size: 20, bold: true, color: "FFFFFF" })
        ]})]
      }),
      new TableCell({
        borders,
        width: { size: 8800, type: WidthType.DXA },
        shading: { fill: "FAFAFA", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        children: [new Paragraph({ children: [
          new TextRun({ text: step, font: "Arial", size: 19, color: "1A1A1A" })
        ]})]
      })
    ]}))
  });
}

function alertBox(text, fill = "FFF8E7", borderColor = "C8A96A") {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({ children: [
      new TableCell({
        borders: {
          top: { style: BorderStyle.SINGLE, size: 3, color: borderColor },
          bottom: { style: BorderStyle.SINGLE, size: 3, color: borderColor },
          left: { style: BorderStyle.THICK, size: 8, color: borderColor },
          right: { style: BorderStyle.SINGLE, size: 3, color: borderColor },
        },
        width: { size: 9360, type: WidthType.DXA },
        shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 160, right: 160 },
        children: [new Paragraph({ children: [
          new TextRun({ text, font: "Arial", size: 19, color: "1A1A1A" })
        ]})]
      })
    ]})]
  });
}

function imageUrlBox(label_text, url) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1800, 7560],
    rows: [new TableRow({ children: [
      new TableCell({
        borders,
        width: { size: 1800, type: WidthType.DXA },
        shading: { fill: "2E2E2E", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
          new TextRun({ text: label_text, font: "Arial", size: 18, bold: true, color: "C8A96A" })
        ]})]
      }),
      new TableCell({
        borders,
        width: { size: 7560, type: WidthType.DXA },
        shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [
          new TextRun({ text: url, font: "Courier New", size: 16, color: "1A1A1A" })
        ]})]
      })
    ]})]
  });
}

const spacing = (n) => new Paragraph({ spacing: { before: n, after: 0 }, children: [] });

// ── CAPTIONS ──────────────────────────────────────────────────────────────────

const captions = [
  {
    num: 1, date: "Terça, 17 jun", time: "12h00",
    text: `Você sabia que a gente faz feijoada todo sábado? 🫘

Todo sábado o Nômade vira o ponto de feijoada mais bonito de São Paulo.

Buffet completo por R$90 por pessoa — e quem traz acompanhante ganha uma feijoada cortesia. Isso mesmo: você paga a sua, a do seu convidado é por conta da casa.

Mas tem condição: a cortesia vale por pessoa pagante. Um casal, por exemplo: dois pagam e recebem uma cortesia. Um grupo de quatro: quatro pagam e recebem quatro cortesias.

É feijoada de restaurante de verdade. Sem enrolação.

📍 Nômade Bar & Restaurante — Rua Henrique Schaumann, 264, Pinheiros
📅 Todo sábado · Reservas via link na bio

#feijoada #nomaderestaurante #feijoadasp #sabadosp #restauranteSP #pinheiros`
  },
  {
    num: 2, date: "Quinta, 19 jun", time: "18h00",
    text: `Feijoada de restaurante bonito costuma decepcionar. A nossa não. 🫘

Ambiente bonito não sustenta prato fraco. A gente sabe disso.

É por isso que o nosso buffet é levado a sério: feijão de verdade, carnes bem selecionadas, acompanhamentos certos, no ambiente que o Nômade tem o cuidado de manter.

R$90 por pessoa. E o acompanhante ganha uma feijoada cortesia.

Todo sábado. Reserva garante o seu lugar.

📍 Nômade Bar & Restaurante — Rua Henrique Schaumann, 264, Pinheiros
🔗 Link na bio para reservar

#feijoada #feijoadasp #sabadosp #nomaderestaurante #restaurantepinheiros`
  },
  {
    num: 3, date: "Sexta, 20 jun", time: "10h00",
    text: `Tudo que você precisa saber antes de vir na feijoada do Nômade 📋

✔ Buffet completo por R$90 por pessoa
✔ 1 feijoada cortesia por acompanhante pagante
✔ Todo sábado — 17 de junho a 31 de julho
✔ Reserva recomendada

O que vem no buffet?
Feijão preto, costelinha, carne seca, lombo, paio, linguiça, couve refogada, farofa, arroz e laranja. Do jeito que tem que ser.

Tem ambiente coberto e área aberta. O espaço é o Nômade — então você já sabe o nível.

📍 Rua Henrique Schaumann, 264, Pinheiros
🔗 Reservas: link na bio

#feijoada #feijoadasp #nomaderestaurante #pinheiros #sabadosp #restauranteSP`
  },
  {
    num: 4, date: "Sexta, 20 jun", time: "17h00",
    text: `Sábado tá chegando. Você ainda não garantiu a sua feijoada cortesia? 👀

Lembra: cada pessoa pagante leva uma feijoada cortesia pra quem trouxer. Traz a galera, aproveita mais.

R$90 por pessoa. Buffet completo. Ambiente Nômade.

Reserva agora pelo link na bio — amanhã pode ser tarde.

📍 Rua Henrique Schaumann, 264, Pinheiros
📅 Sábado, a partir do almoço

#feijoada #sabadosp #nomaderestaurante #feijoadasp #pinheiros`
  },
  {
    num: 5, date: "Sábado, 21 jun", time: "10h00",
    text: `Sábado no Nômade é assim. 🫘✨

Hoje tem feijoada.

Buffet completo por R$90 — e quem traz um acompanhante ganha uma feijoada cortesia.

Ainda tem lugar. Reserva direto pelo link na bio ou manda mensagem pra gente.

📍 Nômade Bar & Restaurante — Rua Henrique Schaumann, 264, Pinheiros

#feijoadanomade #sabadosp #feijoadasp #restauranteSP #pinheiros #nomaderestaurante`
  },
  {
    num: 6, date: "Segunda, 22 jun", time: "12h00",
    text: `Essa é a feijoada que o seu grupo merecia ter descoberto antes. 🫘

Final de semana passado o Nômade reuniu gente boa em volta de uma mesa e de uma feijoada de verdade.

A próxima é no sábado que vem. E a cortesia continua valendo — uma por pessoa pagante.

R$90 por pessoa. Buffet completo. O ambiente você já conhece.

Reserva pelo link na bio — sábado enche rápido.

📍 Rua Henrique Schaumann, 264, Pinheiros

#feijoada #feijoadasp #nomaderestaurante #sabadosp #restaurantepinheiros #restaurantesp`
  },
  {
    num: 7, date: "Quarta, 24 jun", time: "12h00",
    text: `Por trás da feijoada do Nômade tem muita gente trabalhando com cuidado. 🫘

A feijoada que chega na sua mesa passa por escolha de cortes, tempo de preparo e um buffet pensado pra manter o nível — toda semana, todo sábado.

Feijão preto, costelinha, carne seca, lombo, paio, linguiça, couve, farofa, arroz, laranja. Sem atalho.

R$90 por pessoa. Cortesia para acompanhante. Todo sábado.

📍 Nômade Bar & Restaurante — Rua Henrique Schaumann, 264, Pinheiros
🔗 Reservas via link na bio

#bastidores #feijoada #feijoadasp #nomaderestaurante #sabadosp #restaurantesp #pinheiros`
  },
  {
    num: 8, date: "Sexta, 26 jun", time: "12h00",
    text: `R$90 de feijoada. Você gasta mais no delivery. 🫘

Buffet completo por R$90 por pessoa — e o acompanhante ganha uma feijoada cortesia.

Feijão preto, costelinha, carne seca, lombo, paio, linguiça, couve, farofa, arroz e laranja.

No Nômade. Todo sábado. Até 31 de julho.

Não precisa de mais argumento que esse.

📍 Rua Henrique Schaumann, 264, Pinheiros
🔗 Reservas: link na bio

#feijoada #feijoadasp #nomaderestaurante #sabadosp #pinheiros #restaurantesp`
  }
];

const storiesCaption = `Stories — Usar Stories.png

TEXTO SOBRE A IMAGEM (adicionar na ferramenta do Instagram/Facebook):
"Feijoada todo sábado no Nômade 🫘
R$90 por pessoa + 1 cortesia por acompanhante
Buffet completo · Reservas: link na bio"

STICKER RECOMENDADO: Adicionar sticker de localização "Nômade Bar & Restaurante"
LINK: Adicionar link na bio ou sticker de link (se conta tiver +10k seguidores ou verificada)

FREQUÊNCIA SUGERIDA:
• Toda quinta ou sexta antes do sábado
• Opcional: postar também no próprio sábado de manhã`;

// ── BUILD DOC ─────────────────────────────────────────────────────────────────

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 20 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "1A1A1A" },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: "Arial", color: "2E2E2E" },
        paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [{
        level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
      }]}
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1280, bottom: 1440, left: 1280 }
      }
    },
    children: [
      // ── CAPA ──────────────────────────────────────────────────────────────
      new Table({
        width: { size: 9346, type: WidthType.DXA },
        columnWidths: [9346],
        rows: [new TableRow({ children: [
          new TableCell({
            borders: noBorders,
            width: { size: 9346, type: WidthType.DXA },
            shading: { fill: "1A1A1A", type: ShadingType.CLEAR },
            margins: { top: 400, bottom: 400, left: 320, right: 320 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [
                new TextRun({ text: "NÔMADE BAR & RESTAURANTE", font: "Arial", size: 18, bold: true, color: "C8A96A" })
              ]}),
              spacing(120),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [
                new TextRun({ text: "Feijoada dos Sábados", font: "Arial", size: 36, bold: true, color: "FFFFFF" })
              ]}),
              spacing(80),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [
                new TextRun({ text: "Pacote de Conteúdo Orgânico — Instagram & Facebook", font: "Arial", size: 20, color: "AAAAAA" })
              ]}),
              spacing(80),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [
                new TextRun({ text: "17 jun a 31 jul 2026  •  8 posts + Stories", font: "Arial", size: 18, color: "888888" })
              ]})
            ]
          })
        ]})]
      }),

      spacing(300),

      // ── SEÇÃO 1: STATUS TÉCNICO ────────────────────────────────────────────
      h1("1. Status de Publicação Automática", "CC3300"),
      p("As três rotas de publicação automática foram testadas e estão bloqueadas:"),
      spacing(80),

      new Table({
        width: { size: 9346, type: WidthType.DXA },
        columnWidths: [3200, 2000, 4146],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 3200, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Rota", font: "Arial", size: 18, bold: true, color: "C8A96A" })] })] }),
            new TableCell({ borders, width: { size: 2000, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Status", font: "Arial", size: 18, bold: true, color: "C8A96A" })] })] }),
            new TableCell({ borders, width: { size: 4146, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Causa", font: "Arial", size: 18, bold: true, color: "C8A96A" })] })] }),
          ]]),
          ...[
            ["Composio/Ryze — instagram_*", "❌ BLOQUEADO", "Erro 403 — proxy execute não habilitado nesta API key"],
            ["Metricool API — createScheduledPost", "❌ QUEBRADO", "Bug de validação de schema (campo 'date' ausente)"],
            ["Meta Graph API direto", "❌ BLOQUEADO", "@no.madebar não vinculado à página no Business Manager"],
          ].map(([rota, status, causa]) => new TableRow({ children: [
            new TableCell({ borders, width: { size: 3200, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: rota, font: "Arial", size: 17, color: "1A1A1A" })] })] }),
            new TableCell({ borders, width: { size: 2000, type: WidthType.DXA }, shading: { fill: "FFF0F0", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: status, font: "Arial", size: 17, bold: true, color: "CC0000" })] })] }),
            new TableCell({ borders, width: { size: 4146, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: causa, font: "Arial", size: 17, color: "444444" })] })] }),
          ]}))
        ]
      }),

      spacing(200),
      alertBox("SOLUÇÃO IMEDIATA: Publique manualmente via Metricool (interface web) usando as legendas prontas na Seção 3. Leva menos de 20 minutos para agendar os 8 posts.", "FFF8E7", "C8A96A"),

      spacing(300),
      divider(),
      spacing(100),

      // ── SEÇÃO 2: CORREÇÃO PERMANENTE ────────────────────────────────────────
      h1("2. Correção Permanente — Vincular @no.madebar ao Business Manager"),
      p("Isso resolve o bloqueio da Meta Graph API e permite automação futura. Faça uma vez e nunca mais terá esse problema."),
      spacing(120),

      h2("2.1 Vincular Instagram à Página do Facebook"),
      p("Acesse: business.facebook.com → Configurações → Contas → Contas do Instagram"),
      spacing(80),

      stepTable([
        "Acesse business.facebook.com e faça login com a conta que administra o Nômade.",
        "No menu lateral esquerdo, clique em Configurações (ícone de engrenagem).",
        "Vá em Contas → Contas do Instagram.",
        "Clique em Adicionar.",
        "Faça login na conta @no.madebar quando solicitado.",
        "Após conectar, vincule a conta à Página 'Nômade Bar & Restaurante' (ID: 298919070175171).",
        "Confirme. Pronto — a API agora reconhece @no.madebar como conta de negócios vinculada."
      ]),

      spacing(200),
      alertBox("ATENÇÃO: A conta @no.madebar precisa ser uma conta profissional (Criador ou Empresa) no Instagram para ser vinculada. Se ainda for pessoal, vá em Configurações do Instagram → Tipo de conta → Mudar para conta profissional.", "FFF0F0", "CC3300"),

      spacing(200),

      h2("2.2 Verificar Tipo de Conta do Instagram"),
      stepTable([
        "Abra o Instagram no celular e entre em @no.madebar.",
        "Vá em Configurações e privacidade → Tipo de conta e ferramentas.",
        "Se aparecer 'Mudar para conta profissional', clique e selecione Empresa.",
        "Escolha a categoria: Restaurante.",
        "Retorne ao Business Manager para vincular (passo 2.1)."
      ]),

      spacing(300),
      divider(),
      spacing(100),

      // ── SEÇÃO 3: COMO AGENDAR ────────────────────────────────────────────────
      h1("3. Como Agendar no Metricool (Interface Web)"),
      p("O Metricool via interface web funciona normalmente. A API está quebrada mas o site sim. Use o site para agendar todos os posts agora."),
      spacing(120),

      stepTable([
        "Acesse app.metricool.com e faça login com a conta do Nômade.",
        "Clique em Planner (calendário) no menu lateral.",
        "Clique em Criar publicação (botão azul ou +).",
        "Selecione Instagram (@no.madebar) e Facebook (Nômade Bar & Restaurante) ao mesmo tempo.",
        "Faça upload do arquivo Post.png (imagem do feed — proporção 4:5).",
        "Cole a legenda do post correspondente (Seção 4 deste documento).",
        "Configure data e hora conforme o calendário abaixo.",
        "Clique em Agendar. Repita para cada um dos 8 posts.",
      ]),

      spacing(200),
      alertBox("Para os Stories: crie publicação separada, selecione 'Story' como formato, use o arquivo Stories.png (proporção 9:16) e adicione o texto sobre a imagem dentro do próprio Instagram ao publicar. Agende para toda quinta-feira às 18h.", "FFF8E7", "C8A96A"),

      spacing(200),

      h2("Arquivos de Imagem"),
      spacing(80),
      imageUrlBox("FEED (Post.png)", "https://v3b.fal.media/files/b/0a9e518b/N492K9ag4UPgDl3ZMyFre_501ef8ff1453.png"),
      spacing(80),
      imageUrlBox("STORIES (Stories.png)", "https://v3b.fal.media/files/b/0a9e5191/lTrEegIpAGCn0fxJLeeTs_d8ae40771d0f.png"),
      spacing(80),
      p("Use os arquivos da pasta G:\\Meu Drive\\Feijoada\\ para upload — qualidade máxima garantida.", { color: "555555", italics: true }),

      spacing(300),
      divider(),
      spacing(100),

      // ── SEÇÃO 4: LEGENDAS ──────────────────────────────────────────────────
      h1("4. Calendário de Conteúdo — 8 Posts Prontos"),
      p("Imagem: usar Post.png em todos os posts. Cole a legenda exatamente como está — hashtags já incluídas."),
      spacing(120),

      // Posts
      ...captions.flatMap((c, i) => [
        captionBox(c.num, c.date, c.time, c.text),
        spacing(i < captions.length - 1 ? 200 : 100)
      ]),

      spacing(300),
      divider(),
      spacing(100),

      // ── SEÇÃO 5: STORIES ──────────────────────────────────────────────────
      h1("5. Conteúdo para Stories"),
      spacing(80),

      new Table({
        width: { size: 9346, type: WidthType.DXA },
        columnWidths: [9346],
        rows: [new TableRow({ children: [
          new TableCell({
            borders,
            width: { size: 9346, type: WidthType.DXA },
            shading: { fill: "FAFAFA", type: ShadingType.CLEAR },
            margins: { top: 160, bottom: 160, left: 240, right: 240 },
            children: storiesCaption.split('\n').map(line =>
              new Paragraph({
                spacing: { before: line === '' ? 80 : 40, after: 40 },
                children: [new TextRun({
                  text: line,
                  font: line.startsWith('•') || line.startsWith('✔') ? "Arial" : "Arial",
                  size: 19,
                  bold: line.startsWith('TEXTO') || line.startsWith('STICKER') || line.startsWith('LINK') || line.startsWith('FREQUÊNCIA'),
                  color: "1A1A1A"
                })]
              })
            )
          })
        ]})]
      }),

      spacing(300),
      divider(),
      spacing(100),

      // ── SEÇÃO 6: RESUMO ──────────────────────────────────────────────────
      h1("6. Resumo — Próximos Passos"),
      spacing(80),

      new Table({
        width: { size: 9346, type: WidthType.DXA },
        columnWidths: [1200, 5346, 1400, 1400],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 1200, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Prioridade", font: "Arial", size: 17, bold: true, color: "C8A96A" })] })] }),
            new TableCell({ borders, width: { size: 5346, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Ação", font: "Arial", size: 17, bold: true, color: "C8A96A" })] })] }),
            new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Onde", font: "Arial", size: 17, bold: true, color: "C8A96A" })] })] }),
            new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, shading: { fill: "2E2E2E", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Quando", font: "Arial", size: 17, bold: true, color: "C8A96A" })] })] }),
          ]]),
          ...[
            ["🔴 URGENTE", "Agendar 8 posts + Stories no Metricool (interface web)", "app.metricool.com", "Hoje"],
            ["🟡 IMPORTANTE", "Vincular @no.madebar à página no Meta Business Manager", "business.facebook.com", "Esta semana"],
            ["🟢 OPCIONAL", "Verificar se API do Metricool foi corrigida e testar novamente", "MCP Metricool", "2 semanas"],
          ].map(([prio, acao, onde, quando]) => new TableRow({ children: [
            new TableCell({ borders, width: { size: 1200, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: prio, font: "Arial", size: 17, color: "1A1A1A" })] })] }),
            new TableCell({ borders, width: { size: 5346, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: acao, font: "Arial", size: 17, color: "1A1A1A" })] })] }),
            new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: onde, font: "Arial", size: 17, color: "444444" })] })] }),
            new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, shading: { fill: "FAFAFA", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: quando, font: "Arial", size: 17, color: "444444" })] })] }),
          ]}))
        ]
      }),

      spacing(200),
      p("Anúncios pagos (Meta Ads) já estão configurados e rodando conforme campaign criada na sessão anterior.", { color: "555555", italics: true }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/sessions/fervent-lucid-tesla/mnt/Feijoada/Feijoada_Conteudo_Organico.docx", buffer);
  console.log("OK — arquivo criado");
}).catch(err => {
  console.error("ERRO:", err.message);
  process.exit(1);
});
