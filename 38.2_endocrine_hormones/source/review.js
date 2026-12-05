// Answers to the Chapter 38 Chapter Review (textbook pp. 731–732) as a Word file: ../38장_복습문제_풀이.docx
// Run: node review.js
const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Footer, PageNumber } = require("docx");

const FONT = "맑은 고딕";
const SLATE = "5C6B7A", NAVY = "12304A", TEAL = "167D8C";
const OUT = path.join(__dirname, "..", "38장_복습문제_풀이.docx");

// Each item: [question number/label, question (short), answer lines]. **bold** marks the key answer.
const SECTIONS = [
  ["Multiple Choice (객관식)", [
    ["1", "시상하부의 신경분비세포는 …", ["정답: **c** — 콩팥의 물 재흡수를 조절하는 호르몬(ADH)을 만든다.", "a의 생장호르몬·프로락틴은 뇌하수체 전엽 호르몬이고, b의 뇌하수체 후엽에는 호르몬을 분비하는 자체 세포가 없다(시상하부 신경분비세포의 축삭 말단이 있다). d는 인슐린(이자)의 작용이다."]],
    ["2", "표적세포의 호르몬 반응을 결정하는 것은?", ["정답: **d** — 수용체, 활성화되는 2차 전달자, 세포의 종류 모두.", "예: 에피네프린은 심장근육 세포와 간세포 모두에서 cAMP를 늘리지만, 심장은 더 세게 수축하고 간은 글리코겐을 분해한다."]],
    ["3", "스테로이드 호르몬에 속하는 것은?", ["정답: **a** — 테스토스테론.", "생장호르몬은 펩타이드, 멜라토닌은 아미노산 유도체 호르몬이다."]],
    ["4", "펩타이드 호르몬은 …", ["정답: **b** — 대개 표적세포 표면의 수용체에 결합한다.", "수용성이라 세포막을 통과하지 못하고, 2차 전달자를 통해 물질대사를 바꾸거나 특정 유전자의 전사 속도를 바꿀 수 있다(그래서 c와 d의 ‘항상’·‘절대’는 틀림)."]],
    ["5", "음성피드백에서는 …", ["정답: **a** — 변화가 그 변화를 거스르는 반응을 일으킨다.", "c는 양성피드백의 정의다."]],
  ]],
  ["Fill-in-the-Blank (빈칸 채우기)", [
    ["1", "", ["**endocrine glands**(내분비샘) / **target cells**(표적세포) / **receptors**(수용체)"]],
    ["2", "", ["**peptides**(펩타이드), **amino acid derivatives**(아미노산 유도체), **steroids**(스테로이드)", "**Peptides** and **amino acid derived hormones** are mostly water soluble … called **second messengers** … **Steroid hormones** are lipid soluble … causes **transcription of specific genes**(특정 유전자의 전사 → 새 단백질 합성)."]],
    ["3", "", ["**hypothalamus**(시상하부) / **neurosecretory cells**(신경분비세포) / **oxytocin** or **ADH (antidiuretic hormone)**"]],
    ["4", "", ["**FSH**(여포자극호르몬), **LH**(황체형성호르몬), **TSH**(갑상샘자극호르몬), **ACTH**(부신겉질자극호르몬), **GH**(생장호르몬), **prolactin**(프로락틴)"]],
    ["5", "", ["**insulin** / **diabetes mellitus**(당뇨병) / **Glucagon** / **glycogen**"]],
    ["6", "", ["**testes**(정소) / **testosterone**(테스토스테론, 안드로젠) / **ovaries**(난소) / **estrogen**, **progesterone**"]],
    ["7", "", ["부신겉질: **glucocorticoids**(당질코르티코이드, 예: 코르티솔), **mineralocorticoids**(무기질코르티코이드, 예: 알도스테론), **testosterone**", "부신속질: **epinephrine**(에피네프린), **norepinephrine**(노르에피네프린)"]],
  ]],
  ["Review Questions (서술형)", [
    ["1", "막 수용체에 주로 결합하는 호르몬과 그 뒤의 과정", [
      "**펩타이드 호르몬**과 **아미노산 유도체 호르몬**(티록신 제외)이다. 물에는 녹지만 지질에는 녹지 않아 세포막의 인지질 이중층을 통과하지 못하기 때문이다.",
      "① 호르몬(1차 전달자)이 표적세포 표면의 수용체에 결합한다. ② 수용체 결합이 효소를 활성화해 ATP로부터 **고리형 AMP(cAMP)** 같은 **2차 전달자**를 만든다(그 밖에 변형된 지질, Ca²⁺, 일산화질소). ③ 2차 전달자가 세포 안의 다른 효소들을 활성화하고 ④ 활성화된 효소들이 연쇄 반응을 일으켜, 세포의 물질대사를 바꾸거나 특정 유전자의 전사 속도를 바꾼다(또는 둘 다).",
    ]],
    ["2", "세포 안의 수용체에 주로 결합하는 호르몬과 그 뒤의 과정", [
      "**스테로이드 호르몬**(그리고 아미노산 유도체이지만 작용 방식이 비슷한 **티록신**)이다. 스테로이드는 지용성이라 세포막을 통과해 확산하고, 티록신은 운반 단백질이 세포막 너머로 옮긴다.",
      "① 호르몬이 세포질이나 핵 안의 수용체와 결합해 **호르몬-수용체 복합체**를 만든다(세포질에 있으면 복합체가 핵으로 이동). ② 복합체가 DNA의 특정 유전자에 결합한다. ③ 그 유전자의 **전사**가 촉진되어 mRNA가 만들어진다. ④ mRNA가 세포질로 나가 리보솜에서 **새 단백질의 합성**을 지시한다(예: 테스토스테론 → 근육·턱수염 등의 발달에 관여하는 단백질).",
    ]],
    ["3", "사람의 주요 내분비샘과 위치", [
      "**시상하부** — 뇌의 아래쪽(뇌하수체 바로 위) / **뇌하수체** — 시상하부 아래에 매달림(전엽·후엽) / **송과샘** — 뇌의 가운데 깊은 곳",
      "**갑상샘** — 목 앞쪽, 후두 아래 / **부갑상샘** — 갑상샘 뒷면 / **가슴샘(흉선)** — 가슴 위쪽, 심장 앞",
      "**부신** — 양쪽 콩팥 위(겉질과 속질) / **이자(랑게르한스섬)** — 위 뒤쪽, 작은창자 근처 / **생식샘** — 정소(음낭), 난소(골반강)",
      "그 밖에 호르몬을 만드는 기관: 심장(심방나트륨이뇨펩타이드), 콩팥(에리트로포이에틴), 소화관, 지방세포(렙틴).",
    ]],
    ["4", "시상하부-뇌하수체 복합체의 구조와 기능, 방출호르몬, 뇌하수체 전엽 호르몬", [
      "**구조**: 뇌하수체는 자루로 시상하부에 매달려 있다. **후엽**은 사실상 시상하부의 연장으로, 시상하부 신경분비세포의 축삭 말단이 모여 있다. **전엽**은 내분비 세포로 이루어진 샘 조직이고, 시상하부와 특수한 모세혈관망(문맥계)으로 연결된다.",
      "**후엽**: 시상하부 신경분비세포가 만든 **ADH**(콩팥의 물 재흡수 촉진)와 **옥시토신**(자궁 수축, 젖 분비)을 저장했다가 혈액으로 방출한다.",
      "**방출호르몬의 조절**: 시상하부 신경분비세포가 **방출호르몬**과 **억제호르몬**을 시상하부의 모세혈관으로 분비하면, 이 혈관이 뇌하수체 전엽의 모세혈관망으로 바로 이어져 전엽 세포의 호르몬 분비를 촉진하거나 억제한다.",
      "**전엽 호르몬과 기능**: FSH·LH — 생식샘을 자극해 생식세포 생성과 성호르몬 분비(LH는 배란 유발) / TSH — 갑상샘의 티록신 분비 촉진 / ACTH — 부신겉질의 당질코르티코이드 분비 촉진 / 프로락틴 — 젖 생산 촉진 / 생장호르몬 — 뼈·근육 등 몸의 생장과 단백질 합성 촉진.",
    ]],
    ["5", "이자 호르몬이 함께 혈당을 조절하는 방식", [
      "이자의 **랑게르한스섬**에서 **인슐린**(β세포)과 **글루카곤**(α세포)을 분비하며, 두 호르몬은 서로 반대로 작용(길항 작용)한다.",
      "식사 뒤 혈당이 높아지면 → 인슐린 분비 → 근육·지방세포 등이 포도당을 흡수하고, 간이 포도당을 글리코겐으로 저장 → 혈당 감소.",
      "혈당이 낮아지면 → 글루카곤 분비 → 간이 글리코겐을 분해해 포도당을 혈액으로 내보냄 → 혈당 증가.",
      "각 호르몬의 효과가 그 호르몬의 분비 자극을 없애므로 **음성피드백**이고, 그래서 혈당이 좁은 범위에서 유지된다(인슐린 쇼크가 정상적인 몸에서 일어나지 않는 이유).",
    ]],
    ["6", "부신겉질과 부신속질의 비교", [
      "**위치**: 부신겉질은 부신의 바깥층, 부신속질은 안쪽 중심부.",
      "**부신겉질**: 스테로이드 호르몬 — 당질코르티코이드(코르티솔: 혈당 상승, 스트레스 대응, 면역 억제; 간·근육 등 여러 세포), 무기질코르티코이드(알도스테론: 콩팥의 Na⁺ 재흡수 → 염분·물 균형, 혈압), 소량의 테스토스테론. 분비는 주로 뇌하수체의 ACTH가 조절한다.",
      "**부신속질**: 아미노산 유도체 호르몬 — 에피네프린과 노르에피네프린. 교감신경의 자극으로 분비되며, 심장(박동 증가), 혈관, 간(글리코겐 분해 → 혈당 상승), 기도 등에 작용해 몸을 응급 상황(투쟁-도피 반응)에 대비시킨다.",
    ]],
  ]],
  ["Applying the Concepts (응용)", [
    ["1", "올챙이와 티록신 실험의 예측", [
      "**티록신을 넣은 수조**: 변태가 정상보다 **빨리** 일어나, 작은 개구리가 일찍 나온다.",
      "**티오우라실을 넣은 수조**: 티록신이 파괴되어 변태가 **일어나지 않거나 크게 늦어지고**, 올챙이 상태로 계속 자란다.",
      "**아무것도 넣지 않은 수조(대조군)**: 정상적인 시기에 변태한다. → 갑상샘 호르몬(티록신)이 양서류의 변태를 일으킨다는 것을 보여 준다.",
    ]],
    ["2", "새가 봄에 알을 낳는 이유와 양계장의 밤 조명", [
      "**가설**: 봄에 낮이 길어지면(광주기 증가) 이를 감지한 시상하부가 방출호르몬을 더 분비하고 → 뇌하수체 전엽의 FSH·LH 분비가 늘어 → 난소가 발달하고 에스트로겐이 분비되어 산란이 일어난다. (밤이 짧아지면 송과샘의 멜라토닌 분비가 줄어드는 것도 이 신호에 관여한다.)",
      "**양계장의 조명**: 밤에도 불을 켜 두면 닭이 1년 내내 ‘낮이 긴 봄’으로 느껴, 생식 호르몬 분비가 유지되고 알을 계속 낳는다.",
    ]],
  ]],
];

function runs(str) {
  return str.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((p) => (p.startsWith("**") ? new TextRun({ text: p.slice(2, -2), bold: true }) : new TextRun(p)));
}

const body = [
  new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("38장 복습문제 풀이")] }),
  new Paragraph({ spacing: { after: 240 }, children: [new TextRun({ text: "Chapter 38 Chemical Control of the Animal Body: The Endocrine System — Chapter Review (교재 pp. 731–732)", color: SLATE, size: 20 })] }),
];
for (const [title, items] of SECTIONS) {
  body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(title)] }));
  for (const [n, q, lines] of items) {
    if (q) {
      body.push(new Paragraph({ keepNext: true, spacing: { before: 160, after: 60 }, children: [new TextRun({ text: n + ".  ", bold: true, color: TEAL }), new TextRun({ text: q, bold: true, color: NAVY })] }));
      for (const l of lines) body.push(new Paragraph({ indent: { left: 360 }, children: runs(l) }));
    } else {
      // fill-in-the-blank: the answers follow the number on the same line
      body.push(new Paragraph({ spacing: { before: 160 }, indent: { left: 360, hanging: 360 }, children: [new TextRun({ text: n + ".  ", bold: true, color: TEAL }), ...runs(lines[0])] }));
      for (const l of lines.slice(1)) body.push(new Paragraph({ indent: { left: 360 }, children: runs(l) }));
    }
  }
}

const doc = new Document({
  title: "38장 복습문제 풀이",
  styles: {
    default: {
      document: { run: { font: FONT, size: 21, language: { value: "en-US", eastAsia: "ko-KR" } }, paragraph: { spacing: { line: 320, after: 80 } } },
      title: { run: { font: FONT, size: 34, bold: true, color: NAVY }, paragraph: { spacing: { after: 60 } } },
      heading1: { run: { font: FONT, size: 26, bold: true, color: NAVY }, paragraph: { spacing: { before: 280, after: 80 }, keepNext: true } },
    },
  },
  sections: [{
    properties: { page: { margin: { top: 1134, bottom: 1134, left: 1247, right: 1247 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT, " / ", PageNumber.TOTAL_PAGES], size: 16, color: SLATE })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("wrote", OUT); });
