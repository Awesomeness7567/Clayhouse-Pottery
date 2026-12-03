import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const workspaceDir = "C:/Users/avavj/Clayhouse Pottery";
const buildDir = path.join(workspaceDir, ".clayhouse-build");
const outputDir = path.join(workspaceDir, "output");
const finalPptx = path.join(outputDir, "clayhouse_pottery_contributions.pptx");
const visualPath = "C:/Users/avavj/.codex/generated_images/01a23dcb-b113-78d1-90f4-da4b0fc55839/exec-a2d17b25-7cda-48ac-8dd3-417727eabfb6.png";

async function writeBlob(filePath, blob) {
  await fs.writeFile(filePath, new Uint8Array(await blob.arrayBuffer()));
}

function textbox(slide, text, position, style = {}, name) {
  const box = slide.shapes.add({
    geometry: "textbox",
    ...(name ? { name } : {}),
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  box.text = text;
  box.text.style = { fontFamily: "Arial", ...style };
  return box;
}

function rect(slide, position, fill, radius = "rounded-xl", lineFill = "none") {
  return slide.shapes.add({
    geometry: radius === "none" ? "rect" : "roundRect",
    position,
    fill,
    line: { style: "solid", fill: lineFill, width: lineFill === "none" ? 0 : 1 },
    ...(radius === "none" ? {} : { borderRadius: radius }),
  });
}

async function main() {
  await fs.mkdir(buildDir, { recursive: true });
  await fs.mkdir(outputDir, { recursive: true });
  const presentation = Presentation.create({ slideSize: { width: 1280, height: 720 } });
  const imageBytes = await fs.readFile(visualPath);

  const clay = "#C65A3C";
  const cream = "#F7EFE3";
  const sage = "#8EA985";
  const sky = "#A7C8E6";
  const ink = "#4B2D21";
  const muted = "#78685E";

  // Slide 1
  const s1 = presentation.slides.add();
  s1.background.fill = cream;
  rect(s1, { left: 0, top: 0, width: 22, height: 720 }, clay, "none");
  textbox(s1, "MY CONTRIBUTIONS", { left: 72, top: 62, width: 260, height: 24 }, { fontSize: "12pt", bold: true, color: clay, letterSpacing: 1.2 }, "Kicker");
  textbox(s1, "Rebranding Artistic Industries as Clayhouse Pottery", { left: 72, top: 112, width: 500, height: 145 }, { fontSize: "30pt", bold: true, color: ink }, "Title");
  textbox(s1, "I reshaped the website around a warmer identity, clearer paths, and a family-friendly studio experience.", { left: 72, top: 286, width: 450, height: 90 }, { fontSize: "18pt", color: muted }, "Subtitle");
  rect(s1, { left: 72, top: 432, width: 470, height: 118 }, "#F0DECC");
  textbox(s1, "The visual shift", { left: 96, top: 456, width: 180, height: 24 }, { fontSize: "14pt", bold: true, color: ink });
  textbox(s1, "From a general arts presence to a welcoming pottery studio with a recognizable name, logo, and palette.", { left: 96, top: 490, width: 400, height: 48 }, { fontSize: "13pt", color: ink });
  rect(s1, { left: 610, top: 66, width: 594, height: 586 }, "#FFFFFF", "rounded-2xl", "#E7D8C9");
  s1.images.add({ blob: imageBytes.buffer.slice(imageBytes.byteOffset, imageBytes.byteOffset + imageBytes.byteLength), contentType: "image/png", alt: "Clayhouse Pottery brand and website mockup illustration", fit: "cover", position: { left: 628, top: 84, width: 558, height: 550 }, geometry: "roundRect", borderRadius: "rounded-xl" });
  textbox(s1, "Clayhouse Pottery brand direction", { left: 72, top: 638, width: 440, height: 22 }, { fontSize: "10.5pt", color: muted, italic: true });
  s1.speakerNotes.text = "Notes\n• Explain that the contribution was a full brand and website repositioning, not only a name change.\n• Point to the logo, palette, and family-oriented site modules in the illustration.\n\nSources\n• Generated concept illustration created for this presentation.";

  // Slide 2
  const s2 = presentation.slides.add();
  s2.background.fill = "#FFFDF9";
  textbox(s2, "THE WEBSITE EXPERIENCE", { left: 72, top: 56, width: 300, height: 24 }, { fontSize: "12pt", bold: true, color: sage, letterSpacing: 1.2 }, "Kicker");
  textbox(s2, "I made the new brand easier for families to understand and use", { left: 72, top: 100, width: 830, height: 66 }, { fontSize: "28pt", bold: true, color: ink }, "Title");
  textbox(s2, "The redesign connects the brand system to the moments that matter before a studio visit.", { left: 72, top: 182, width: 740, height: 42 }, { fontSize: "16pt", color: muted }, "Subtitle");

  // Left panel
  rect(s2, { left: 72, top: 270, width: 536, height: 300 }, "#F7EFE3", "rounded-xl");
  rect(s2, { left: 100, top: 302, width: 58, height: 58 }, clay, "rounded-xl");
  textbox(s2, "✦", { left: 116, top: 312, width: 28, height: 30 }, { fontSize: "22pt", bold: true, color: "#FFFFFF" });
  textbox(s2, "Brand system", { left: 182, top: 306, width: 300, height: 30 }, { fontSize: "18pt", bold: true, color: ink });
  textbox(s2, "• Introduced the Clayhouse Pottery name and pottery mark\n• Built a warm palette: terracotta, cream, sage, and blue\n• Used friendly type and rounded forms to make the studio feel approachable", { left: 100, top: 388, width: 450, height: 128 }, { fontSize: "15pt", color: ink });

  // Right panel
  rect(s2, { left: 636, top: 270, width: 572, height: 300 }, "#EAF2F7", "rounded-xl");
  rect(s2, { left: 664, top: 302, width: 58, height: 58 }, sky, "rounded-xl");
  textbox(s2, "♡", { left: 678, top: 310, width: 32, height: 32 }, { fontSize: "24pt", bold: true, color: ink });
  textbox(s2, "Family-friendly flow", { left: 746, top: 306, width: 340, height: 30 }, { fontSize: "18pt", bold: true, color: ink });
  textbox(s2, "• Put Family Classes and Make & Take where visitors can find them quickly\n• Added clear Studio Hours and Contact paths\n• Framed the visit as an easy, hands-on activity for first-time makers", { left: 664, top: 388, width: 488, height: 128 }, { fontSize: "15pt", color: ink });

  rect(s2, { left: 72, top: 612, width: 1136, height: 56 }, ink, "rounded-lg");
  textbox(s2, "Outcome  |  A clearer invitation to visit, make, and return", { left: 98, top: 628, width: 800, height: 24 }, { fontSize: "16pt", bold: true, color: "#FFFFFF" });
  textbox(s2, "02", { left: 1144, top: 628, width: 44, height: 24 }, { fontSize: "14pt", bold: true, color: "#FFFFFF", align: "right" });
  s2.speakerNotes.text = "Notes\n• Emphasize that the contribution connected visual identity with practical navigation.\n• Close by describing the outcome as a more welcoming first step for families and beginners.\n\nSources\n• Project contribution summary supplied by the presenter.";

  for (const [i, slide] of presentation.slides.items.entries()) {
    const png = await presentation.export({ slide, format: "png", scale: 1 });
    await writeBlob(path.join(buildDir, `slide-${String(i + 1).padStart(2, "0")}.png`), png);
  }
  const pptx = await PresentationFile.exportPptx(presentation);
  await pptx.save(path.join(buildDir, "candidate.pptx"));
  console.log(JSON.stringify({ candidate: path.join(buildDir, "candidate.pptx"), slides: presentation.slides.items.length }));
}

main().catch((error) => { console.error(error); process.exitCode = 1; });
