function box(slide, text, position, options = {}) {
  const shape = slide.shapes.add({
    geometry: "rect",
    position,
    fill: options.fill ?? "#FFFFFF",
    line: options.line ?? { width: 0, fill: "#FFFFFF" },
  });
  shape.text = text;
  shape.text.typeface = options.typeface ?? "Arial";
  shape.text.fontSize = options.fontSize ?? 22;
  shape.text.bold = options.bold ?? false;
  shape.text.color = options.color ?? "#000000";
  shape.text.insets = options.insets ?? { left: 0, right: 0, top: 0, bottom: 0 };
  return shape;
}

export async function slide01(presentation) {
  const slide = presentation.slides.add();
  slide.background.fill = "#FFFFFF";

  slide.shapes.add({
    geometry: "rect",
    position: { left: 40, top: 40, width: 1200, height: 640 },
    fill: "#FFFFFF",
    line: { width: 1, fill: "#CFCFCF" },
  });

  box(slide, "ClassHub", { left: 90, top: 110, width: 400, height: 40 }, {
    typeface: "Times New Roman",
    fontSize: 30,
    bold: true,
  });
  box(slide, "Stay ahead of time", { left: 90, top: 170, width: 420, height: 30 }, {
    fontSize: 22,
  });
  box(slide, "System Proposal Presentation", { left: 90, top: 235, width: 500, height: 30 }, {
    fontSize: 22,
  });
  box(slide, "Group: Syndicate", { left: 90, top: 305, width: 280, height: 30 }, {
    fontSize: 22,
  });
  box(slide, "Course work presentation", { left: 90, top: 575, width: 320, height: 24 }, {
    fontSize: 18,
  });

  return slide;
}
