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

export async function slide05(presentation) {
  const slide = presentation.slides.add();
  slide.background.fill = "#FFFFFF";
  slide.shapes.add({
    geometry: "rect",
    position: { left: 40, top: 40, width: 1200, height: 640 },
    fill: "#FFFFFF",
    line: { width: 1, fill: "#CFCFCF" },
  });

  box(slide, "Importance And Expected Outcome", { left: 90, top: 90, width: 520, height: 36 }, {
    typeface: "Times New Roman",
    fontSize: 28,
    bold: true,
  });

  box(slide, "Why it matters:", { left: 90, top: 170, width: 180, height: 30 }, {
    typeface: "Times New Roman",
    fontSize: 24,
    bold: true,
  });
  box(slide, "ClassHub improves academic organization, reduces missed deadlines, and improves communication between students and class representatives.", {
    left: 90,
    top: 220,
    width: 1000,
    height: 120,
  }, {
    fontSize: 23,
  });

  box(slide, "Expected outcome:", { left: 90, top: 390, width: 210, height: 30 }, {
    typeface: "Times New Roman",
    fontSize: 24,
    bold: true,
  });
  box(slide, "A functional and responsive web application that helps students track assignments and announcements more easily.", {
    left: 90,
    top: 440,
    width: 980,
    height: 90,
  }, {
    fontSize: 23,
  });

  return slide;
}
