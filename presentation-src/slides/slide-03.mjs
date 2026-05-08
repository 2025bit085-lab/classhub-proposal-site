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

export async function slide03(presentation) {
  const slide = presentation.slides.add();
  slide.background.fill = "#FFFFFF";
  slide.shapes.add({
    geometry: "rect",
    position: { left: 40, top: 40, width: 1200, height: 640 },
    fill: "#FFFFFF",
    line: { width: 1, fill: "#CFCFCF" },
  });

  box(slide, "Our Solution", { left: 90, top: 90, width: 260, height: 36 }, {
    typeface: "Times New Roman",
    fontSize: 28,
    bold: true,
  });
  box(slide, "ClassHub is a web-based application where authorized users can post assignments, announcements, and deadlines while students can track them in real time.", {
    left: 90,
    top: 170,
    width: 1040,
    height: 130,
  }, {
    fontSize: 24,
  });

  box(slide, "Main Goal", { left: 90, top: 350, width: 200, height: 34 }, {
    typeface: "Times New Roman",
    fontSize: 26,
    bold: true,
  });
  box(slide, "To develop a centralized web platform that helps students manage academic tasks and announcements.", {
    left: 90,
    top: 410,
    width: 980,
    height: 80,
  }, {
    fontSize: 23,
  });

  return slide;
}
