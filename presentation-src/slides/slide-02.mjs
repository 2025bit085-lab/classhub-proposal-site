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

export async function slide02(presentation) {
  const slide = presentation.slides.add();
  slide.background.fill = "#FFFFFF";
  slide.shapes.add({
    geometry: "rect",
    position: { left: 40, top: 40, width: 1200, height: 640 },
    fill: "#FFFFFF",
    line: { width: 1, fill: "#CFCFCF" },
  });

  box(slide, "The Problem", { left: 90, top: 90, width: 250, height: 36 }, {
    typeface: "Times New Roman",
    fontSize: 28,
    bold: true,
  });

  const items = [
    "Students miss assignments because information is scattered.",
    "Announcements are often shared through informal channels.",
    "There is no dedicated system for tracking academic tasks properly.",
  ];

  items.forEach((item, index) => {
    box(slide, `- ${item}`, { left: 100, top: 180 + index * 85, width: 1000, height: 42 }, {
      fontSize: 23,
    });
  });

  return slide;
}
