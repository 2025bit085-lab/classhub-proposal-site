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

export async function slide04(presentation) {
  const slide = presentation.slides.add();
  slide.background.fill = "#FFFFFF";
  slide.shapes.add({
    geometry: "rect",
    position: { left: 40, top: 40, width: 1200, height: 640 },
    fill: "#FFFFFF",
    line: { width: 1, fill: "#CFCFCF" },
  });

  box(slide, "Users And Features", { left: 90, top: 90, width: 360, height: 36 }, {
    typeface: "Times New Roman",
    fontSize: 28,
    bold: true,
  });

  box(slide, "Users:", { left: 90, top: 165, width: 120, height: 30 }, {
    typeface: "Times New Roman",
    fontSize: 24,
    bold: true,
  });
  box(slide, "- University students\n- Class representatives\n- Academic groups or cohorts", {
    left: 110,
    top: 210,
    width: 430,
    height: 140,
  }, {
    fontSize: 22,
  });

  box(slide, "Main Features:", { left: 650, top: 165, width: 180, height: 30 }, {
    typeface: "Times New Roman",
    fontSize: 24,
    bold: true,
  });
  box(slide, "- Login system\n- Role-based access\n- Task management\n- Dashboard\n- Calendar view\n- Search and filter\n- Email notifications", {
    left: 670,
    top: 210,
    width: 410,
    height: 250,
  }, {
    fontSize: 21,
  });

  return slide;
}
