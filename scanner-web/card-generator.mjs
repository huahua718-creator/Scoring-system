// 共用 OMR 精簡答案卡座標規格與高清繪製引擎（與 index.html OpenCV 讀卡座標 100% 同步）
const CHOICES = ["A", "B", "C", "D", "E"];

export const COMPACT_PROFILES = {
  compact10: {
    id: "compact10",
    label: "10 題極簡橫卡",
    warpW: 840,
    warpH: 320,
    maxQ: 10,
    perCol: 5,
    hasGradeClass: false,
    bubbleRx: 0.0145,
    bubbleRy: 0.029,
    // 左側座號區（十位 0-5 橫排、個位 0-9 分兩列橫排）
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.085 + i * 0.044, y: 0.34 })),
    seatOnes: [
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i), x: 0.085 + i * 0.044, y: 0.60 })),
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i + 5), x: 0.085 + i * 0.044, y: 0.78 }))
    ],
    // 右側作答區（左欄 1-5 題、右欄 6-10 題）
    questionsStartY: 0.24,
    questionsStepY: 0.155,
    leftChoicesX: [0.420, 0.470, 0.520, 0.570, 0.620],
    rightChoicesX: [0.735, 0.785, 0.835, 0.885, 0.935]
  },
  compact20: {
    id: "compact20",
    label: "20 題精簡橫卡",
    warpW: 840,
    warpH: 460,
    maxQ: 20,
    perCol: 10,
    hasGradeClass: false,
    bubbleRx: 0.014,
    bubbleRy: 0.020,
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.085 + i * 0.044, y: 0.30 })),
    seatOnes: [
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i), x: 0.085 + i * 0.044, y: 0.52 })),
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i + 5), x: 0.085 + i * 0.044, y: 0.66 }))
    ],
    questionsStartY: 0.16,
    questionsStepY: 0.083,
    leftChoicesX: [0.420, 0.470, 0.520, 0.570, 0.620],
    rightChoicesX: [0.735, 0.785, 0.835, 0.885, 0.935]
  }
};

export function pickCardProfileId(questionCount) {
  const n = Math.max(1, Number(questionCount) || 10);
  if (n <= 10) return "compact10";
  if (n <= 20) return "compact20";
  return "standard40";
}

function drawOvalBubble(ctx, cx, cy, rx, ry, label) {
  ctx.save();
  ctx.strokeStyle = "#94a3b8";
  ctx.lineWidth = Math.max(1.2, rx * 0.09);
  ctx.beginPath();
  ctx.ellipse(cx, cy, rx, ry, 0, 0, Math.PI * 2);
  ctx.stroke();

  ctx.fillStyle = "#94a3b8";
  ctx.font = `500 ${Math.round(ry * 1.18)}px "Microsoft JhengHei", Arial, sans-serif`;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(label, cx, cy + 0.5);
  ctx.restore();
}

/**
 * 繪製依題數動態精簡的 OMR 答案卡（高解析度 PNG Data URL，防 Word/PDF 跑版）
 * 定位四黑塊中心點即為 Warp (0,0), (1,0), (0,1), (1,1)，與 OpenCV 100% 精準對齊
 */
export function renderDynamicAnswerCard(questionCount, examTitle = "") {
  const count = Math.max(1, Math.min(40, Number(questionCount) || 10));
  const profileId = pickCardProfileId(count);
  const profile = COMPACT_PROFILES[profileId];

  // 若為 21-40 題，使用標準 v4.0 40 題卡座標系繪製
  const isStandard40 = !profile;
  const warpW = isStandard40 ? 600 : profile.warpW;
  const warpH = isStandard40 ? 850 : profile.warpH;
  const scale = 2.2; // 高清列印（約 260-300 DPI）
  const pad = Math.round(28 * scale); // 四周留白，包住四角定位黑塊防沾黏
  const markerHalf = Math.round(13 * scale);

  const canvas = document.createElement("canvas");
  canvas.width = Math.round(warpW * scale) + pad * 2;
  canvas.height = Math.round(warpH * scale) + pad * 2;
  const ctx = canvas.getContext("2d");

  // 純白底
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  const px = nx => pad + nx * warpW * scale;
  const py = ny => pad + ny * warpH * scale;

  // 四角實心黑色定位方塊（中心精準在 (0,0), (1,0), (0,1), (1,1)）
  ctx.fillStyle = "#000000";
  [
    [px(0), py(0)],
    [px(1), py(0)],
    [px(0), py(1)],
    [px(1), py(1)]
  ].forEach(([mx, my]) => {
    ctx.fillRect(mx - markerHalf, my - markerHalf, markerHalf * 2, markerHalf * 2);
  });

  if (!isStandard40) {
    const rx = profile.bubbleRx * warpW * scale;
    const ry = profile.bubbleRy * warpH * scale;

    // 頂部標題列（僅在左側上方空白處，絕不干擾定位方塊與泡泡）
    ctx.fillStyle = "#0f172a";
    ctx.font = `800 ${Math.round(14 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.textAlign = "left";
    ctx.textBaseline = "middle";
    const shortTitle = String(examTitle || "答案卡").slice(0, 18);
    ctx.fillText(`⚡ ${shortTitle}（${count} 題卡）`, px(0.055), py(0.095));

    // 左側座號區標籤與框線
    ctx.strokeStyle = "#cbd5e1";
    ctx.lineWidth = 1.4 * scale;
    ctx.strokeRect(px(0.042), py(0.18), px(0.325) - px(0.042), py(0.92) - py(0.18));

    ctx.fillStyle = "#1e293b";
    ctx.font = `700 ${Math.round(11.5 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.textAlign = "left";
    ctx.fillText("座號十位 (0~5)", px(0.06), py(0.24));
    ctx.fillText("座號個位 (0~9)", px(0.06), py(0.47));
    ctx.fillStyle = "#475569";
    ctx.font = `600 ${Math.round(10 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.fillText("姓名：____________", px(0.06), py(0.875));

    profile.seatTens.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
    profile.seatOnes.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));

    // 右側作答區外框與中隔線
    ctx.strokeStyle = "#cbd5e1";
    ctx.lineWidth = 1.4 * scale;
    ctx.strokeRect(px(0.355), py(0.055), px(0.975) - px(0.355), py(0.945) - py(0.055));
    if (count > profile.perCol) {
      ctx.beginPath();
      ctx.moveTo(px(0.668), py(0.08));
      ctx.lineTo(px(0.668), py(0.92));
      ctx.stroke();
    }

    // 繪製實際題數 1..count
    for (let q = 1; q <= count; q++) {
      const isLeft = q <= profile.perCol;
      const rowIdx = isLeft ? (q - 1) : (q - profile.perCol - 1);
      const ny = profile.questionsStartY + rowIdx * profile.questionsStepY;
      const xs = isLeft ? profile.leftChoicesX : profile.rightChoicesX;
      const numX = isLeft ? 0.382 : 0.697;

      ctx.fillStyle = "#0f172a";
      ctx.font = `800 ${Math.round(12 * scale)}px Arial, sans-serif`;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      ctx.fillText(`${q}.`, px(numX), py(ny));

      CHOICES.forEach((letter, idx) => {
        drawOvalBubble(ctx, px(xs[idx]), py(ny), rx, ry, letter);
      });
    }

    return {
      profileId,
      label: `${count} 題精簡卡`,
      widthMm: 170,
      heightMm: Math.round((170 * canvas.height) / canvas.width),
      dataUrl: canvas.toDataURL("image/png")
    };
  }

  // 21-40 題：繪製與 v4.0 標準 40 題卡 100% 相同座標的精簡題數版（只畫 1..count）
  const std = {
    bubbleRx: 0.017,
    bubbleRy: 0.0085,
    grade: [
      { val: "1", x: 0.178, y: 0.088 }, { val: "2", x: 0.228, y: 0.088 }, { val: "3", x: 0.278, y: 0.088 },
      { val: "7", x: 0.352, y: 0.088 }, { val: "8", x: 0.402, y: 0.088 }, { val: "9", x: 0.452, y: 0.088 }
    ],
    classNo: [
      ...Array.from({ length: 8 }, (_, i) => ({ val: String(i + 1).padStart(2, "0"), x: 0.178 + i * 0.050, y: 0.123 })),
      ...Array.from({ length: 8 }, (_, i) => ({ val: String(i + 9).padStart(2, "0"), x: 0.178 + i * 0.050, y: 0.151 }))
    ],
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.178 + i * 0.050, y: 0.186 })),
    seatOnes: Array.from({ length: 10 }, (_, i) => ({ val: String(i), x: 0.178 + i * 0.050, y: 0.221 })),
    questionsStartY: 0.309,
    questionsStepY: 0.03226,
    leftChoicesX: [0.120, 0.205, 0.290, 0.375, 0.460],
    rightChoicesX: [0.620, 0.705, 0.790, 0.875, 0.960]
  };
  const rx = std.bubbleRx * warpW * scale;
  const ry = std.bubbleRy * warpH * scale;

  ctx.fillStyle = "#0f172a";
  ctx.font = `800 ${Math.round(14 * scale)}px "Microsoft JhengHei", sans-serif`;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(`${String(examTitle || "答案卡").slice(0, 22)}（共 ${count} 題）`, px(0.5), py(0.035));

  ctx.font = `700 ${Math.round(10.5 * scale)}px "Microsoft JhengHei", sans-serif`;
  ctx.textAlign = "right";
  ctx.fillText("年級", px(0.13), py(0.088));
  ctx.fillText("班級", px(0.13), py(0.137));
  ctx.fillText("座號十位", px(0.13), py(0.186));
  ctx.fillText("座號個位", px(0.13), py(0.221));

  std.grade.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
  std.classNo.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
  std.seatTens.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
  std.seatOnes.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));

  for (let q = 1; q <= count; q++) {
    const isLeft = q <= 20;
    const rowIdx = isLeft ? (q - 1) : (q - 21);
    const ny = std.questionsStartY + rowIdx * std.questionsStepY;
    const xs = isLeft ? std.leftChoicesX : std.rightChoicesX;
    const numX = isLeft ? 0.082 : 0.582;

    ctx.fillStyle = "#0f172a";
    ctx.font = `800 ${Math.round(11 * scale)}px Arial, sans-serif`;
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";
    ctx.fillText(`${q}.`, px(numX), py(ny));
    CHOICES.forEach((letter, idx) => drawOvalBubble(ctx, px(xs[idx]), py(ny), rx, ry, letter));
  }

  return {
    profileId: "standard40",
    label: `${count} 題標準卡`,
    widthMm: 102,
    heightMm: Math.round((102 * canvas.height) / canvas.width),
    dataUrl: canvas.toDataURL("image/png")
  };
}
