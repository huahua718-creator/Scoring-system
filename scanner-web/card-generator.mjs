// 共用 OMR 橫式精簡答案卡座標規格與高清繪製引擎（與 index.html OpenCV 讀卡座標 100% 同步）
// 3 種橫式卡型寬高比明確區隔：compact10 (2.72) / compact20 (2.06) / compact40 (1.65)，舊版直式 standard40 (0.71)
const CHOICES = ["A", "B", "C", "D", "E"];

export const COMPACT_PROFILES = {
  compact10: {
    id: "compact10",
    label: "10 題極簡橫卡",
    warpW: 870,
    warpH: 320, // aspect = 2.719
    widthMm: 170,
    maxQ: 10,
    perCol: 5,
    cols: 2,
    hasGradeClass: false,
    bubbleRx: 0.014,
    bubbleRy: 0.029,
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.082 + i * 0.043, y: 0.34 })),
    seatOnes: [
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i), x: 0.082 + i * 0.043, y: 0.60 })),
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i + 5), x: 0.082 + i * 0.043, y: 0.78 }))
    ],
    questionsStartY: 0.24,
    questionsStepY: 0.155,
    colChoicesX: [
      [0.420, 0.470, 0.520, 0.570, 0.620],
      [0.735, 0.785, 0.835, 0.885, 0.935]
    ],
    colNumX: [0.382, 0.697]
  },
  compact20: {
    id: "compact20",
    label: "20 題精簡橫卡",
    warpW: 906,
    warpH: 440, // aspect = 2.059
    widthMm: 170,
    maxQ: 20,
    perCol: 10,
    cols: 2,
    hasGradeClass: false,
    bubbleRx: 0.0135,
    bubbleRy: 0.020,
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.082 + i * 0.043, y: 0.30 })),
    seatOnes: [
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i), x: 0.082 + i * 0.043, y: 0.52 })),
      ...Array.from({ length: 5 }, (_, i) => ({ val: String(i + 5), x: 0.082 + i * 0.043, y: 0.66 }))
    ],
    questionsStartY: 0.155,
    questionsStepY: 0.084,
    colChoicesX: [
      [0.420, 0.470, 0.520, 0.570, 0.620],
      [0.735, 0.785, 0.835, 0.885, 0.935]
    ],
    colNumX: [0.382, 0.697]
  },
  compact40: {
    id: "compact40",
    label: "40 題橫式 4 欄卡",
    warpW: 990,
    warpH: 600, // aspect = 1.650 (固定列印寬 170mm × 高約 103mm，省空間橫式！)
    widthMm: 170,
    maxQ: 40,
    perCol: 10,
    cols: 4,
    hasGradeClass: false,
    bubbleRx: 0.0115,
    bubbleRy: 0.0165,
    // 頂部橫向座號區（左：十位 0-5，中：個位 0-9，右：姓名欄）
    seatTens: Array.from({ length: 6 }, (_, i) => ({ val: String(i), x: 0.120 + i * 0.032, y: 0.105 })),
    seatOnes: Array.from({ length: 10 }, (_, i) => ({ val: String(i), x: 0.395 + i * 0.032, y: 0.105 })),
    // 下方 4 欄作答區（每欄 10 題：1-10｜11-20｜21-30｜31-40）
    questionsStartY: 0.225,
    questionsStepY: 0.075,
    colChoicesX: [
      [0.095, 0.130, 0.165, 0.200, 0.235],
      [0.335, 0.370, 0.405, 0.440, 0.475],
      [0.575, 0.610, 0.645, 0.680, 0.715],
      [0.815, 0.850, 0.885, 0.920, 0.955]
    ],
    colNumX: [0.068, 0.308, 0.548, 0.788]
  }
};

export function pickCardProfileId(questionCount) {
  const n = Math.max(1, Number(questionCount) || 10);
  if (n <= 10) return "compact10";
  if (n <= 20) return "compact20";
  return "compact40";
}

function drawOvalBubble(ctx, cx, cy, rx, ry, label) {
  ctx.save();
  ctx.strokeStyle = "#334155";
  ctx.lineWidth = Math.max(1.8, rx * 0.115);
  ctx.beginPath();
  ctx.ellipse(cx, cy, rx, ry, 0, 0, Math.PI * 2);
  ctx.stroke();

  ctx.fillStyle = "#475569";
  ctx.font = `600 ${Math.round(ry * 1.18)}px "Microsoft JhengHei", Arial, sans-serif`;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(label, cx, cy + 0.5);
  ctx.restore();
}

/**
 * 繪製依題數與排版模式自動配對的固定實體尺寸 OMR 答案卡（高清 PNG，防跑版）
 * - orientation === "horizontal"（單欄考卷）：橫式精簡卡（寬 170mm）
 * - orientation === "vertical"（雙欄考卷）：直式窄卡（寬 78mm × 高 111mm，與 v4.0 標準直式座標 100% 相容，完美貼合雙欄單欄寬度不被吃掉）
 */
export function renderDynamicAnswerCard(questionCount, examTitle = "", orientation = "horizontal") {
  const count = Math.max(1, Math.min(40, Number(questionCount) || 10));

  // 雙欄考卷專用：直式窄卡（78mm × 111mm，採用 standard40 座標系，OpenCV 自動辨識且只畫實際題數）
  if (orientation === "vertical") {
    const warpW = 600, warpH = 850, scale = 3.0;
    const pad = Math.round(28 * scale);
    const markerHalf = Math.round(13 * scale);
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(warpW * scale) + pad * 2;
    canvas.height = Math.round(warpH * scale) + pad * 2;
    const ctx = canvas.getContext("2d");

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const px = nx => pad + nx * warpW * scale;
    const py = ny => pad + ny * warpH * scale;

    ctx.fillStyle = "#000000";
    [[px(0), py(0)], [px(1), py(0)], [px(0), py(1)], [px(1), py(1)]].forEach(([mx, my]) => {
      ctx.fillRect(mx - markerHalf, my - markerHalf, markerHalf * 2, markerHalf * 2);
    });

    const std = {
      bubbleRx: 0.017,
      bubbleRy: 0.0085,
      grade: [
        { val: "1", x: 0.178, y: 0.088 }, { val: "2", x: 0.228, y: 0.088 }, { val: "3", x: 0.278, y: 0.088 },
        { val: "7", x: 0.352, y: 0.088 }, { val: "8", x: 0.402, y: 0.088 }, { val: "9", x: 0.452, y: 0.088 }
      ],
      classNo: [
        ...Array.from({ length: 8 }, (_, i) => ({ val: String(i + 1), x: 0.178 + i * 0.050, y: 0.123 })),
        ...Array.from({ length: 8 }, (_, i) => ({ val: String(i + 9), x: 0.178 + i * 0.050, y: 0.151 }))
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
    ctx.fillText(`${String(examTitle || "答案卡").slice(0, 18)}（${count} 題）`, px(0.5), py(0.036));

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

    // 基本資料區與作答區分隔線（避開所有圓圈 ROI）
    ctx.strokeStyle = "#334155";
    ctx.lineWidth = 1.4 * scale;
    ctx.beginPath();
    ctx.moveTo(px(0.030), py(0.258));
    ctx.lineTo(px(0.975), py(0.258));
    ctx.stroke();
    if (count > 20) {
      ctx.strokeStyle = "#475569";
      ctx.lineWidth = 1.2 * scale;
      ctx.beginPath();
      ctx.moveTo(px(0.500), py(0.270));
      ctx.lineTo(px(0.500), py(0.960));
      ctx.stroke();
    }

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

    const widthMm = 78;
    return {
      profileId: "standard40",
      label: `${count} 題直式卡（雙欄專用）`,
      widthMm,
      heightMm: Math.round((widthMm * canvas.height) / canvas.width),
      dataUrl: canvas.toDataURL("image/png")
    };
  }

  const profileId = pickCardProfileId(count);
  const profile = COMPACT_PROFILES[profileId];

  const warpW = profile.warpW;
  const warpH = profile.warpH;
  const scale = 3.0; // 高清列印（約 415–470 DPI）
  const pad = Math.round(28 * scale);
  const markerHalf = Math.round(13 * scale);

  const canvas = document.createElement("canvas");
  canvas.width = Math.round(warpW * scale) + pad * 2;
  canvas.height = Math.round(warpH * scale) + pad * 2;
  const ctx = canvas.getContext("2d");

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

  const rx = profile.bubbleRx * warpW * scale;
  const ry = profile.bubbleRy * warpH * scale;

  if (profileId === "compact40") {
    // 頂部標題＋座號區外框
    ctx.strokeStyle = "#1e293b";
    ctx.lineWidth = 1.6 * scale;
    ctx.strokeRect(px(0.030), py(0.045), px(0.974) - px(0.030), py(0.160) - py(0.045));

    ctx.fillStyle = "#0f172a";
    ctx.font = `700 ${Math.round(11 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";
    ctx.fillText("座號十位", px(0.100), py(0.105));
    ctx.fillText("個位", px(0.372), py(0.105));

    ctx.textAlign = "left";
    ctx.fillStyle = "#0f172a";
    ctx.font = `700 ${Math.round(11 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.fillText("姓名：____________", px(0.728), py(0.088));
    ctx.font = `600 ${Math.round(9.5 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.fillStyle = "#334155";
    ctx.fillText(`${String(examTitle || "答案卡").slice(0, 14)}（${count} 題）`, px(0.728), py(0.132));

    profile.seatTens.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
    profile.seatOnes.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));

    // 下方 4 欄作答區外框與分隔線
    ctx.strokeStyle = "#1e293b";
    ctx.lineWidth = 1.6 * scale;
    ctx.strokeRect(px(0.030), py(0.180), px(0.974) - px(0.030), py(0.955) - py(0.180));
    ctx.strokeStyle = "#475569";
    ctx.lineWidth = 1.2 * scale;
    [0.268, 0.508, 0.748].forEach((divX, idx) => {
      if (count > (idx + 1) * 10) {
        ctx.beginPath();
        ctx.moveTo(px(divX), py(0.195));
        ctx.lineTo(px(divX), py(0.940));
        ctx.stroke();
      }
    });

    // 繪製實際題數 1..count
    for (let q = 1; q <= count; q++) {
      const colIdx = Math.floor((q - 1) / 10);
      const rowIdx = (q - 1) % 10;
      const ny = profile.questionsStartY + rowIdx * profile.questionsStepY;
      const xs = profile.colChoicesX[colIdx];
      const numX = profile.colNumX[colIdx];

      ctx.fillStyle = "#0f172a";
      ctx.font = `800 ${Math.round(11 * scale)}px Arial, sans-serif`;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      ctx.fillText(`${q}.`, px(numX), py(ny));
      CHOICES.forEach((letter, idx) => drawOvalBubble(ctx, px(xs[idx]), py(ny), rx, ry, letter));
    }
  } else {
    // compact10 / compact20：左座號＋右 2 欄作答區
    ctx.fillStyle = "#0f172a";
    ctx.font = `800 ${Math.round(14 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.textAlign = "left";
    ctx.textBaseline = "middle";
    const shortTitle = String(examTitle || "答案卡").slice(0, 18);
    ctx.fillText(`⚡ ${shortTitle}（${count} 題卡）`, px(0.055), py(0.095));

    ctx.strokeStyle = "#1e293b";
    ctx.lineWidth = 1.6 * scale;
    ctx.strokeRect(px(0.042), py(0.18), px(0.325) - px(0.042), py(0.92) - py(0.18));

    ctx.fillStyle = "#1e293b";
    ctx.font = `700 ${Math.round(11.5 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.textAlign = "left";
    ctx.fillText("座號十位 (0~5)", px(0.06), py(0.24));
    ctx.fillText("座號個位 (0~9)", px(0.06), py(0.47));
    ctx.fillStyle = "#0f172a";
    ctx.font = `600 ${Math.round(10 * scale)}px "Microsoft JhengHei", sans-serif`;
    ctx.fillText("姓名：____________", px(0.06), py(0.875));

    profile.seatTens.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));
    profile.seatOnes.forEach(item => drawOvalBubble(ctx, px(item.x), py(item.y), rx, ry, item.val));

    ctx.strokeStyle = "#1e293b";
    ctx.lineWidth = 1.6 * scale;
    ctx.strokeRect(px(0.355), py(0.055), px(0.975) - px(0.355), py(0.945) - py(0.055));
    if (count > profile.perCol) {
      ctx.strokeStyle = "#475569";
      ctx.lineWidth = 1.2 * scale;
      ctx.beginPath();
      ctx.moveTo(px(0.668), py(0.08));
      ctx.lineTo(px(0.668), py(0.92));
      ctx.stroke();
    }

    for (let q = 1; q <= count; q++) {
      const colIdx = q <= profile.perCol ? 0 : 1;
      const rowIdx = colIdx === 0 ? (q - 1) : (q - profile.perCol - 1);
      const ny = profile.questionsStartY + rowIdx * profile.questionsStepY;
      const xs = profile.colChoicesX[colIdx];
      const numX = profile.colNumX[colIdx];

      ctx.fillStyle = "#0f172a";
      ctx.font = `800 ${Math.round(12 * scale)}px Arial, sans-serif`;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      ctx.fillText(`${q}.`, px(numX), py(ny));
      CHOICES.forEach((letter, idx) => drawOvalBubble(ctx, px(xs[idx]), py(ny), rx, ry, letter));
    }
  }

  return {
    profileId,
    label: `${count} 題橫式精簡卡`,
    widthMm: profile.widthMm,
    heightMm: Math.round((profile.widthMm * canvas.height) / canvas.width),
    dataUrl: canvas.toDataURL("image/png")
  };
}
