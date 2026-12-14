// 单位换算：OOXML 用 twip(1/20 pt) 和 EMU(914400/inch)，屏幕用 CSS px(96dpi)
export const TWIP_PER_PT = 20;
export const TWIP_PER_PX = 15;   // 96dpi: 1px = 0.75pt = 15 twips
export const EMU_PER_TWIP = 635; // 914400/1440
export const EMU_PER_PX = 9525;  // 914400/96

export const twipToPx = (t) => t / TWIP_PER_PX;
export const pxToTwip = (p) => p * TWIP_PER_PX;
export const halfPtToPx = (sz) => (sz / 2) * (96 / 72); // sz 单位为半磅
export const emuToPx = (emu) => emu / EMU_PER_PX;
export const ptToPx = (pt) => pt * (96 / 72);
