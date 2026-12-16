"use strict";

/*
 * Offline canvas charts for the Excel Sales Dashboard.
 * No libraries and no network requests: the figures below are copied
 * from analysis/insights.md, which is generated from data/sales.csv,
 * and they match the live formulas in excel/sales_dashboard.xlsx.
 */

const CATEGORY_DATA = [
  { label: "Sports", revenue: 9624.76 },
  { label: "Electronics", revenue: 8868.54 },
  { label: "Clothing", revenue: 8133.13 },
  { label: "Home & Living", revenue: 4563.25 },
  { label: "Beauty", revenue: 2392.17 },
];

const MONTHLY_DATA = [
  { label: "Jan", revenue: 1491.47 },
  { label: "Feb", revenue: 3379.06 },
  { label: "Mar", revenue: 1287.54 },
  { label: "Apr", revenue: 3051.21 },
  { label: "May", revenue: 3156.23 },
  { label: "Jun", revenue: 2720.32 },
  { label: "Jul", revenue: 3276.97 },
  { label: "Aug", revenue: 2795.29 },
  { label: "Sep", revenue: 2611.38 },
  { label: "Oct", revenue: 3298.30 },
  { label: "Nov", revenue: 2040.26 },
  { label: "Dec", revenue: 4473.82 },
];

const NAVY = "#14365e";
const TEAL = "#0f766e";
const AMBER = "#f59e0b";
const GRID = "#d9dee6";
const MUTED = "#475569";
const BAR_COLOURS = ["#0f766e", "#14365e", "#f59e0b", "#38b2a6", "#7c9cbf"];

function formatEuros(value) {
  return "€" + value.toLocaleString("en-IE", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function formatAxis(value) {
  return "€" + Math.round(value).toLocaleString("en-IE");
}

/* Size the canvas for the device pixel ratio so lines stay sharp. */
function prepareCanvas(canvas) {
  const ratio = window.devicePixelRatio || 1;
  const width = canvas.clientWidth;
  const height = canvas.clientHeight;
  canvas.width = Math.round(width * ratio);
  canvas.height = Math.round(height * ratio);
  const ctx = canvas.getContext("2d");
  ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
  return { ctx, width, height };
}

/* Draw horizontal gridlines with euro labels; returns plot geometry. */
function drawAxes(ctx, width, height, maxValue) {
  const padding = { top: 28, right: 14, bottom: 44, left: 58 };
  const plotWidth = width - padding.left - padding.right;
  const plotHeight = height - padding.top - padding.bottom;
  const steps = 4;

  ctx.font = "11px 'Segoe UI', Calibri, Arial, sans-serif";
  ctx.textAlign = "right";
  ctx.textBaseline = "middle";

  for (let i = 0; i <= steps; i += 1) {
    const value = (maxValue / steps) * i;
    const y = padding.top + plotHeight - (plotHeight / steps) * i;
    ctx.strokeStyle = GRID;
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(padding.left, y);
    ctx.lineTo(padding.left + plotWidth, y);
    ctx.stroke();
    ctx.fillStyle = MUTED;
    ctx.fillText(formatAxis(value), padding.left - 8, y);
  }

  return { padding, plotWidth, plotHeight };
}

function drawBarChart(canvas, data) {
  const { ctx, width, height } = prepareCanvas(canvas);
  const maxValue = Math.ceil(Math.max(...data.map((d) => d.revenue)) / 2000) * 2000;
  const { padding, plotWidth, plotHeight } = drawAxes(ctx, width, height, maxValue);
  const slot = plotWidth / data.length;
  const barWidth = Math.min(64, slot * 0.62);
  const baseline = padding.top + plotHeight;

  data.forEach((item, index) => {
    const barHeight = (item.revenue / maxValue) * plotHeight;
    const x = padding.left + slot * index + (slot - barWidth) / 2;
    const y = baseline - barHeight;

    ctx.fillStyle = BAR_COLOURS[index % BAR_COLOURS.length];
    ctx.beginPath();
    ctx.roundRect(x, y, barWidth, barHeight, [5, 5, 0, 0]);
    ctx.fill();

    /* Value label above the bar. */
    ctx.fillStyle = NAVY;
    ctx.font = "bold 11px 'Segoe UI', Calibri, Arial, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "bottom";
    ctx.fillText(formatAxis(item.revenue), x + barWidth / 2, y - 4);

    /* Category label below the axis (wraps "Home & Living"). */
    ctx.fillStyle = MUTED;
    ctx.font = "11px 'Segoe UI', Calibri, Arial, sans-serif";
    ctx.textBaseline = "top";
    const words = item.label.split(" ");
    if (words.length > 1 && slot < 90) {
      ctx.fillText(words.slice(0, -1).join(" "), x + barWidth / 2, baseline + 6);
      ctx.fillText(words[words.length - 1], x + barWidth / 2, baseline + 20);
    } else {
      ctx.fillText(item.label, x + barWidth / 2, baseline + 6);
    }
  });
}

function drawLineChart(canvas, data) {
  const { ctx, width, height } = prepareCanvas(canvas);
  const maxValue = Math.ceil(Math.max(...data.map((d) => d.revenue)) / 1000) * 1000;
  const { padding, plotWidth, plotHeight } = drawAxes(ctx, width, height, maxValue);
  const baseline = padding.top + plotHeight;
  const stepX = plotWidth / (data.length - 1);

  const points = data.map((item, index) => ({
    x: padding.left + stepX * index,
    y: baseline - (item.revenue / maxValue) * plotHeight,
    ...item,
  }));

  /* Soft area fill under the line. */
  ctx.beginPath();
  points.forEach((point, index) => {
    if (index === 0) ctx.moveTo(point.x, point.y);
    else ctx.lineTo(point.x, point.y);
  });
  ctx.lineTo(points[points.length - 1].x, baseline);
  ctx.lineTo(points[0].x, baseline);
  ctx.closePath();
  ctx.fillStyle = "rgba(15, 118, 110, 0.14)";
  ctx.fill();

  /* The line itself. */
  ctx.beginPath();
  points.forEach((point, index) => {
    if (index === 0) ctx.moveTo(point.x, point.y);
    else ctx.lineTo(point.x, point.y);
  });
  ctx.strokeStyle = TEAL;
  ctx.lineWidth = 2.5;
  ctx.lineJoin = "round";
  ctx.stroke();

  /* Points, month labels, and a label on the December peak. */
  points.forEach((point) => {
    ctx.beginPath();
    ctx.arc(point.x, point.y, 3.5, 0, Math.PI * 2);
    ctx.fillStyle = "#ffffff";
    ctx.fill();
    ctx.strokeStyle = TEAL;
    ctx.lineWidth = 2;
    ctx.stroke();

    ctx.fillStyle = MUTED;
    ctx.font = "11px 'Segoe UI', Calibri, Arial, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "top";
    ctx.fillText(point.label, point.x, baseline + 6);
  });

  const peak = points.reduce((best, point) =>
    point.revenue > best.revenue ? point : best);
  ctx.fillStyle = NAVY;
  ctx.font = "bold 11px 'Segoe UI', Calibri, Arial, sans-serif";
  ctx.textAlign = "right";
  ctx.textBaseline = "bottom";
  ctx.fillText(formatEuros(peak.revenue), peak.x, peak.y - 8);

  /* Amber dot on the peak to draw the eye. */
  ctx.beginPath();
  ctx.arc(peak.x, peak.y, 5, 0, Math.PI * 2);
  ctx.fillStyle = AMBER;
  ctx.fill();
  ctx.strokeStyle = NAVY;
  ctx.lineWidth = 1.5;
  ctx.stroke();
}

function drawCharts() {
  const categoryCanvas = document.getElementById("categoryChart");
  const monthlyCanvas = document.getElementById("monthlyChart");
  if (categoryCanvas) drawBarChart(categoryCanvas, CATEGORY_DATA);
  if (monthlyCanvas) drawLineChart(monthlyCanvas, MONTHLY_DATA);
}

window.addEventListener("DOMContentLoaded", drawCharts);

let resizeTimer = null;
window.addEventListener("resize", () => {
  window.clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(drawCharts, 150);
});
