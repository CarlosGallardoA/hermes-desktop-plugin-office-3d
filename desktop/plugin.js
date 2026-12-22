// desktop/plugin.js — source of the office-3d desktop half. The Desktop app
// copies this file into ~/.hermes/desktop-plugins/office-3d/plugin.js at install.
//
// Office 3D — fake-isometric office view of the Hermes profile gateways.
// Each profile owns a desk in the WORK zone; when busy (a session is active)
// the avatar sits at the desk and its hands "type". Online-but-idle avatars
// relax in the LOUNGE zone with tea. Offline profiles are NOT drawn at all:
// their desk sits empty with a dark monitor and a dimmed name label.
//
// Rendering: 2D canvas with an isometric projection. The disk-plugin
// import whitelist forbids three.js / WebGL; only @hermes/plugin-sdk,
// react, and react/jsx-runtime may be imported. No JSX syntax.

import {
  ROUTES_AREA,
  SIDEBAR_NAV_AREA,
  STATUSBAR_AREAS,
  PALETTE_AREA,
  KEYBINDS_AREA,
  host,
  atom,
  useValue,
  useQuery,
  gatewayActivationEpoch,
  useGatewayActivationEpoch,
  profileColor,
  cn,
  EmptyState,
  ErrorState,
  Skeleton,
  ListRow,
  ToggleRow,
  SegmentedControl,
  Tip,
} from '@hermes/plugin-sdk'
import { jsx, jsxs } from 'react/jsx-runtime'
import { useEffect, useMemo, useRef, useState } from 'react'

// Route of the office page, shared by the sidebar row, the palette command and
// the status-bar chip so they can never drift apart.
const OFFICE_PATH = '/office-3d'
// The REST door follows the active backend, so cache and in-flight work must
// follow its route and activation as well. Both consumers share this hook.
function useOfficeQuery(ctx, pollSeconds) {
  const connection = useValue(host.state.connectionId)
  const profile = useValue(host.state.profile)
  const epoch = useGatewayActivationEpoch()
  const current = () => host.state.connectionId.get() === connection &&
    host.state.profile.get() === profile && gatewayActivationEpoch() === epoch
  return useQuery({
    queryKey: ['office-3d', 'state', connection, profile, epoch],
    queryFn: async () => {
      if (!current()) throw new Error('Office route changed')
      const result = await ctx.rest('/state')
      if (!current()) throw new Error('Office route changed')
      return result
    },
    refetchInterval: () => typeof document !== 'undefined' && document.hidden ? false : pollSeconds * 1000,
    refetchOnWindowFocus: true,
  })
}

// ---------------------------------------------------------------------------
// Isometric projection helpers.
// World coordinates: x → east, y → north, z → up. Small integer units.
// ---------------------------------------------------------------------------
const ISO_X = Math.SQRT1_2 // cos(45°) ≈ 0.7071
const ISO_Y = 0.5          // classic isometric-ish tilt

function iso(x, y, z, scale) {
  const sx = (x - y) * ISO_X * scale
  const sy = ((x + y) * ISO_Y - z) * scale
  return [sx, sy]
}

// ---------------------------------------------------------------------------
// Color helpers.
// ---------------------------------------------------------------------------
function hexToRgb(hex) {
  if (!hex || typeof hex !== 'string') return null
  let h = hex.trim()
  // Accept rgb()/rgba() as well as #hex. The palette mixes both — e.g. a sofa
  // base of `shade(accent, -0.4)` is an "rgb(...)" string — and when this only
  // understood #hex the whole shading chain silently no-op'd, leaving the object
  // painted in ONE flat colour (the sofa read as a plain slab for exactly this
  // reason: every face of it ended up the same rgb()).
  if (h[0] !== '#') {
    const m = /^rgba?\(\s*([0-9.]+)\s*,\s*([0-9.]+)\s*,\s*([0-9.]+)/i.exec(h)
    if (!m) return null
    const r = Math.round(parseFloat(m[1]))
    const g = Math.round(parseFloat(m[2]))
    const b = Math.round(parseFloat(m[3]))
    if ([r, g, b].some((v) => Number.isNaN(v))) return null
    return { r, g, b }
  }
  if (h.length === 4) {
    h = '#' + h[1] + h[1] + h[2] + h[2] + h[3] + h[3]
  }
  if (h.length !== 7) return null
  const r = parseInt(h.slice(1, 3), 16)
  const g = parseInt(h.slice(3, 5), 16)
  const b = parseInt(h.slice(5, 7), 16)
  if ([r, g, b].some((v) => Number.isNaN(v))) return null
  return { r, g, b }
}

function shade(hex, amount) {
  // amount: -1..1 ; negative darkens, positive lightens
  const rgb = hexToRgb(hex)
  if (!rgb) return hex
  const mix = amount >= 0 ? 255 : 0
  const t = Math.abs(amount)
  const r = Math.round(rgb.r + (mix - rgb.r) * t)
  const g = Math.round(rgb.g + (mix - rgb.g) * t)
  const b = Math.round(rgb.b + (mix - rgb.b) * t)
  return 'rgb(' + r + ', ' + g + ', ' + b + ')'
}

function rgba(hex, a) {
  const rgb = hexToRgb(hex)
  if (!rgb) return hex
  return 'rgba(' + rgb.r + ', ' + rgb.g + ', ' + rgb.b + ', ' + a + ')'
}

// Match the local Bots roster fallback while keeping profile IDs for routing.
function profileName(entry) {
  if (typeof entry.display_name === 'string' && entry.display_name.trim()) return entry.display_name.trim()
  const id = entry.profile || ''
  if (id.trim().toLowerCase() === 'default') return 'Hermes'
  return id.replace(/[-_]+/g, ' ').trim().replace(/\b\w/g, ch => ch.toUpperCase())
}

// Darken a profile-hued name ink in LIGHT mode so it stays legible on the
// near-white pill (P.pillColor). In DARK mode the raw profile color is
// already legible on the dark pill, so pass it through unchanged.
function nameInk(pcolor, P) {
  return P && P.mode === 'light' ? shade(pcolor, -0.45) : pcolor
}

// Format elapsed idle duration compactly.
// <60s  -> "idle 45s"
// <60m  -> "idle 12m"
// else  -> "idle 2h3m"
function formatIdle(elapsedMs) {
  if (!Number.isFinite(elapsedMs) || elapsedMs < 0) elapsedMs = 0
  const totalSec = Math.floor(elapsedMs / 1000)
  if (totalSec < 60) return 'idle ' + totalSec + 's'
  const totalMin = Math.floor(totalSec / 60)
  if (totalMin < 60) return 'idle ' + totalMin + 'm'
  const h = Math.floor(totalMin / 60)
  const m = totalMin % 60
  return 'idle ' + h + 'h' + m + 'm'
}

// Format a large token count compactly: 1234 -> "1.2k", 1_500_000 -> "1.5M",
// 1_200_000_000 -> "1.2B". Values <1000 render as-is.
function formatCompact(n) {
  if (!Number.isFinite(n)) return '0'
  const abs = Math.abs(n)
  if (abs < 1000) return String(Math.trunc(n))
  const units = [
    { v: 1e9, s: 'B' },
    { v: 1e6, s: 'M' },
    { v: 1e3, s: 'k' },
  ]
  for (const u of units) {
    if (abs >= u.v) {
      const q = n / u.v
      // 1 decimal, but drop trailing ".0"
      const s = (Math.round(q * 10) / 10).toFixed(1)
      return (s.endsWith('.0') ? s.slice(0, -2) : s) + u.s
    }
  }
  return String(Math.trunc(n))
}

// Draw text with a subtle dark stroke/shadow behind it so it stays legible
// over the floor. Assumes caller has already set font, textAlign, and fillStyle.
function drawTextWithHalo(c, text, x, y) {
  const prevLineWidth = c.lineWidth
  const prevStroke = c.strokeStyle
  const prevJoin = c.lineJoin
  const prevMiter = c.miterLimit
  c.lineWidth = 3
  c.strokeStyle = 'rgba(0, 0, 0, 0.55)'
  c.lineJoin = 'round'
  c.miterLimit = 2
  c.strokeText(text, x, y)
  c.lineWidth = prevLineWidth
  c.strokeStyle = prevStroke
  c.lineJoin = prevJoin
  c.miterLimit = prevMiter
  c.fillText(text, x, y)
}

// Draw a pill-shaped background badge behind a name label so it stays
// legible over the isometric floor regardless of underlying colors.
//
// Convention: the canvas context is already scale(dpr, dpr) transformed
// in drawFrame(), so all other draw code in this file uses raw CSS-pixel
// units (font "10px ...", lineWidth 1, etc.). We follow the same
// convention here — no explicit dpr multipliers — so the badge scales
// with the rest of the scene automatically.
//
// Caller MUST have already set c.font and c.textAlign = 'center'.
// opts: { fontPx, textColor, borderColor?, dotColor? }
function drawNameBadge(c, text, cx, y, opts) {
  if (!(opts && opts.full) && text.length > 18) text = text.slice(0, 17) + '\u2026'
  const fontPx = opts && opts.fontPx ? opts.fontPx : 10
  const padX = 5
  const padY = 2
  const textW = c.measureText(text).width
  const dotR = opts && opts.dotColor ? fontPx * 0.28 : 0
  const dotGap = dotR > 0 ? dotR + 3 : 0
  const innerW = textW + dotGap
  const width = innerW + padX * 2
  const height = fontPx + padY * 2
  const rectX = cx - width / 2
  const rectY = y - height / 2
  const r = height / 2

  // Rounded-rect pill path (inline; no helper exists in this file).
  c.beginPath()
  c.moveTo(rectX + r, rectY)
  c.lineTo(rectX + width - r, rectY)
  c.arcTo(rectX + width, rectY, rectX + width, rectY + r, r)
  c.lineTo(rectX + width, rectY + height - r)
  c.arcTo(rectX + width, rectY + height, rectX + width - r, rectY + height, r)
  c.lineTo(rectX + r, rectY + height)
  c.arcTo(rectX, rectY + height, rectX, rectY + height - r, r)
  c.lineTo(rectX, rectY + r)
  c.arcTo(rectX, rectY, rectX + r, rectY, r)
  c.closePath()

  c.fillStyle = (opts && opts.pillColor) ? opts.pillColor : 'rgba(8, 10, 14, 0.9)'
  c.fill()
  if (opts && opts.borderColor) {
    const prevLW = c.lineWidth
    const prevSS = c.strokeStyle
    c.lineWidth = 1
    c.strokeStyle = opts.borderColor
    c.stroke()
    c.lineWidth = prevLW
    c.strokeStyle = prevSS
  }

  // Optional identity dot on the left inside the pill.
  let textCX = cx
  if (dotR > 0) {
    const dotCX = rectX + padX + dotR
    const dotCY = rectY + height / 2
    const prevFS = c.fillStyle
    c.beginPath()
    c.arc(dotCX, dotCY, dotR, 0, Math.PI * 2)
    c.fillStyle = opts.dotColor
    c.fill()
    c.fillStyle = prevFS
    // Nudge text right so it doesn't collide with the dot.
    textCX = cx + dotGap / 2
  }

  // Draw text last, vertically centered in the pill.
  const prevBaseline = c.textBaseline
  const prevFill = c.fillStyle
  c.textBaseline = 'middle'
  c.fillStyle = opts.textColor
  c.fillText(text, textCX, rectY + height / 2)
  c.textBaseline = prevBaseline
  c.fillStyle = prevFill
}

// ---------------------------------------------------------------------------
// Iso primitives.
// ---------------------------------------------------------------------------
function drawIsoBox(c, ox, oy, x, y, z, w, d, h, scale, colors) {
  const [tlx, tly] = iso(x, y, z + h, scale)
  const [trx, try_] = iso(x + w, y, z + h, scale)
  const [brx, bry] = iso(x + w, y + d, z + h, scale)
  const [blx, bly] = iso(x, y + d, z + h, scale)

  const [tblx, tbly] = iso(x, y + d, z, scale)
  const [tbrx, tbry] = iso(x + w, y + d, z, scale)
  const [tfrx, tfry] = iso(x + w, y, z, scale)

  c.lineWidth = 1
  c.strokeStyle = colors.stroke

  // Front-right face (visible toward viewer along +x side)
  c.beginPath()
  c.moveTo(ox + trx, oy + try_)
  c.lineTo(ox + brx, oy + bry)
  c.lineTo(ox + tbrx, oy + tbry)
  c.lineTo(ox + tfrx, oy + tfry)
  c.closePath()
  c.fillStyle = colors.right
  c.fill()
  c.stroke()

  // Front-left face (+y side)
  c.beginPath()
  c.moveTo(ox + brx, oy + bry)
  c.lineTo(ox + blx, oy + bly)
  c.lineTo(ox + tblx, oy + tbly)
  c.lineTo(ox + tbrx, oy + tbry)
  c.closePath()
  c.fillStyle = colors.left
  c.fill()
  c.stroke()

  // Top face
  c.beginPath()
  c.moveTo(ox + tlx, oy + tly)
  c.lineTo(ox + trx, oy + try_)
  c.lineTo(ox + brx, oy + bry)
  c.lineTo(ox + blx, oy + bly)
  c.closePath()
  c.fillStyle = colors.top
  c.fill()
  c.stroke()
}

function drawIsoDisc(c, ox, oy, x, y, z, radius, scale, fill, stroke) {
  const [cx, cy] = iso(x, y, z, scale)
  c.save()
  c.translate(ox + cx, oy + cy)
  c.scale(1, ISO_Y / ISO_X) // squash for fake perspective
  c.beginPath()
  c.arc(0, 0, radius * scale, 0, Math.PI * 2)
  c.restore()
  c.fillStyle = fill
  c.fill()
  if (stroke) {
    c.strokeStyle = stroke
    c.lineWidth = 1
    c.stroke()
  }
}

// ---------------------------------------------------------------------------
// Volumetric figure helpers.
//
// Human figures use a restrained set of upper-left-lit polygon planes. The
// cylinder/disc helpers remain unchanged for furniture and cups; only the
// dedicated figure helpers below draw anatomical forms. Body points stay in
// world coordinates until projected, so rendering does not alter pose geometry.
// ---------------------------------------------------------------------------

// World (x, y, z) -> absolute screen point for the frame's transform.
function screenPt(ox, oy, x, y, z, scale) {
  const [px, py] = iso(x, y, z, scale)
  return [ox + px, oy + py]
}

function fillEllipse(c, cx, cy, rx, ry, style) {
  if (!(rx > 0)) return
  c.save()
  c.translate(cx, cy)
  c.scale(1, ry / rx)
  c.beginPath()
  c.arc(0, 0, rx, 0, Math.PI * 2)
  c.restore()
  c.fillStyle = style
  c.fill()
}

// Soft elliptical contact shadow on the ground under a figure — the single
// cheapest cue that a body is standing on the floor rather than floating.
function softShadow(c, ox, oy, x, y, rWorld, scale, ink, aMax) {
  const [cx, cy] = screenPt(ox, oy, x, y, 0.012, scale)
  const rx = rWorld * scale
  if (!(rx > 0.5)) return
  const ry = rx * (ISO_Y / ISO_X)
  const rgb = hexToRgb(ink) || { r: 0, g: 0, b: 0 }
  const col = (a) => 'rgba(' + rgb.r + ', ' + rgb.g + ', ' + rgb.b + ', ' + a + ')'
  const g = c.createRadialGradient(cx, cy, 0, cx, cy, rx)
  g.addColorStop(0, col(aMax))
  g.addColorStop(0.55, col(aMax * 0.5))
  g.addColorStop(1, col(0))
  c.save()
  c.translate(cx, cy)
  c.scale(1, ry / rx)
  c.beginPath()
  c.arc(0, 0, rx, 0, Math.PI * 2)
  c.restore()
  c.fillStyle = g
  c.fill()
}

// Vertical cylinder from z0 (bottom) to z1 (top), centred on (x, y). Rounded
// caps + a left-lit side wall read as a limb/torso, unlike a hard box.
function drawCylinder(c, ox, oy, x, y, z0, z1, r, scale, base) {
  const rx = r * scale
  if (!(rx > 0.4)) return
  const [cx, yTop] = screenPt(ox, oy, x, y, z1, scale)
  const [, yBot] = screenPt(ox, oy, x, y, z0, scale)
  const ry = rx * (ISO_Y / ISO_X)
  // Bottom cap (in shadow) — its front half peeks below the body.
  fillEllipse(c, cx, yBot, rx, ry, shade(base, -0.34))
  // Side wall: highlight band just left of centre, deep shadow on the right.
  const g = c.createLinearGradient(cx - rx, 0, cx + rx, 0)
  g.addColorStop(0.0, shade(base, -0.20))
  g.addColorStop(0.28, shade(base, 0.20))
  g.addColorStop(0.60, shade(base, 0.0))
  g.addColorStop(1.0, shade(base, -0.42))
  c.fillStyle = g
  c.fillRect(cx - rx, yTop, rx * 2, Math.max(0, yBot - yTop))
  // Top cap: rim-lit like a surface facing the light.
  const gt = c.createLinearGradient(cx - rx, yTop - ry, cx + rx, yTop + ry)
  gt.addColorStop(0, shade(base, 0.34))
  gt.addColorStop(1, shade(base, 0.02))
  fillEllipse(c, cx, yTop, rx, ry, gt)
}

// An isometric box with per-face GRADIENTS and only the lit top-front edges
// highlighted, instead of flat fills plus a hard 1px outline all the way round —
// that outline is what made the furniture read as a wireframe toy. Light comes
// from the upper-left, as everywhere else in this scene.
function drawIsoBoxSoft(c, ox, oy, x, y, z, w, d, h, scale, base, opts) {
  const o = opts || {}
  const [tlx, tly] = iso(x, y, z + h, scale)
  const [trx, trY] = iso(x + w, y, z + h, scale)
  const [brx, bry] = iso(x + w, y + d, z + h, scale)
  const [blx, bly] = iso(x, y + d, z + h, scale)
  const [tblx, tbly] = iso(x, y + d, z, scale)
  const [tbrx, tbry] = iso(x + w, y + d, z, scale)
  const [tfrx, tfry] = iso(x + w, y, z, scale)
  const ax = (v) => ox + v

  // Right face (+x): brightest along its top edge, falling off toward the floor.
  const gr = c.createLinearGradient(0, oy + trY, 0, oy + tbry)
  gr.addColorStop(0, shade(base, -0.12))
  gr.addColorStop(1, shade(base, -0.44))
  c.beginPath()
  c.moveTo(ax(trx), oy + trY)
  c.lineTo(ax(brx), oy + bry)
  c.lineTo(ax(tbrx), oy + tbry)
  c.lineTo(ax(tfrx), oy + tfry)
  c.closePath()
  c.fillStyle = gr
  c.fill()

  // Left face (+y): the shaded side, darkest at the bottom.
  const gl = c.createLinearGradient(0, oy + bly, 0, oy + tbly)
  gl.addColorStop(0, shade(base, -0.36))
  gl.addColorStop(1, shade(base, -0.06))
  c.beginPath()
  c.moveTo(ax(brx), oy + bry)
  c.lineTo(ax(blx), oy + bly)
  c.lineTo(ax(tblx), oy + tbly)
  c.lineTo(ax(tbrx), oy + tbry)
  c.closePath()
  c.fillStyle = gl
  c.fill()

  // Top face: lit from the far corner, easing off toward the viewer.
  const lift = o.top == null ? 0.26 : o.top
  const gt = c.createLinearGradient(ax(tlx), oy + tly, ax(brx), oy + bry)
  gt.addColorStop(0, shade(base, lift))
  gt.addColorStop(1, shade(base, lift - 0.20))
  c.beginPath()
  c.moveTo(ax(tlx), oy + tly)
  c.lineTo(ax(trx), oy + trY)
  c.lineTo(ax(brx), oy + bry)
  c.lineTo(ax(blx), oy + bly)
  c.closePath()
  c.fillStyle = gt
  c.fill()

  // Edge light on the two top-front edges only — the rim a real object catches
  // from above, rather than an outline everywhere.
  if (o.edge !== false) {
    c.save()
    c.strokeStyle = 'rgba(255, 255, 255, ' +
      (o.edgeAlpha == null ? 0.12 : o.edgeAlpha) + ')'
    c.lineWidth = 1
    c.beginPath()
    c.moveTo(ax(tlx), oy + tly)
    c.lineTo(ax(trx), oy + trY)
    c.lineTo(ax(brx), oy + bry)
    c.stroke()
    c.restore()
  }
}

// A horizontal disc with a radial gradient: cushion tops, plinths, tabletops.
function drawIsoDiscSoft(c, ox, oy, x, y, z, radius, scale, base, opts) {
  const o = opts || {}
  const [cx, cy] = screenPt(ox, oy, x, y, z, scale)
  const rx = radius * scale
  if (!(rx > 0.4)) return
  const ry = rx * (ISO_Y / ISO_X)
  const lift = o.top == null ? 0.22 : o.top
  const g = c.createRadialGradient(
    cx - rx * 0.30, cy - ry * 0.30, rx * 0.10,
    cx, cy, rx,
  )
  g.addColorStop(0, shade(base, lift))
  g.addColorStop(1, shade(base, -0.20))
  fillEllipse(c, cx, cy, rx, ry, g)
}

// A limb segment (arm/leg): round-capped stroke plus a thin lit highlight so
// the stroke reads as a cylinder rather than a flat ribbon. `bend` nudges the
// control point (px) to suggest an elbow/knee.
// Human-only faceted primitives. Furniture keeps its original cylinder/box helpers.
function figurePoly(c, points, ink) {
  c.beginPath(); points.forEach((p,i)=>i?c.lineTo(...p):c.moveTo(...p))
  c.closePath(); c.fillStyle=ink; c.fill()
}
function drawLimb(c, p0, p1, width, base, bend) {
  if (!(width > 0.5)) return
  const dx=p1[0]-p0[0],dy=p1[1]-p0[1],len=Math.hypot(dx,dy)||1
  const n=[-dy/len,dx/len],u=[dx/len,dy/len]
  const at=(p,w,t=0)=>[p[0]+n[0]*w+u[0]*t,p[1]+n[1]*w+u[1]*t]
  const a=at(p0,width*.50,-width*.12),b=at(p0,-width*.50,-width*.12)
  const d=at(p1,width*.34,width*.10),e=at(p1,-width*.34,width*.10)
  figurePoly(c,[a,b,e,d],shade(base,-.12))
  figurePoly(c,[a,p0,p1,d],shade(base,.12))
}
function drawPalm(c, p, width, skin, grip=false) {
  const x=p[0],y=p[1],w=width
  figurePoly(c,[[x-w*.55,y-w*.28],[x-w*.18,y-w*.52],[x+w*.45,y-w*.32],
    [x+w*.55,y+w*.18],[x+w*.10,y+w*.46],[x-w*.45,y+w*.32]],skin)
  figurePoly(c,[[x-w*.55,y-w*.28],[x-w*.18,y-w*.52],[x+w*.45,y-w*.32],
    [x+w*.10,y]],shade(skin,.12))
  if(grip)figurePoly(c,[[x-w*.5,y],[x-w*.18,y-w*.12],[x+w*.08,y+w*.12],
    [x-w*.12,y+w*.35]],shade(skin,-.16))
}
function drawFigureBand(c,ox,oy,x,y,z0,z1,r,scale,ink) {
  const a=screenPt(ox,oy,x,y,z1,scale),b=screenPt(ox,oy,x,y,z0,scale),w=r*scale
  figurePoly(c,[[a[0]-w,a[1]],[a[0]+w*.65,a[1]-w*.22],[a[0]+w,a[1]+w*.25],
    [b[0]+w*.80,b[1]],[b[0],b[1]+w*.25],[b[0]-w,b[1]]],ink)
  figurePoly(c,[[a[0]+w*.25,a[1]],[a[0]+w,a[1]+w*.25],[b[0]+w*.80,b[1]],
    [b[0]+w*.25,b[1]+w*.18]],shade(ink,-.18))
}
function drawFigureTorso(c,ox,oy,x,y,z0,z1,r,scale,cloth,pants) {
  const [cx,yt]=screenPt(ox,oy,x,y,z1,scale),[,yb]=screenPt(ox,oy,x,y,z0,scale)
  const w=r*scale,h=yb-yt
  const pt=(a,b)=>[cx+a*w,yt+b*h]
  // Trapezoidal shoulders, chest, narrower waist, seated pelvic shelf.
  figurePoly(c,[pt(-.42,-.10),pt(.42,-.10),pt(1,.10),pt(.78,.83),
    pt(.92,1.04),pt(.40,1.18),pt(-.75,1.10),pt(-.84,.78),pt(-1,.12)],cloth)
  figurePoly(c,[pt(-.42,-.10),pt(.42,-.10),pt(1,.10),pt(.15,.24),pt(-1,.12)],shade(cloth,.18))
  figurePoly(c,[pt(.15,.24),pt(1,.10),pt(.78,.83),pt(.92,1.04),pt(.30,1.10)],shade(cloth,-.20))
  figurePoly(c,[pt(-.84,.78),pt(.78,.83),pt(.92,1.04),pt(.40,1.18),pt(-.75,1.10)],pants)
}

// A shaded head: a radial-gradient sphere with the hair cut away around a face
// oval, plus (only once the head is a few px across) eyes, catch-lights and a
// mouth. `blink` in [0,1] squashes the eyes shut.
//
// `facing` is the SCREEN-space direction the face points along, because the two
// poses look in genuinely different directions:
//   [0.19, 0.98]  — nearly straight down = out at the viewer. The lounge sitter
//                   relaxes facing the room, so we see the face.
//   [0.82, -0.58] — up-right = along -y in world = at the desk. The sitter works
//                   facing the monitor, so we see the BACK of the head: the hair
//                   stays a full cap and only a sliver of cheek shows. (The
//                   viewer looks from screen-down, so "up-right" is away.)
// Facial features are only drawn when the face is turned toward the viewer;
// that single gate is what makes each pose read correctly.
// Head facing per pose, in SCREEN space (see drawHead). A unit step along world
// -y projects to (0.816, -0.577) — right and up — so the desk sitter, who faces
// the monitor, is seen from behind. The lounge sitter faces out at the viewer.
const DESK_FACING = [0.816, -0.577]
const LOUNGE_FACING = [0.19, 0.98]
const FACE_TV_MIN = 0.45

// Upright chamfered skull and jaw: broad planes, no random triangulation.
// Mouth remains at +.85r screen-y, calibrated to the actual tea rim trajectory.
function drawHead(c,cx,cy,r,opts) {
  if(!(r>.6))return
  const f=opts.facing||LOUNGE_FACING, l=Math.hypot(...f)||1,fx=f[0]/l,fy=f[1]/l
  const face=opts.face!==false&&fy>FACE_TV_MIN
  const pt=(x,y)=>[cx+x*r,cy+y*r], poly=(a,ink)=>figurePoly(c,a.map(p=>pt(...p)),ink)
  const skull=[[-.65,-.88],[.24,-1],[.77,-.66],[.94,-.12],[.78,.54],[.38,.92],[-.20,1],[-.72,.63],[-.93,.03],[-.87,-.48]]
  poly(skull,opts.hair)
  poly([[-.65,-.88],[.24,-1],[.77,-.66],[.13,-.42],[-.87,-.48]],opts.hairLit)
  if(face){
    poly([[-.66,-.34],[-.25,-.48],[.28,-.32],[.69,-.40],[.78,.23],
      [.59,.72],[.28,.96],[-.18,.98],[-.57,.69],[-.76,.16]],opts.skin)
    poly([[.48,-.35],[.69,-.40],[.78,.23],[.59,.72],[.28,.96],[.40,.41]],shade(opts.skin,-.14))
    poly([[-.66,-.34],[-.25,-.48],[.28,-.32],[.04,-.08],[-.70,.12]],shade(opts.skin,.12))
  }else{
    poly([[.77,-.66],[.94,-.12],[.78,.54],[.56,.70],[.63,.10]],opts.skin)
    poly([[.60,.29],[.75,.20],[.78,.43],[.64,.58]],shade(opts.skin,-.12))
  }
  if(r<7||!face)return
  const ex=fx*r*.26,ey=fy*r*.26,sep=r*.29*Math.min(1,Math.abs(fy))
  const blink=opts.blink==null?1:opts.blink
  for(const side of [-1,1]){
    const x=cx+ex+side*sep,y=cy+ey
    figurePoly(c,[[x-r*.09,y-r*.065*blink],[x+r*.09,y-r*.04*blink],
      [x+r*.08,y+r*.065*blink],[x-r*.085,y+r*.06*blink]],opts.eyeColor||'#1f242c')
  }
  if(r>=12)poly([[fx*.26,.37],[fx*.26-.065,.53],[fx*.26+.08,.53]],shade(opts.skin,-.12))
  c.beginPath();c.moveTo(cx+ex-r*.15,cy+r*.85);c.lineTo(cx+ex+r*.15,cy+r*.85)
  c.strokeStyle=shade(opts.skinShadow||opts.skin,-.30);c.lineWidth=Math.max(.7,r*.035);c.lineCap='butt';c.stroke()
}

// ---------------------------------------------------------------------------
// Scene layout.
//
// The desk grid is DERIVED from the number of profiles: a fixed 3-column grid
// pushed the 7th desk outside the work floor (y=6.9 > the 6.5-deep floor), so
// the office overflowed as soon as an install had more than six profiles.
// Everything here is pure — no canvas, no DOM — so it can be unit-tested.
// ---------------------------------------------------------------------------
const DESK_ROW_SPACING = 3.2
const DESK_COL_SPACING = 3.6
const BACK_DEPTH = 6.0   // back row: director office, meeting room, servers
const FRONT_DEPTH = 7.0  // front row: lounge, games, library, terrace
const AISLE = 0.5
const CAFE_W = 8.0
const WORK_ORIGIN = { x: 0.5, y: BACK_DEPTH + AISLE + 0.5 }
const DIRECTOR_SLOT = { x: 1.6, y: 1.7 }
// Floor margin around the desk grid. 3.3 reproduces the original 6.5-deep work
// floor for a two-row grid, so a six-profile install looks exactly as before.
const WORK_PAD = 3.3
const LOUNGE_DEPTH = 6.0 // lounge zone depth (its furniture is a fixed size)
const LOUNGE_GAP = 0.5   // gap between the work floor and the lounge floor
const LOUNGE_W = 11      // minimum scene width, so the lounge ring always fits
// The lounge GROUP — ring of stools + coffee table + sofa — is a fixed size. Its
// own bounding box, measured from the anchor sceneLayout hands out, spans
// x [-0.3, +3.8] and y [-0.1, +4.55], so its centre sits at these offsets.
// sceneLayout therefore anchors the group at the ZONE's centre instead of at the
// work floor's left edge: pinning it left crammed the whole group into the first
// third of an 11-wide zone and left the rest of the floor empty.
const LOUNGE_GROUP_CX = 2.05
const LOUNGE_GROUP_CY = 2.225
const MAX_COLS = 5       // widest desk grid
const MIN_SCALE = 10     // smallest scene scale that still fits a huge install
const MAX_SCALE = 64

// ---------------------------------------------------------------------------
// View transform (zoom + pan).
//
// `zoom` is a MULTIPLIER on the fit-to-canvas scale, so 1 = "fit the whole
// office" and the default look is byte-identical to before this feature. The
// transform is a pure function of (canvas size, layout, zoom, pan) precisely so
// the wheel/pan handlers and drawFrame can never disagree about where a desk
// landed — a click is hit-tested against the very transform the pixels came
// from (drawFrame hands it back).
// ---------------------------------------------------------------------------
const VIEW_ZOOM_MIN = 0.4
const VIEW_ZOOM_MAX = 6

function clampZoom(z) {
  if (!Number.isFinite(z)) return 1
  return Math.max(VIEW_ZOOM_MIN, Math.min(VIEW_ZOOM_MAX, z))
}

function frameTransform(cssW, cssH, L, zoom, panX, panY) {
  const margin = 24
  const sceneH = Math.max(120, cssH)
  const scaleFit = Math.min(
    (cssW - margin * 2) / L.projW,
    (sceneH - margin * 2) / L.projH,
  )
  // Clamp the FIT to a sane band (a 40-profile install must not vanish, a tiny
  // one must not fill the screen), then let the user's zoom multiply it freely.
  const base = Math.max(MIN_SCALE, Math.min(MAX_SCALE, scaleFit))
  const z = clampZoom(zoom)
  const scale = base * z
  const leftMost = (0 - L.worldH) * ISO_X * scale
  const topMost = -3.0 * scale
  const px = Number.isFinite(panX) ? panX : 0
  const py = Number.isFinite(panY) ? panY : 0
  const ox = margin - leftMost +
    Math.max(0, (cssW - margin * 2 - L.projW * scale) / 2) + px
  const oy = margin - topMost + py
  return { ox, oy, scale, fit: scaleFit, zoom: z }
}

// Zoom to `nextZoom` while keeping the world point under (ax, ay) pinned to
// that screen position — the standard "zoom at the cursor" feel. Both the
// before and after transforms come from frameTransform, so the anchoring is
// exact rather than approximate.
function zoomAbout(cssW, cssH, L, view, nextZoom, ax, ay) {
  const before = frameTransform(cssW, cssH, L, view.zoom, view.panX, view.panY)
  const nx = clampZoom(nextZoom)
  const base = frameTransform(cssW, cssH, L, nx, 0, 0)
  const k = before.scale === 0 ? 1 : base.scale / before.scale
  const cx = Number.isFinite(ax) ? ax : cssW / 2
  const cy = Number.isFinite(ay) ? ay : cssH / 2
  return {
    zoom: nx,
    panX: cx - (cx - before.ox) * k - base.ox,
    panY: cy - (cy - before.oy) * k - base.oy,
  }
}

// Near-square desk grid for `count` desks: 6 -> 3x2 (unchanged), 9 -> 3x3,
// 12 -> 4x3, 25 -> 5x5.
function deskGrid(count) {
  const n = Math.max(1, Math.floor(count) || 1)
  let cols = Math.max(2, Math.min(MAX_COLS, Math.ceil(Math.sqrt(n))))
  if (cols > n) cols = n
  return { cols, rows: Math.ceil(n / cols) }
}

// Workstation per role: screens are {x, w, h} along the desk.
const two = [{ x: 0.16, w: 0.9 }, { x: 1.12, w: 0.9 }]
const RIGS = {
  ultrawide: { name: 'PC con monitor ultrawide', screens: [{ x: 0.2, w: 1.8, h: 0.62 }] },
  dual: { name: 'PC con 2 monitores', screens: two },
  triple: { name: 'PC con 3 monitores', screens: [{ x: 0.04, w: 0.68, h: 0.52 }, { x: 0.76, w: 0.68, h: 0.52 }, { x: 1.48, w: 0.68, h: 0.52 }] },
  studio: { name: 'Estación de edición: 2 monitores y parlantes', screens: [{ x: 0.3, w: 0.62, h: 0.56 }, { x: 0.98, w: 1.0, h: 0.78 }], speakers: true },
  review: { name: 'Monitor grande y audífonos', screens: [{ x: 0.42, w: 1.3, h: 0.8 }], headphones: true },
  docked: { name: 'Laptop con monitor externo', screens: [{ x: 0.2, w: 0.92 }], laptop: { x: 1.3, w: 0.7 } },
  laptop: { name: 'Laptop', screens: [], laptop: { x: 0.6, w: 0.85 } },
}
const RIG_OF = {
  default: 'ultrawide',
  'tom-dev': 'dual', 'tester-web': 'dual', 'betina-reviewer-qa-migraciones': 'dual',
  'betino-security': 'triple', 'tobby-devops': 'triple',
  video: 'studio', 'calidad-video': 'review', guionista: 'laptop',
  correo: 'laptop', 'jobi-empleos': 'laptop', taski: 'docked', timesheet: 'docked',
}
function rigOf(profile) {
  return RIGS[RIG_OF[profile]] || RIGS.docked
}

// Fixed team assignment; profiles not listed here go to GENERAL.
const TEAMS = [
  { id: 'dev', label: 'DESARROLLO Y QA', tint: '#60a5fa', members: ['tom-dev', 'tester-web', 'betina-reviewer-qa-migraciones'] },
  { id: 'av', label: 'AUDIOVISUAL', tint: '#f472b6', members: ['video', 'guionista', 'calidad-video'] },
  { id: 'sec', label: 'CIBERSEGURIDAD E INFRA', tint: '#f87171', members: ['betino-security', 'tobby-devops'] },
  { id: 'admin', label: 'ADMINISTRACIÓN Y GESTIÓN', tint: '#fbbf24', members: ['correo', 'timesheet', 'taski', 'jobi-empleos'] },
  { id: 'general', label: 'GENERAL', tint: '#94a3b8', members: [] },
]
function teamOf(profile) {
  if (profile === 'default') return { id: 'director', label: 'DIRECCIÓN' }
  return TEAMS.find((team) => team.members.includes(profile)) || TEAMS[TEAMS.length - 1]
}

// Two team areas per row, each with two desks per row. Only teams that have at
// least one visible profile get an area.
const POD_W = DESK_COL_SPACING + WORK_PAD
const POD_GAP = 1.7
function teamPods(profiles) {
  const present = TEAMS
    .map((team) => ({ team, ids: profiles.filter((id) => id !== 'default' && teamOf(id) === team) }))
    .filter(({ ids }) => ids.length)
  const pods = []
  const slots = {}
  let y = 0
  for (let r = 0; r < present.length; r += 2) {
    const pair = present.slice(r, r + 2)
    const d = Math.max(...pair.map(({ ids }) => (Math.ceil(ids.length / 2) - 1) * DESK_ROW_SPACING + WORK_PAD + 1.0))
    pair.forEach(({ team, ids }, col) => {
      const x = col * (POD_W + POD_GAP)
      const top = BACK_DEPTH + AISLE + y
      pods.push({ x, y: top, w: POD_W, d, label: team.label, tint: team.tint })
      ids.forEach((id, i) => {
        slots[id] = { x: x + 0.7 + (i % 2) * DESK_COL_SPACING, y: top + 1.1 + Math.floor(i / 2) * DESK_ROW_SPACING }
      })
    })
    y += d + POD_GAP
  }
  return { pods, slots, width: 2 * POD_W + POD_GAP, height: Math.max(0, y - POD_GAP) }
}

// World-space extents of the campus for `count` desks. Zones are plain
// rectangles {x, y, w, d} so drawing, placement and tests share the numbers.
function sceneLayout(entries) {
  const profiles = Array.isArray(entries) ? entries.map((e) => e.profile) : []
  const { cols, rows } = deskGrid(profiles.length)
  const teams = teamPods(profiles)
  const workW = teams.width
  const workH = Math.max(10, teams.height)
  const worldW = workW + AISLE + CAFE_W
  const workY = BACK_DEPTH + AISLE
  const loungeY0 = workY + workH + AISLE + 2.4
  const worldH = loungeY0 + FRONT_DEPTH
  const q = (worldW - 3 * AISLE) / 4
  const front = (i) => ({ x: i * (q + AISLE), y: loungeY0, w: q, d: FRONT_DEPTH })
  const zones = {
    director: { x: 0, y: 0, w: 6.5, d: BACK_DEPTH, label: 'DIRECCIÓN', tint: '#a78bfa' },
    meeting: { x: 7, y: 0, w: worldW - 7 - 6.5, d: BACK_DEPTH, label: 'SALA DE JUNTAS', tint: '#60a5fa' },
    servers: { x: worldW - 6, y: 0, w: 6, d: BACK_DEPTH, label: 'SERVIDORES', tint: '#34d399' },
    cafe: { x: workW + AISLE, y: workY, w: CAFE_W, d: workH, label: 'CAFETERÍA', tint: '#f59e0b' },
    lounge: { ...front(0), label: 'DESCANSO', tint: '#f472b6' },
    games: { ...front(1), label: 'SALA DE JUEGOS', tint: '#fb7185' },
    library: { ...front(2), label: 'BIBLIOTECA', tint: '#c4a484' },
    terrace: { ...front(3), label: 'TERRAZA', tint: '#4ade80' },
  }
  teams.pods.forEach((pod, i) => { zones['team' + i] = pod })
  return {
    slots: teams.slots,
    cols,
    rows,
    workW,
    workH,
    worldW,
    worldH,
    loungeY0,
    zones,
    projW: (worldW + worldH) * ISO_X,
    projH: (worldW + worldH) * ISO_Y + 3.0,
    lounge: { x: zones.lounge.x + 0.3, y: loungeY0 + 0.8 },
  }
}

// The default profile has the private office; everyone else sits with its team.
function slotFor(entries, index, L) {
  const profile = entries[index] && entries[index].profile
  return (profile !== 'default' && L.slots[profile]) || DIRECTOR_SLOT
}

// Where idle people hang out. `pose` picks the figure: sitting or standing.
function idleSpots(L) {
  const z = L.zones
  const at = (zone, dx, dy, pose, activity) => ({ x: zone.x + dx, y: zone.y + dy, pose, activity })
  const g = z.games, c = z.cafe
  return [
    at(z.lounge, 1.2, 2.2, 'sit', 'descansando'),
    at(g, g.w * 0.5 - 2.0, 2.6, 'stand', 'ping pong'),
    at(c, 1.8, 3.2, 'sit', 'tomando café'),
    at(z.library, 1.6, 3.6, 'sit', 'leyendo'),
    at(z.terrace, 2.0, 2.6, 'stand', 'tomando aire'),
    at(g, g.w * 0.5 + 2.0, 2.6, 'stand', 'ping pong'),
    at(c, 4.4, 3.2, 'sit', 'almorzando'),
    at(z.lounge, 4.0, 2.2, 'sit', 'charlando'),
    at(c, c.w - 2.0, 1.9, 'stand', 'en la cafetera'),
    at(g, g.w - 1.3, 5.3, 'stand', 'arcade'),
    at(c, 1.8, 6.6, 'sit', 'merendando'),
    at(z.terrace, z.terrace.w - 1.6, 4.4, 'stand', 'paseando'),
    at(z.library, z.library.w - 1.6, 3.6, 'sit', 'estudiando'),
    at(c, 4.4, 6.6, 'sit', 'tomando café'),
  ]
}

// Idle people rotate between spots every few minutes. Purely decorative: it
// does not claim the agent is doing anything.
const ROTATE_MS = 75000
function assignSpots(idle, L, nowMs) {
  const spots = idleSpots(L)
  const shift = Math.floor(nowMs / ROTATE_MS)
  return idle.map((item, k) => {
    const n = (k + shift) % spots.length
    const lap = Math.floor(k / spots.length)
    const spot = spots[n]
    return { ...item, spot: lap ? { ...spot, x: spot.x + 0.7 * lap, y: spot.y + 0.7 * lap } : spot }
  })
}

function deskSlot(index, cols) {
  const col = index % cols
  const row = Math.floor(index / cols)
  return {
    x: WORK_ORIGIN.x + col * DESK_COL_SPACING,
    y: WORK_ORIGIN.y + row * DESK_ROW_SPACING,
  }
}

function loungeSlot(index, total, lounge) {
  const t = total > 0 ? total : 1
  const angle = (index / t) * Math.PI * 2
  const r = 1.7
  return {
    x: lounge.x + 2.0 + Math.cos(angle) * r,
    y: lounge.y + 1.6 + Math.sin(angle) * r,
  }
}

// ---------------------------------------------------------------------------
// Hit testing.
//
// A desk is clickable, so the click handler needs the inverse of the frame
// projection. drawFrame hands back the transform it drew with (ox/oy/scale +
// the layout), and these helpers turn a CSS-pixel point back into a desk index.
// Pure functions — no canvas, no DOM — so they are unit-testable.
// ---------------------------------------------------------------------------
const DESK_W = 2.2        // desk footprint (x)
const DESK_D = 1.1        // desk footprint (y)
const DESK_H = 1.6        // desk + monitor + name label, for the click target

// Screen-space (CSS px) bounding box of one desk's clickable volume.
function deskHitBox(slot, ox, oy, scale) {
  let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity
  for (const dx of [0, DESK_W]) {
    for (const dy of [0, DESK_D]) {
      for (const dz of [0, DESK_H]) {
        const [px, py] = iso(slot.x + dx, slot.y + dy, dz, scale)
        const sx = ox + px
        const sy = oy + py
        if (sx < x0) x0 = sx
        if (sx > x1) x1 = sx
        if (sy < y0) y0 = sy
        if (sy > y1) y1 = sy
      }
    }
  }
  return { x0, y0, x1, y1 }
}

// Which desk is under (px, py) in CSS px? Boxes overlap in an isometric scene,
// so among the hits pick the FRONT-most one (largest slot.x + slot.y, the order
// drawFrame paints in), which is the desk the user actually sees on top.
function hitTestDesks(entries, frame, px, py) {
  if (!frame || !Array.isArray(entries)) return -1
  const { ox, oy, scale, layout } = frame
  let bestIndex = -1
  let bestDepth = -Infinity
  for (let i = 0; i < entries.length; i++) {
    const slot = slotFor(entries, i, layout)
    const box = deskHitBox(slot, ox, oy, scale)
    if (px < box.x0 || px > box.x1 || py < box.y0 || py > box.y1) continue
    const depth = slot.x + slot.y
    if (depth > bestDepth) {
      bestDepth = depth
      bestIndex = i
    }
  }
  return bestIndex
}

// ---------------------------------------------------------------------------
// Palette that FOLLOWS the Hermes global theme. buildPalette reads the app's
// --ui-bg each frame and picks a light or dark scene palette from its
// luminance, so toggling Hermes's theme flips the office automatically.
// getComputedStyle also supplies the accent color.
// ---------------------------------------------------------------------------
function buildPalette(canvas) {
  const cs = getComputedStyle(canvas)
  const accentDark = (cs.getPropertyValue('--ui-accent') || '#4c9aff').trim() || '#4c9aff'
  const accentLight = (cs.getPropertyValue('--ui-accent') || '#2563eb').trim() || '#2563eb'
  // FOLLOW THE HOST THEME via the definitive signal: Hermes toggles a `.dark`
  // class on document.documentElement (:root.dark in styles.css, Tailwind
  // darkMode:class). No color parsing / luminance guessing needed.
  let isDark = true
  try {
    isDark = document.documentElement.classList.contains('dark')
  } catch (e) {
    isDark = true
  }
  const isLight = !isDark
  if (isLight) {
    return {
      mode: 'light',
      bg: '#f4f5f7',
      stroke: '#c9ced6',
      textSec: '#3a3f45',
      textTer: '#6b7280',
      textQuat: '#9aa1ab',
      accent: accentLight,
      // Floor overlays: dark-tinted rgba on light bg so zones read.
      floorWorkFill: 'rgba(20, 24, 32, 0.05)',
      floorLoungeFill: 'rgba(20, 24, 32, 0.09)',
      // Furniture (lighter greys for chair + monitor body on light bg).
      chairTop: '#c3c8d0',
      chairBackTop: '#cfd4dc',
      chairPost: '#9aa1ab',
      chairBase: '#aeb4be',
      monitorShell: '#c6cbd3',
      keyboard: '#b6bcc6',
      deskWood: '#c9a876',
      screenOff: '#dfe3e8',
      screenOffGlow: '#e8ecf1',
      // Screen ON base/glow — cool but LIGHT-tinted so the terminal-green
      // content still reads and the monitor doesn't look muddy on the light bg.
      screenOnBase: '#b7ccd4',
      screenOnGlow: '#cfe0e6',
      stool: '#b0b6c0',
      // Screen-on green (slightly darker on light bg for contrast).
      screenGreenBusy: '#1f9d57',
      screenGreenIdle: '#178a49',
      // Name pill: light with subtle border and dark text.
      pillColor: 'rgba(255, 255, 255, 0.85)',
      pillBorder: 'rgba(0, 0, 0, 0.15)',
      offlineNameColor: '#9aa1ab',
      // Figure tones (skin/hair/trousers are neutral so the profile-colored
      // clothes still carry identity; only the person is ever profile-hued).
      skin: '#f2c69d',
      skinShadow: '#cf9a63',
      hair: '#3b2c22',
      hairLit: '#5b4433',
      trouser: '#7d879a',
      shoe: '#40464f',
      shadowInk: '#232a36',
    }
  }
  // DARK (default; keeps existing look).
  const cs2 = cs
  return {
    mode: 'dark',
    bg: ((cs2.getPropertyValue('--ui-bg') || '#0b0d10').trim() || '#0b0d10'),
    stroke: '#2a2f36',
    textSec: '#c8ccd1',
    textTer: '#8b9098',
    textQuat: '#5b6169',
    accent: accentDark,
    floorWorkFill: rgba(accentDark, 0.04),
    floorLoungeFill: rgba(accentDark, 0.07),
    chairTop: '#3a3f45',
    chairBackTop: '#43484e',
    chairPost: '#22262b',
    chairBase: '#2a2f36',
    monitorShell: '#2f353d',
    keyboard: '#3c434c',
    deskWood: '#9c7a52',
    screenOff: '#151719',
    screenOffGlow: '#1c1f22',
    screenOnBase: '#263d47',
    screenOnGlow: '#2f4a55',
    stool: '#2c3035',
    screenGreenBusy: '#39ff88',
    screenGreenIdle: '#2fbf6a',
    pillColor: 'rgba(8, 10, 14, 0.9)',
    pillBorder: null,
    offlineNameColor: '#5a5f66',
    // Figure tones — see the light-mode note above.
    skin: '#e9b98f',
    skinShadow: '#a9713f',
    hair: '#241d1a',
    hairLit: '#3f342a',
    trouser: '#39414e',
    shoe: '#22262c',
    shadowInk: '#000000',
  }
}

// Accent outline on the floor under the SELECTED desk, so a click has visible
// feedback. Drawn before the desks so it reads as a mat, not a box.
function drawSelection(c, ox, oy, scale, slot, accent) {
  const pad = 0.28
  const corners = [
    [slot.x - pad, slot.y - pad],
    [slot.x + DESK_W + pad, slot.y - pad],
    [slot.x + DESK_W + pad, slot.y + DESK_D + pad],
    [slot.x - pad, slot.y + DESK_D + pad],
  ]
  c.save()
  c.beginPath()
  corners.forEach(([x, y], i) => {
    const [px, py] = iso(x, y, 0.02, scale)
    if (i === 0) c.moveTo(ox + px, oy + py)
    else c.lineTo(ox + px, oy + py)
  })
  c.closePath()
  // Never parse the accent (it can be an oklch()/color-mix() expression the
  // canvas will not accept) — modulate alpha on the color itself.
  c.globalAlpha = 0.16
  c.fillStyle = accent
  c.fill()
  c.globalAlpha = 0.9
  c.strokeStyle = accent
  c.lineWidth = 2.5
  c.stroke()
  c.restore()
}

// ---------------------------------------------------------------------------
// Campus furniture. Every builder pushes {depth, draw} so the whole office is
// painted back-to-front in one sorted pass.
// ---------------------------------------------------------------------------
const UI_FONT = 'px system-ui, -apple-system, "Segoe UI", sans-serif'

function campusItems(env) {
  const { c, ox, oy, scale, L, P, tSec, entries } = env
  const items = []
  const add = (x, y, draw) => items.push({ depth: x + y, draw })
  const box = (x, y, z, w, d, h, ink, opts) => drawIsoBoxSoft(c, ox, oy, x, y, z, w, d, h, scale, ink, opts)
  const cyl = (x, y, z0, z1, r, ink) => drawCylinder(c, ox, oy, x, y, z0, z1, r, scale, ink)
  const disc = (x, y, z, r, ink) => drawIsoDiscSoft(c, ox, oy, x, y, z, r, scale, ink)
  const pt = (x, y, z) => screenPt(ox, oy, x, y, z, scale)
  const block = (x, y, z, w, d, h, ink) => add(x + w / 2, y + d / 2, () => box(x, y, z, w, d, h, ink))
  const plant = (x, y) => add(x, y, () => {
    cyl(x, y, 0, 0.4, 0.24, '#8a5a3c')
    cyl(x, y, 0.4, 0.8, 0.1, '#2f6b3f')
    for (const [dx, dy, dz, r] of [[-0.16, 0, 0.85, 0.26], [0.16, -0.05, 1.0, 0.24], [0, 0.1, 1.2, 0.22]]) {
      const [sx, sy] = pt(x + dx, y + dy, dz)
      fillEllipse(c, sx, sy, r * scale, r * scale * 0.85, dz > 1 ? '#4a9d5b' : '#38834a')
    }
  })
  const table = (x, y, r) => add(x, y, () => {
    cyl(x, y, 0, 0.5, 0.07, P.chairPost)
    cyl(x, y, 0.5, 0.57, r, P.deskWood)
  })
  // Text painted on an upright screen facing +y.
  const screen = (x, y, z, w, h, lines) => add(x + w / 2, y + 0.1, () => {
    box(x, y, z, w, 0.1, h, '#1b2430')
    const [ax, ay] = pt(x + 0.15, y + 0.1, z + h - 0.12)
    const step = w > 0 ? (w * ISO_Y * scale) / (w * ISO_X * scale) : 0
    c.save()
    // Shear the text onto the screen's slanted front face.
    c.setTransform(c.getTransform().translate(ax, ay).multiply(new DOMMatrix([1, step, 0, 1, 0, 0])))
    const fontPx = Math.max(6, Math.min(scale * 0.34, (h * scale * 0.8) / lines.length))
    c.font = '600 ' + fontPx + UI_FONT
    c.textBaseline = 'top'
    c.textAlign = 'left'
    lines.forEach(([text, ink], i) => {
      c.fillStyle = ink
      c.fillText(text, 0, i * fontPx * 1.15, w * ISO_X * scale * 0.95)
    })
    c.restore()
  })
  const z = L.zones

  // Director office: bookshelf, visitor chairs, rug-side plant.
  for (let i = 0; i < 3; i++) block(0.2, 0.3 + i * 1.3, 0, 0.5, 1.2, 1.7 - (i % 2) * 0.25, '#7a5533')
  plant(5.6, 0.7)
  plant(0.7, 5.2)
  table(4.9, 4.2, 0.5)
  add(4.0, 4.2, () => { cyl(4.0, 4.2, 0, 0.45, 0.3, P.stool) })
  add(5.8, 4.2, () => { cyl(5.8, 4.2, 0, 0.45, 0.3, P.stool) })

  // Meeting room: long table, chairs, live dashboard on the back wall.
  const m = z.meeting
  const tw = Math.max(3, m.w - 3)
  const tx = m.x + (m.w - tw) / 2
  block(tx, 2.6, 0.55, tw, 1.6, 0.12, P.deskWood)
  for (const fx of [0.3, tw - 0.5]) block(tx + fx, 3.2, 0, 0.2, 0.4, 0.55, P.chairPost)
  const seats = Math.floor(tw / 1.2)
  for (let i = 0; i < seats; i++) {
    const x = tx + 0.6 + i * 1.2
    for (const y of [2.0, 4.8]) add(x, y, () => {
      cyl(x, y, 0, 0.42, 0.28, P.chairTop)
      box(x - 0.25, y < 3 ? y - 0.3 : y + 0.2, 0.4, 0.5, 0.1, 0.55, P.chairBackTop)
    })
  }
  const st = summarize(entries)
  screen(m.x + m.w / 2 - 2.6, 0.15, 0.9, 5.2, 1.7, [
    ['TABLERO DEL EQUIPO', '#e5e7eb'],
    [st.busy + ' trabajando  ·  ' + (st.online - st.busy) + ' en pausa  ·  ' + (entries.length - st.online) + ' fuera', '#86efac'],
    [formatCompact(st.tokens) + ' tokens  ·  $' + st.cost.toFixed(2), '#fcd34d'],
  ])

  // Server room: one rack light per profile (green working, amber idle, grey off).
  const s = z.servers
  const racks = Math.max(1, Math.ceil(entries.length / 6))
  for (let r = 0; r < racks; r++) {
    const x = s.x + 0.6 + r * 1.3
    add(x + 0.5, 1.6, () => {
      box(x, 0.8, 0, 1.0, 1.2, 2.1, '#2b313b')
      entries.slice(r * 6, r * 6 + 6).forEach((e, i) => {
        const [lx, ly] = pt(x + 0.3, 2.0, 1.85 - i * 0.29)
        const blink = e.busy ? 0.55 + 0.45 * Math.sin(tSec * 6 + i + r) : 1
        c.save()
        c.globalAlpha = blink
        fillEllipse(c, lx, ly, scale * 0.07, scale * 0.07, e.busy ? '#4ade80' : e.online ? '#fbbf24' : '#6b7280')
        c.restore()
      })
    })
  }
  block(s.x + 0.6, 4.3, 0, 2.2, 0.8, 0.7, P.monitorShell)

  // Cafeteria: counter with coffee machine, fridge, tables.
  const f = z.cafe
  block(f.x + 0.5, f.y + 0.3, 0, f.w - 2.6, 0.8, 0.85, '#8b6b4a')
  add(f.x + f.w - 2.4, f.y + 1.2, () => {
    box(f.x + f.w - 3.2, f.y + 0.45, 0.85, 0.7, 0.5, 0.6, '#b91c1c')
    for (let i = 0; i < 3; i++) {
      const [sx, sy] = pt(f.x + f.w - 2.85, f.y + 0.7, 1.55 + ((tSec * 0.35 + i / 3) % 1) * 0.6)
      c.save()
      c.globalAlpha = 0.25
      fillEllipse(c, sx, sy, scale * 0.08, scale * 0.08, '#ffffff')
      c.restore()
    }
  })
  block(f.x + f.w - 1.3, f.y + 0.3, 0, 0.9, 0.9, 2.0, '#cbd5e1')
  for (const [dx, dy] of [[3.0, 3.9], [5.6, 3.9], [3.0, 7.3], [5.6, 7.3]]) table(f.x + dx, f.y + dy, 0.55)
  plant(f.x + f.w - 0.7, f.y + f.d - 0.7)

  // Games: ping pong table with a bouncing ball, foosball, arcade cabinet.
  const g = z.games
  const px = g.x + g.w / 2 - 1.3
  const py = g.y + 2.0
  add(px + 1.3, py + 0.7, () => {
    for (const fx of [0.15, 2.35]) for (const fy of [0.1, 1.1]) cyl(px + fx, py + fy, 0, 0.62, 0.05, P.chairPost)
    box(px, py, 0.62, 2.6, 1.3, 0.08, '#15803d')
    box(px + 1.28, py, 0.7, 0.04, 1.3, 0.18, '#e5e7eb')
    const playing = env.players >= 2
    const u = playing ? Math.abs(((tSec * 0.8) % 2) - 1) : 0.2
    const [bx, by] = pt(px + 0.2 + u * 2.2, py + 0.65, 0.78 + (playing ? Math.abs(Math.sin(tSec * 5)) * 0.3 : 0))
    fillEllipse(c, bx, by, scale * 0.07, scale * 0.07, '#fde047')
  })
  add(g.x + 2.0, g.y + 5.3, () => {
    box(g.x + 0.8, g.y + 4.7, 0.45, 1.8, 1.1, 0.4, '#92400e')
    box(g.x + 0.95, g.y + 4.85, 0.85, 1.5, 0.8, 0.04, '#166534')
    for (const fx of [1.0, 2.3]) cyl(g.x + fx, g.y + 5.25, 0, 0.45, 0.08, P.chairPost)
  })
  add(g.x + g.w - 0.9, g.y + 4.4, () => {
    box(g.x + g.w - 1.4, g.y + 3.9, 0, 0.9, 0.8, 1.9, '#4338ca')
    box(g.x + g.w - 1.28, g.y + 4.7, 0.95, 0.66, 0.05, 0.6, ['#22d3ee', '#f472b6', '#a3e635'][Math.floor(tSec) % 3])
  })

  // Library: tall shelves with coloured spines and a reading table.
  const b = z.library
  const inks = ['#ef4444', '#3b82f6', '#22c55e', '#eab308', '#a855f7']
  for (let n = 0; n < 2; n++) {
    const x = b.x + 0.5 + n * (b.w / 2)
    const w = b.w / 2 - 0.9
    add(x + w / 2, b.y + 0.6, () => {
      box(x, b.y + 0.3, 0, w, 0.5, 1.9, '#6b4b2a')
      for (let row = 0; row < 3; row++) for (let i = 0; i * 0.22 < w - 0.3; i++) {
        box(x + 0.12 + i * 0.22, b.y + 0.8, 0.15 + row * 0.6, 0.16, 0.04, 0.4, inks[(i + row + n) % 5], { edge: false })
      }
    })
  }
  table(b.x + b.w / 2, b.y + 4.4, 0.8)

  // Terrace: tree, benches, plants.
  const t = z.terrace
  add(t.x + t.w - 1.6, t.y + 1.8, () => {
    cyl(t.x + t.w - 1.6, t.y + 1.8, 0, 1.2, 0.16, '#7c5a3a')
    for (const [dz, r] of [[1.5, 0.85], [2.05, 0.65], [2.5, 0.4]]) {
      const [sx, sy] = pt(t.x + t.w - 1.6, t.y + 1.8, dz)
      fillEllipse(c, sx, sy, r * scale, r * scale * 0.75, dz > 2 ? '#4ade80' : '#22a355')
    }
  })
  block(t.x + 0.9, t.y + 5.2, 0, 2.2, 0.6, 0.45, '#a16207')
  plant(t.x + 0.6, t.y + 0.7)
  plant(t.x + t.w - 0.6, t.y + t.d - 0.6)

  // Reception strip plant and lounge plant.
  plant(z.lounge.x + 0.5, z.lounge.y + 0.5)
  plant(0.5, z.lounge.y - 0.8)

  // Low glass walls on the back and left edge of each room, in short segments
  // so people in front of or behind them sort correctly.
  const wall = (x0, y0, x1, y1, tint) => {
    const n = Math.ceil(Math.max(x1 - x0, y1 - y0))
    for (let i = 0; i < n; i++) {
      const a = [x0 + (x1 - x0) * (i / n), y0 + (y1 - y0) * (i / n)]
      const d = [x0 + (x1 - x0) * ((i + 1) / n), y0 + (y1 - y0) * ((i + 1) / n)]
      items.push({ depth: (a[0] + a[1] + d[0] + d[1]) / 2 - 0.3, draw: () => {
        const h = 1.1
        const quad = [pt(a[0], a[1], 0), pt(d[0], d[1], 0), pt(d[0], d[1], h), pt(a[0], a[1], h)]
        c.save()
        c.globalAlpha = 0.13
        figurePoly(c, quad, tint)
        c.globalAlpha = 0.7
        c.strokeStyle = tint
        c.lineWidth = 2
        c.beginPath(); c.moveTo(...quad[3]); c.lineTo(...quad[2]); c.stroke()
        c.restore()
      } })
    }
  }
  for (const key of ['director', 'meeting', 'servers', 'cafe', 'games', 'library']) {
    const r = z[key]
    wall(r.x, r.y, r.x + r.w, r.y, r.tint)
    wall(r.x, r.y, r.x, r.y + r.d, r.tint)
  }
  return items
}

// ---- Life: walking, chatter, pets. All decorative except delegation planes. ----
const WALK_SPEED = 2.4 // world units per second

// Position along from -> corridor -> corridor -> to after `dist` units, or null once there.
function walkPoint(from, to, corridorY, dist) {
  const path = [[from.x, from.y], [from.x, corridorY], [to.x, corridorY], [to.x, to.y]]
  let left = Math.max(0, dist)
  for (let i = 0; i < path.length - 1; i++) {
    const [ax, ay] = path[i], [bx, by] = path[i + 1]
    const len = Math.hypot(bx - ax, by - ay)
    if (left < len) return { x: ax + (bx - ax) * (left / len), y: ay + (by - ay) * (left / len) }
    left -= len
  }
  return null
}

// Each idle person leaves a bit after the previous one, so they do not march together.
function withWalking(idle, L, nowMs) {
  const before = assignSpots(idle, L, nowMs - ROTATE_MS)
  const elapsed = (nowMs % ROTATE_MS) / 1000
  return idle.map((item, k) => {
    const from = before[k].spot, to = item.spot
    const at = walkPoint(from, to, L.loungeY0 - 1.2, (elapsed - (k % 6) * 2.5) * WALK_SPEED)
    if (!at) return item
    const waiting = elapsed < (k % 6) * 2.5
    return { ...item, spot: waiting ? from : { ...at, pose: 'stand', activity: 'caminando', walking: true } }
  })
}

const CHATTER = {
  'ping pong': ['¡Punto!', '¡Revancha!', '10 a 9'],
  'tomando café': ['☕ Qué rico', 'Uno más y sigo', '☕'],
  'almorzando': ['🍲 Buen provecho', '¿Ya almorzaste?'],
  'en la cafetera': ['☕ ¿Alguien más?', 'Se acabó el café'],
  'merendando': ['🍪', '¿Quieres una?'],
  'descansando': ['😌', 'Cinco minutitos'],
  'charlando': ['¿Viste el deploy?', 'Jajaja', '¿Qué tal el finde?'],
  'leyendo': ['📖', 'Interesante…'],
  'estudiando': ['🤓', 'Ya entendí'],
  'tomando aire': ['🌿 Qué buen día', '😎'],
  'paseando': ['🎵', 'Estiro las piernas'],
  'arcade': ['🕹️ ¡Récord!', 'Una ficha más'],
  'caminando': ['Voy', '👋'],
  'en reunión': ['Te lo delego', 'Anotado 📝', '¿Plazo?'],
  'en servidores': ['Revisando logs', '🔧', 'Todo en verde'],
  'investigando': ['🔎', 'Buscando…', 'Lo encontré'],
}

function bubble(c, x, y, text, P) {
  c.save()
  c.font = '10' + UI_FONT
  c.textAlign = 'center'
  drawNameBadge(c, text, x, y, {
    fontPx: 10, textColor: P.mode === 'light' ? '#111827' : '#f9fafb',
    borderColor: P.accent, pillColor: P.mode === 'light' ? '#ffffff' : '#334155', full: true,
  })
  figurePoly(c, [[x - 4, y + 7], [x + 4, y + 7], [x, y + 12]], P.accent)
  c.restore()
}

function drawPet(env, kind, nowMs) {
  const { c, ox, oy, scale, L, tSec } = env
  const y = L.loungeY0 - (kind === 'dog' ? 1.4 : 0.9)
  const span = L.worldW - 2
  const speed = kind === 'dog' ? 1.3 : 0.7
  const lap = ((nowMs / 1000) * speed) % (span * 2)
  const x = 1 + (lap < span ? lap : span * 2 - lap)
  const dir = lap < span ? 1 : -1
  return { depth: x + y, draw: () => {
    const at = (dx, z) => screenPt(ox, oy, x + dx, y, z, scale)
    if (kind === 'robot') {
      drawCylinder(c, ox, oy, x, y, 0, 0.22, 0.36, scale, '#475569')
      const [lx, ly] = at(0, 0.25)
      fillEllipse(c, lx, ly, scale * 0.08, scale * 0.06, Math.sin(tSec * 5) > 0 ? '#22d3ee' : '#0e7490')
      return
    }
    const trot = Math.sin(tSec * 9) * 0.07
    for (const [dx, sw] of [[-0.22, trot], [0.22, -trot]]) {
      drawLimb(c, at(dx, 0.3), at(dx + sw, 0.02), scale * 0.09, '#a16207')
    }
    drawCylinder(c, ox, oy, x, y, 0.22, 0.46, 0.24, scale, '#d97706')
    drawLimb(c, at(-0.26 * dir, 0.42), at(-0.46 * dir, 0.62 + Math.sin(tSec * 12) * 0.1), scale * 0.08, '#d97706')
    const [hx, hy] = at(0.3 * dir, 0.6)
    fillEllipse(c, hx, hy, scale * 0.18, scale * 0.16, '#f59e0b')
    for (const ear of [-1, 1]) fillEllipse(c, hx + ear * scale * 0.13, hy - scale * 0.1, scale * 0.06, scale * 0.11, '#92400e')
    fillEllipse(c, hx + dir * scale * 0.09, hy, scale * 0.035, scale * 0.035, '#111827')
  } }
}

// Chatter, typing symbols, delegation planes, night light and the clock.
function drawLife(env, idle, nowMs) {
  const { c, ox, oy, scale, L, P, tSec, entries } = env
  const hour = new Date(nowMs).getHours()
  const night = hour >= 18 || hour < 6
  if (night) {
    c.save()
    c.fillStyle = 'rgba(12, 18, 48, 0.28)'
    c.fillRect(0, 0, c.canvas.width, c.canvas.height)
    c.globalCompositeOperation = 'lighter'
    entries.forEach((entry, i) => {
      if (!entry.busy) return
      const slot = slotFor(entries, i, L)
      const [x, y] = screenPt(ox, oy, slot.x + DESK_W / 2, slot.y + 0.6, 1.0, scale)
      const g = c.createRadialGradient(x, y, 0, x, y, scale * 1.9)
      g.addColorStop(0, 'rgba(255, 200, 110, 0.20)')
      g.addColorStop(1, 'rgba(255, 200, 110, 0)')
      fillEllipse(c, x, y, scale * 1.9, scale * 1.4, g)
    })
    c.restore()
  }
  // Floating code symbols over people who are really working.
  c.save()
  c.font = '700 ' + Math.max(9, scale * 0.3) + UI_FONT
  c.textAlign = 'center'
  entries.forEach((entry, i) => {
    if (!entry.busy) return
    const spot = env.away.get(i)
    const slot = spot ? { x: spot.x - 1.5, y: spot.y - 0.3 } : slotFor(entries, i, L)
    const phase = (tSec * 0.45 + posePhase(entry.profile)) % 1
    const [x, y] = screenPt(ox, oy, slot.x + 1.5, slot.y + 0.3, 1.6 + phase * 1.1, scale)
    c.globalAlpha = 1 - phase
    c.fillStyle = profileColor(entry.profile) || P.accent
    c.fillText(['{ }', '</>', '✓', '⚡'][(Math.floor(tSec * 0.45 + posePhase(entry.profile)) + i) % 4], x, y)
  })
  c.restore()
  // Real data: a paper plane from Hermes to each agent running a delegation.
  const boss = entries.findIndex((e) => e.profile === 'default')
  if (boss >= 0) {
    const a = slotFor(entries, boss, L)
    entries.forEach((entry, i) => {
      if (!(entry.delegated_sessions > 0) || i === boss) return
      const there = env.away.get(i)
      const b = there ? { x: there.x - 1, y: there.y - 0.5 } : slotFor(entries, i, L)
      const u = (tSec * 0.35 + i * 0.17) % 1
      const [x, y] = screenPt(ox, oy, a.x + 1 + (b.x - a.x) * u, a.y + 0.5 + (b.y - a.y) * u,
        1.8 + Math.sin(u * Math.PI) * 2.4, scale)
      const k = scale * 0.22
      figurePoly(c, [[x + k, y], [x - k, y - k * 0.7], [x - k * 0.45, y]], '#ffffff')
      figurePoly(c, [[x + k, y], [x - k * 0.45, y], [x - k * 0.8, y + k * 0.55]], '#cbd5e1')
    })
  }
  // One or two people talking at a time.
  const turn = Math.floor(nowMs / 4000)
  if (idle.length) {
    for (const n of new Set([turn % idle.length, (turn * 7 + 3) % idle.length])) {
      const { spot, entry } = idle[n]
      const lines = CHATTER[spot.activity] || ['👋']
      const [x, y] = screenPt(ox, oy, spot.x, spot.y, spot.pose === 'stand' ? 2.0 : 1.7, scale)
      bubble(c, x, y - 28, lines[(turn + Math.floor(posePhase(entry.profile) * 10)) % lines.length], P)
    }
  }
  const [wx, wy] = screenPt(ox, oy, L.zones.meeting.x + L.zones.meeting.w - 0.9, 0.2, 2.5, scale)
  c.save()
  c.font = '700 11' + UI_FONT
  c.textAlign = 'center'
  drawNameBadge(c, (night ? '🌙 ' : '☀️ ') + new Date(nowMs).toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' }), wx, wy, {
    fontPx: 11, textColor: P.textSec, borderColor: P.pillBorder, pillColor: P.pillColor, full: true,
  })
  c.restore()
}

// ---- Where a working agent is, from the category of its latest tool. ----
const DESK_ACTIVITY = 'desk'
function workRoom(entry) {
  if (!entry.busy) return DESK_ACTIVITY
  if (entry.delegated_sessions > 0 || entry.activity === 'meeting') return 'meeting'
  if (entry.activity === 'servers') return 'servers'
  // A terminal is ordinary desk work for developers; for infra/security it is the server room.
  if (entry.activity === 'ops') return ['sec', 'director'].includes(teamOf(entry.profile).id) ? 'servers' : DESK_ACTIVITY
  if (entry.activity === 'library') return 'library'
  return DESK_ACTIVITY
}

function roomSpot(room, n, L) {
  const z = L.zones[room]
  if (room === 'meeting') {
    const tw = Math.max(3, z.w - 3)
    const seats = Math.floor(tw / 1.2)
    const x = z.x + (z.w - tw) / 2 + 0.6 + (n % seats) * 1.2
    return { x, y: Math.floor(n / seats) % 2 ? 2.0 : 4.8, pose: 'sit', activity: 'en reunión' }
  }
  if (room === 'servers') return { x: z.x + 1.2 + (n % 4) * 1.2, y: 3.0 + Math.floor(n / 4), pose: 'stand', activity: 'en servidores' }
  return { x: z.x + 1.0 + (n % 4) * 1.1, y: z.y + 5.4 + Math.floor(n / 4) * 0.6, pose: 'sit', activity: 'investigando' }
}

// Working agents walk between their desk and the room instead of teleporting.
const walkers = new Map()
function workMoves(entries, L, nowMs) {
  const counts = {}
  const out = new Map()
  entries.forEach((entry, i) => {
    if (!entry.busy) { walkers.delete(entry.profile); return }
    const room = workRoom(entry)
    const slot = slotFor(entries, i, L)
    const goal = room === DESK_ACTIVITY
      ? { x: slot.x + 0.6, y: slot.y + 1.2 }
      : roomSpot(room, (counts[room] = (counts[room] || 0) + 1) - 1, L)
    const last = walkers.get(entry.profile) || { x: goal.x, y: goal.y, t: nowMs }
    const dx = goal.x - last.x, dy = goal.y - last.y, dist = Math.hypot(dx, dy)
    const step = WALK_SPEED * Math.min(1, (nowMs - last.t) / 1000)
    const arrived = dist <= step + 0.01
    const at = arrived ? { x: goal.x, y: goal.y } : { x: last.x + (dx / dist) * step, y: last.y + (dy / dist) * step }
    walkers.set(entry.profile, { ...at, t: nowMs })
    if (!arrived) out.set(i, { ...at, pose: 'stand', activity: 'caminando', walking: true })
    else if (room !== DESK_ACTIVITY) out.set(i, goal)
  })
  return out
}

// A standing figure for people playing, at the coffee machine or outdoors.
function drawStandingAvatar(c, ox, oy, scale, spot, entry, index, tSec, palette) {
  const { P, accent } = palette
  const pcolor = profileColor(entry.profile) || accent
  const phase = posePhase(entry.profile) * 6.28
  const sway = 0.04 * Math.sin(tSec * 2 + phase)
  const { x, y } = spot
  const project = (p) => screenPt(ox, oy, ...p, scale)
  const legW = Math.max(1.5, 0.17 * scale)
  const armW = Math.max(1.4, 0.145 * scale)
  softShadow(c, ox, oy, x, y, 0.55, scale, P.shadowInk, 0.28)
  for (const side of [-1, 1]) {
    const step = spot.walking ? Math.sin(tSec * 8 + phase) * 0.22 * side : 0
    drawLimb(c, project([x + side * 0.14, y, 0.72]), project([x + side * 0.17 + step, y + 0.02, 0.04 + Math.max(0, step) * 0.3]), legW, P.trouser)
  }
  const top = 1.38 + 0.008 * Math.sin(tSec * 1.3 + phase)
  drawFigureTorso(c, ox, oy, x, y, 0.72, top, 0.26, scale, pcolor, P.trouser)
  const playing = spot.activity === 'ping pong' || spot.activity === 'arcade'
  for (const side of [-1, 1]) {
    const shoulder = [x + side * 0.25, y, top - 0.08]
    const lift = playing && side > 0
    const hand = [x + side * 0.34, y + (lift ? 0.3 + sway * 3 : 0.04), lift ? 0.98 : 0.68]
    const elbow = [x + side * 0.36, y + (lift ? 0.1 : 0), 0.98]
    drawPoseArm(c, project, shoulder, elbow, hand, armW, shade(pcolor, -0.18), P.skin)
  }
  drawFigureBand(c, ox, oy, x, y, top - 0.03, top + 0.11, 0.105, scale, P.skin)
  const [hx, hy] = project([x, y, top + 0.37])
  drawHead(c, hx, hy, 0.26 * scale, {
    skin: P.skin, skinShadow: P.skinShadow, hair: P.hair, hairLit: P.hairLit,
    facing: LOUNGE_FACING, blink: Math.sin(tSec * 1.4 + index * 2.1) > 0.965 ? 0.14 : 1,
  })
  c.save()
  c.font = '10' + UI_FONT
  c.textAlign = 'center'
  drawNameBadge(c, profileName(entry), hx, hy - 0.26 * scale - 8, {
    fontPx: 10, textColor: nameInk(pcolor, P), borderColor: P.pillBorder, pillColor: P.pillColor,
  })
  c.restore()
}

function drawZones(c, ox, oy, scale, L, P) {
  for (const zone of Object.values(L.zones)) {
    c.save()
    c.globalAlpha = P.mode === 'light' ? 0.16 : 0.11
    drawFloor(c, ox, oy, zone.x, zone.y, zone.w, zone.d, scale, { fill: zone.tint, stroke: zone.tint })
    c.restore()
    if (!TEAMS.some((t) => t.label === zone.label)) continue
    const fontPx = Math.max(8, Math.min(13, scale * 0.36))
    const [x, y] = screenPt(ox, oy, zone.x + zone.w - 0.3, zone.y + zone.d - 0.3, 0, scale)
    c.save()
    c.font = '700 ' + fontPx + UI_FONT
    c.textAlign = 'center'
    drawNameBadge(c, zone.label, x, y, {
      fontPx, textColor: P.mode === 'light' ? shade(zone.tint, -0.55) : zone.tint,
      borderColor: zone.tint, pillColor: P.pillColor, full: true,
    })
    c.restore()
  }
}

// Zone names go on top of everything, along each room's front edge.
function drawZoneLabels(c, ox, oy, scale, L, P) {
  const fontPx = Math.max(8, Math.min(13, scale * 0.36))
  c.save()
  c.font = '700 ' + fontPx + UI_FONT
  c.textAlign = 'center'
  for (const zone of Object.values(L.zones)) {
    // Rooms are named above their back wall; open areas on their outer edge.
    const open = ['DESCANSO', 'SALA DE JUEGOS', 'BIBLIOTECA', 'TERRAZA'].includes(zone.label)
    if (TEAMS.some((t) => t.label === zone.label)) continue
    const [x, y] = open
        ? screenPt(ox, oy, zone.x + zone.w / 2, zone.y + zone.d, 0, scale)
        : screenPt(ox, oy, zone.x + (zone.label === 'SALA DE JUNTAS' ? 1.0 : zone.w / 2), zone.y, 2.3, scale)
    drawNameBadge(c, zone.label, x, y, {
      fontPx, textColor: P.mode === 'light' ? shade(zone.tint, -0.55) : zone.tint,
      borderColor: zone.tint, pillColor: P.pillColor, full: true,
    })
  }
  c.restore()
}

// ---------------------------------------------------------------------------
// Frame draw.
// ---------------------------------------------------------------------------
function drawFrame(canvas, c, entries, tSec, selectedIndex, view) {
  if (!Array.isArray(entries)) entries = []
  const P = buildPalette(canvas)
  const bg = P.bg
  const stroke = P.stroke
  const textSec = P.textSec
  const textTer = P.textTer
  const textQuat = P.textQuat
  const accent = P.accent

  const dpr = Math.max(1, Math.min(3, window.devicePixelRatio || 1))
  const cssW = canvas.clientWidth || 640
  const cssH = canvas.clientHeight || 400

  c.setTransform(1, 0, 0, 1, 0, 0)
  c.clearRect(0, 0, canvas.width, canvas.height)
  c.scale(dpr, dpr)

  // Background
  c.fillStyle = bg
  c.fillRect(0, 0, cssW, cssH)

  // Size the scene for THIS many desks, then fit it (and apply the user's zoom +
  // pan) into the canvas. frameTransform is pure so the wheel handler computes
  // the identical transform.
  const L = sceneLayout(entries)
  const T = frameTransform(
    cssW,
    cssH,
    L,
    view ? view.zoom : 1,
    view ? view.panX : 0,
    view ? view.panY : 0,
  )
  const ox = T.ox
  const oy = T.oy
  const scale = T.scale

  drawZones(c, ox, oy, scale, L, P)

  if (
    typeof selectedIndex === 'number' &&
    selectedIndex >= 0 &&
    selectedIndex < entries.length
  ) {
    drawSelection(c, ox, oy, scale, slotFor(entries, selectedIndex, L), accent)
  }

  const nowMs = Date.now()
  const idle = withWalking(assignSpots(
    entries.map((entry, i) => ({ entry, i })).filter(({ entry }) => entry.online && !entry.busy),
    L,
    nowMs,
  ), L, nowMs)
  const players = idle.filter(({ spot }) => spot.activity === 'ping pong').length
  const items = campusItems({ c, ox, oy, scale, L, P, tSec, entries, players })
  entries.forEach((entry, i) => {
    const slot = slotFor(entries, i, L)
    items.push({ depth: slot.x + slot.y + 1.6, draw: () =>
      drawDeskAndAvatar(c, ox, oy, scale, slot, { ...entry, away: away.has(i) }, i, tSec,
        { stroke, textSec, textTer, textQuat, accent, P }) })
  })
  idle.forEach(({ entry, i, spot }, idx) => {
    const palette = { stroke, textSec, textTer, accent, P }
    items.push({ depth: spot.x + spot.y, draw: () => spot.pose === 'stand'
      ? drawStandingAvatar(c, ox, oy, scale, spot, entry, i, tSec, palette)
      : drawLoungeAvatar(c, ox, oy, scale, spot, entry, i, tSec, idx, palette) })
  })
  const LL = loungeLayout(L.lounge)
  items.push({ depth: LL.tx + LL.ty + 2.6, draw: () =>
    drawLounge(c, ox, oy, scale, stroke, textQuat, accent, tSec, P, L.lounge) })
  const away = workMoves(entries, L, nowMs)
  away.forEach((spot, i) => {
    const entry = entries[i]
    const palette = { stroke, textSec, textTer, accent, P }
    items.push({ depth: spot.x + spot.y + 0.1, draw: () => spot.pose === 'stand'
      ? drawStandingAvatar(c, ox, oy, scale, spot, entry, i, tSec, palette)
      : drawLoungeAvatar(c, ox, oy, scale, spot, { ...entry, idle_since: null }, i, tSec, i, palette) })
  })
  const env = { c, ox, oy, scale, L, P, tSec, entries, away }
  for (const kind of ['dog', 'robot']) items.push(drawPet(env, kind, nowMs))
  items.sort((a, b) => a.depth - b.depth)
  for (const item of items) item.draw()
  drawZoneLabels(c, ox, oy, scale, L, P)
  c.save()
  c.font = '9' + UI_FONT
  c.textAlign = 'center'
  for (const spot of [...idle.map((item) => item.spot), ...away.values()]) {
    const [ax, ay] = screenPt(ox, oy, spot.x, spot.y, 0, scale)
    drawNameBadge(c, spot.activity, ax, ay + 9, {
      fontPx: 9, textColor: P.textSec, borderColor: P.pillBorder, pillColor: P.pillColor,
    })
  }
  c.restore()
  const talkers = [...idle, ...[...away].map(([i, spot]) => ({ spot, entry: entries[i] }))]
  drawLife(env, talkers, nowMs)

  // -------------------------------------------------------------------------
  // (Aggregate stats render as DOM chips below the canvas.)
  // -------------------------------------------------------------------------

  // Hand the transform back so a click can be hit-tested against exactly the
  // projection these pixels were drawn with (zoom + pan included).
  return { ox, oy, scale, zoom: T.zoom, layout: L }
}

// Draws a slim status strip at the very bottom of the canvas showing
// aggregate metrics across every profile: total active sessions, total
// tokens (compact), total cost (hidden if all zero), and total agents
// (display-only, comes from gateway state).
function drawStatusBar(c, cssW, cssH, barH, entries, palette) {
  const { stroke, textSec, textTer, accent } = palette
  const list = Array.isArray(entries) ? entries : []
  let online = 0
  let busy = 0
  let sessions = 0
  let tokens = 0
  let cost = 0
  let agents = 0
  for (const e of list) {
    if (!e || typeof e !== 'object') continue
    if (e.online) online++
    if (e.busy) busy++
    sessions += Number(e.active_sessions) || 0
    tokens += Number(e.tokens_total) || 0
    cost += Number(e.cost_total) || 0
    agents += Number(e.active_agents) || 0
  }

  const y0 = Math.max(0, cssH - barH)

  // Solid-ish backdrop so the bar reads clearly over the scene.
  c.save()
  c.fillStyle = 'rgba(0, 0, 0, 0.55)'
  c.fillRect(0, y0, cssW, barH)
  // Bright-ish top divider.
  c.strokeStyle = stroke
  c.lineWidth = 1
  c.beginPath()
  c.moveTo(0, y0 + 0.5)
  c.lineTo(cssW, y0 + 0.5)
  c.stroke()

  const cy = y0 + barH / 2
  const padX = 12
  const valFont = '600 12px system-ui, -apple-system, "Segoe UI", sans-serif'
  const labFont = '10px system-ui, -apple-system, "Segoe UI", sans-serif'

  // A metric = colored value + dim label, laid out left-to-right.
  c.textBaseline = 'middle'
  c.textAlign = 'left'
  let x = padX
  const metric = (value, label, valColor) => {
    c.font = valFont
    c.fillStyle = valColor || textSec
    c.fillText(value, x, cy)
    x += c.measureText(value).width + 4
    if (label) {
      c.font = labFont
      c.fillStyle = textTer
      c.fillText(label, x, cy)
      x += c.measureText(label).width
    }
    // separator
    x += 8
    c.font = labFont
    c.fillStyle = textTer
    c.fillText('·', x, cy)
    x += c.measureText('·').width + 8
  }

  // Left cluster: online / busy / sessions / tokens.
  metric(String(online), 'online', accent)
  metric(String(busy), 'busy', busy > 0 ? '#39ff88' : textTer)
  metric(String(sessions), 'active', textSec)
  // tokens is the last left metric — no trailing separator, so draw manually.
  c.font = valFont
  c.fillStyle = textSec
  c.fillText(formatCompact(tokens), x, cy)
  x += c.measureText(formatCompact(tokens)).width + 4
  c.font = labFont
  c.fillStyle = textTer
  c.fillText('tokens', x, cy)

  // Right cluster: cost (if any) + agents.
  c.textAlign = 'right'
  let rx = cssW - padX
  // agents
  c.font = labFont
  c.fillStyle = textTer
  c.fillText('agents', rx, cy)
  rx -= c.measureText('agents').width + 4
  c.font = valFont
  c.fillStyle = textSec
  c.fillText(String(agents), rx, cy)
  rx -= c.measureText(String(agents)).width + 12
  // cost (only if > 0)
  if (cost > 0) {
    c.font = labFont
    c.fillStyle = textTer
    c.fillText('·', rx, cy)
    rx -= c.measureText('·').width + 8
    c.font = valFont
    c.fillStyle = '#ffd479'
    c.fillText('$' + cost.toFixed(2), rx, cy)
  }

  c.restore()
}

function drawFloor(c, ox, oy, x, y, w, d, scale, style) {
  const [ax, ay] = iso(x, y, 0, scale)
  const [bx, by] = iso(x + w, y, 0, scale)
  const [cx, cy] = iso(x + w, y + d, 0, scale)
  const [dx, dy] = iso(x, y + d, 0, scale)
  c.beginPath()
  c.moveTo(ox + ax, oy + ay)
  c.lineTo(ox + bx, oy + by)
  c.lineTo(ox + cx, oy + cy)
  c.lineTo(ox + dx, oy + dy)
  c.closePath()
  c.fillStyle = style.fill
  c.fill()
  c.lineWidth = 1
  c.strokeStyle = style.stroke
  c.stroke()
}

// Lounge furniture footprint, in ONE place: drawLounge draws from these numbers
// and the test harness asserts on them (the group has to stay inside the zone
// and must not collide with the ring of stools).
function loungeLayout(lounge) {
  return {
    sx: lounge.x + 0.6,          // sofa
    sy: lounge.y + 3.55,         // 3.55 clears the stool ring's south slot
    sofaW: 3.2,
    sofaD: 1.0,
    tx: lounge.x + 1.1,          // coffee table
    ty: lounge.y + 0.9,
    tw: 2.0,
    td: 1.0,
  }
}

// World-space upholstery dimensions. Screen-top extrema at different x/y are
// NOT a height constraint: the far arm naturally projects above the near back.
function sofaDims() {
  const seatZ = 0.45
  const legH = 0.12
  return {
    armW: 0.28,
    legH,
    seatZ,
    backTop: seatZ + 0.57,   // normal back, not a screen-bbox-driven high wall
    armTop: seatZ + 0.25,
  }
}

// The sofa, in its own function so a diagnostic can draw each part in a distinct
// colour. The back stays on LARGE y, facing the coffee table at smaller y.
// Paint far (-x) arm, seat/seams, near (+y) back, then near (+x) arm.
// The rear upholstery is a single panel, not the inside cushion divisions.
function drawSofa(c, ox, oy, scale, P, LL, tint) {
  const t = tint || {}
  const sofa = t.sofa || (P.mode === 'light' ? '#b9c2cf' : shade(P.accent, -0.4))
  const backInk = t.back || shade(sofa, -0.26)
  const armInk = t.arm || shade(sofa, -0.06)
  const legInk = t.leg || shade(sofa, -0.48)
  const seamInk = t.seam || shade(sofa, -0.52)
  const sx = LL.sx
  const sy = LL.sy
  const sofaW = LL.sofaW
  const sofaD = LL.sofaD
  const D = sofaDims()
  const armW = D.armW
  const legH = D.legH
  const seatZ = D.seatZ
  const backTop = D.backTop
  const armTop = D.armTop
  const backY = sy + sofaD - 0.22
  const backX = sx + armW
  const backW = sofaW - armW * 2
  softShadow(c, ox, oy, sx + sofaW / 2, sy + sofaD / 2, 1.95, scale,
    P.shadowInk || '#000000', 0.18)
  // Legs first, so the frame and arms paint over their tops.
  for (const fx of [0.24, sofaW - 0.24]) {
    for (const fy of [0.24, sofaD - 0.24]) {
      drawCylinder(c, ox, oy, sx + fx, sy + fy, 0, legH, 0.062, scale, legInk)
    }
  }
  // Far arm first: its rear end must disappear behind the back, not cover it.
  drawIsoBoxSoft(c, ox, oy, sx, sy, legH, armW, sofaD, armTop - legH, scale,
    t.farArm || armInk, { top: 0.16 })
  // Frame between the arms, lifted on the legs (no coincident arm surfaces).
  drawIsoBoxSoft(c, ox, oy, backX, sy, legH, backW, sofaD, seatZ - legH, scale, sofa,
    { top: 0.14 })
  // Seat divisions belong on the seat only, BEFORE the opaque backrest.
  c.save()
  c.strokeStyle = seamInk
  c.lineWidth = Math.max(1, scale * 0.013)
  const seg = (a, b) => {
    const [a0x, a0y] = iso(a[0], a[1], a[2], scale)
    const [a1x, a1y] = iso(b[0], b[1], b[2], scale)
    c.beginPath()
    c.moveTo(ox + a0x, oy + a0y)
    c.lineTo(ox + a1x, oy + a1y)
    c.stroke()
  }

  for (let i = 1; i < 3; i++) {
    const bx = backX + (backW * i) / 3
    seg([bx, sy, seatZ], [bx, backY, seatZ])
  }
  c.restore()
  // Near back masks hidden seat lines and the far arm's rear corner.
  drawIsoBoxSoft(c, ox, oy, backX, backY, seatZ, backW, 0.22, backTop - seatZ, scale,
    backInk, { top: 0.08 })
  // Near arm is the only arm that overlaps the backrest's near end.
  drawIsoBoxSoft(c, ox, oy, sx + sofaW - armW, sy, legH, armW, sofaD, armTop - legH,
    scale, t.nearArm || armInk, { top: 0.16 })
}

function drawLounge(c, ox, oy, scale, stroke, tint, accent, tSec, palette, lounge) {
  const P = palette || {}
  const isLight = P.mode === 'light'
  // Sofa fabric base: a muted blue-grey in dark, a soft light fabric in light.
  const sofa = isLight ? '#b9c2cf' : shade(accent, -0.4)
  // Coffee-table wood: deep walnut in dark, light oak in light.
  const wood = isLight ? '#c9a876' : '#6b4b2a'
  // Anchored to the lounge origin the scene layout computed, so the zone
  // follows the desk grid.
  // ---- Sofa ----
  // Geometry and comments live in drawSofa(); the footprint comes from
  // loungeLayout() so the tests can assert on the same numbers.
  drawSofa(c, ox, oy, scale, P, loungeLayout(lounge))
  // ---- Coffee table: long enough that three cups fit with a margin ----------
  const { tx, ty, tw, td } = loungeLayout(lounge)
  const legIn = 0.14
  const legs = [
    [legIn, legIn], [tw - legIn, legIn],
    [legIn, td - legIn], [tw - legIn, td - legIn],
  ]
  legs.sort((a, b) => (a[0] + a[1]) - (b[0] + b[1]))
  for (let i = 0; i < legs.length; i++) {
    drawCylinder(c, ox, oy, tx + legs[i][0], ty + legs[i][1], 0, 0.34, 0.05, scale, wood)
  }
  const tableZ = 0.34
  const topH = 0.09
  drawIsoBoxSoft(c, ox, oy, tx, ty, tableZ, tw, td, topH, scale, wood, { top: 0.18 })

  // Teacups — 🍵 emoji, evenly spaced across the top with a margin each side and
  // centred in depth so they stand ON the table rather than over its edges.
  c.save()
  c.textAlign = 'center'
  c.textBaseline = 'alphabetic'
  const cupPx = Math.max(9, Math.round(scale * 0.30))
  c.font = cupPx + 'px system-ui, "Apple Color Emoji", "Segoe UI Emoji", sans-serif'
  for (let i = 0; i < 3; i++) {
    const cxw = tx + tw * (i + 1) / 4
    const cyw = ty + td * 0.5
    // Tableware is stationary; only the separate hand-held cup is animated.
    const [px, py] = iso(cxw, cyw, tableZ + topH, scale)
    c.fillText('🍵', ox + px, oy + py)
  }
  c.textAlign = 'start'
  c.textBaseline = 'alphabetic'
  c.restore()
}

// Pure world-space layout of ONE workstation: desk fixtures, chair and the
// sitter's shoulders/hands. Extracted so the drawing code and the tests share
// the SAME numbers — "the hands must clear the torso" is geometry, not taste,
// and eyeballing it got it wrong twice.
function deskLayout(slot) {
  // NOTE: the sitter deliberately sits at the desk's west end while the monitor
  // and keyboard are centred a little further east. That offset is what makes the
  // hands reach forward past the body. Centring everything on the sitter instead
  // made the typing read worse — do NOT re-align these without comparing the
  // render before and after.
  const chairX = slot.x + 0.15
  const chairY = slot.y + 0.72
  const cx = chairX + 0.45
  const cy = chairY + 0.45
  const seatZ = 0.50           // hips on the cushion (its top sits at 0.48)
  const torsoH = 0.62
  const topZ = seatZ + torsoH
  const torsoR = 0.29
  // Seen from behind there is no need to show neck skin: the head sits IN the
  // collar, and a skin cylinder that size read as a third blob next to the two
  // hands. The neck stays, but it is narrow and almost entirely covered.
  const neckR = 0.10
  const neckTopZ = topZ + 0.10
  const collarR = 0.19
  const collarTopZ = topZ + 0.065
  const headR = 0.29
  const headCz = topZ + 0.05 + headR // the head's lowest point is topZ + 0.05
  const kbX = slot.x + 0.65
  const kbY = slot.y + 0.70
  const kbW = 0.80
  const kbD = 0.30
  const handZ = 0.82
  const handY = kbY + kbD * 0.5
  return {
    chairX, chairY, cx, cy, seatZ, torsoH, topZ, torsoR,
    neckR, neckTopZ, collarR, collarTopZ, headR, headCz,
    kbX, kbY, kbW, kbD, handZ, handY,
    monX: slot.x + 0.62,
    monY: slot.y + 0.14,
    panW: 0.92, panD: 0.07, panH: 0.60, panZ: 0.86,
    mugX: slot.x + 1.86,
    mugY: slot.y + 0.52,
    shoulderZ: topZ - 0.10,
    // Every SHOULDER lands inside the torso's silhouette and every HAND well
    // outside it. drawDeskAndAvatar paints both arms BEFORE the torso, so the
    // body occludes the top of each arm while both hands stay visible on the
    // keys — that ordering is the layering fix.
    shoulders: [
      [cx - 0.26, cy - 0.04, topZ - 0.10],
      [cx + 0.26, cy - 0.04, topZ - 0.10],
    ],
    hands: [
      [kbX + 0.20, handY, handZ],
      [kbX + kbW - 0.20, handY, handZ],
    ],
  }
}

// Stable identity phase: reordering profiles does not synchronise their gestures.
function posePhase(profile) {
  let h = 0
  for (const ch of String(profile || '')) h = (h * 31 + ch.charCodeAt(0)) >>> 0
  return (h % 1009) / 1009
}
function deskPose(slot, profile, tSec) {
  const S = deskLayout(slot)
  const phase = posePhase(profile) * Math.PI * 2
  const breath = 0.006 * Math.sin(tSec * 1.35 + phase)
  const hands = S.hands.map((h, a) => [h[0] + 0.006 * Math.sin(tSec * 3 + phase + a),
    h[1], 0.817 + 0.007 * (0.5 + 0.5 * Math.sin(tSec * 7 + phase + a * 2.3))])
  const shoulders = S.shoulders.map(p => [p[0], p[1], p[2] + breath])
  const elbows = shoulders.map((p, a) => [p[0] * 0.45 + hands[a][0] * 0.55,
    p[1] * 0.48 + hands[a][1] * 0.52 + 0.035, 0.86 + breath * 0.5])
  return {S, breath, hands, shoulders, elbows, head: [S.cx, S.cy, S.headCz + breath]}
}
// Two-bone geometry: the pole is a direction, projected perpendicular to the
// shoulder/wrist axis. Fixed lengths and an outward pole keep the elbow on one
// continuous branch (including the sip hold), rather than stretching a sleeve.
function armElbow(shoulder, hand, upper, lower, pole) {
  const delta = hand.map((v,i) => v-shoulder[i])
  const distance = Math.hypot(...delta)
  const axis = delta.map(v => v/distance)
  const dot = pole.reduce((s,v,i) => s+v*axis[i],0)
  const normal = pole.map((v,i) => v-dot*axis[i])
  const norm = Math.hypot(...normal)
  const along = (upper*upper-lower*lower+distance*distance)/(2*distance)
  const height = Math.sqrt(Math.max(0,upper*upper-along*along))
  return shoulder.map((v,i) => v+axis[i]*along+normal[i]/norm*height)
}
// Smooth rest -> lift -> sip hold -> lower -> rest; hips and feet never bob.
function loungePose(slot, profile, tSec) {
  const phase = ((tSec / 12 + posePhase(profile)) % 1 + 1) % 1
  const smooth = v => { v = Math.max(0, Math.min(1, v)); return v * v * (3 - 2 * v) }
  const lift = phase < 0.25 ? 0 : phase < 0.48 ? smooth((phase - 0.25) / 0.23)
    : phase < 0.64 ? 1 : phase < 0.88 ? 1 - smooth((phase - 0.64) / 0.24) : 0
  const stage = phase < 0.25 || phase >= 0.88 ? 'rest' : phase < 0.48 ? 'lift' : phase < 0.64 ? 'sip' : 'lower'
  const breath = 0.004 * Math.sin(tSec * 1.1 + posePhase(profile) * 6.28)
  const topZ = 1.06 + breath
  const head = [slot.x, slot.y, topZ + 0.37]
  const mix = (a,b) => a + (b-a)*lift
  const cup = [slot.x + mix(0.37, 0.12), slot.y + mix(0.12, 0.10), mix(0.68, head[2] - 0.206)]
  const hand = [cup[0] + 0.08, cup[1] - 0.015, cup[2] + 0.015]
  const shoulders = [[slot.x-0.24,slot.y,topZ-0.09],[slot.x+0.24,slot.y,topZ-0.09]]
  const lapHand = [slot.x-0.16,slot.y+0.17,0.39]
  const elbows = [armElbow(shoulders[0],lapHand,0.33,0.30,[-1,0.35,0]),
    armElbow(shoulders[1],hand,0.32,0.32,[1,0,0])]
  return {phase, lift, stage, topZ, seatZ: 0.46, head, headR: 0.26, cup, hand,
    shoulders, elbows, lapHand,
    legs: [-1,1].map(a => ({hip:[slot.x+a*0.14,slot.y,0.49],
      knee:[slot.x+a*0.20,slot.y+0.18,0.26],foot:[slot.x+a*0.23,slot.y+0.21,0.05]}))}
}
// Explicit shoulder/elbow/wrist segments, with a rounded joint at the elbow.
function drawPoseArm(c, project, shoulder, elbow, hand, width, cloth, skin) {
  const a=project(shoulder), b=project(elbow), d=project(hand)
  drawLimb(c,a,b,width,cloth)
  drawLimb(c,b,d,width*0.86,cloth)
  drawPalm(c,d,width,skin)
}

function drawDeskAndAvatar(c, ox, oy, scale, slot, entry, index, tSec, palette) {
  const { stroke, textSec, textTer, textQuat, accent, P } = palette
  const online = !!entry.online
  const busy = !!entry.busy
  const alpha = online ? 1 : 0.45
  const pcolor = profileColor(entry.profile) || accent
  const S = deskLayout(slot)

  c.save()
  c.globalAlpha = alpha

  // ---- Desk ----------------------------------------------------------------
  // Grounding shadow, then a soft-shaded top so the wood catches the light
  // along its back edge instead of reading as a wireframe box.
  softShadow(c, ox, oy, slot.x + DESK_W / 2, slot.y + DESK_D / 2, 1.05, scale,
    P.shadowInk, 0.20)
  drawIsoBoxSoft(c, ox, oy, slot.x, slot.y, 0, DESK_W, DESK_D, 0.75, scale, P.deskWood)

  // ---- Screens: what each role works on -----------------------------------
  const rig = rigOf(entry.profile)
  const monX = S.monX
  const monY = S.monY
  const screenInk = busy ? P.screenGreenBusy : P.screenGreenIdle
  // One lit panel facing the sitter: bezel box, glass, then fake content.
  const panel = (x, y, z, w, h) => {
    drawIsoBoxSoft(c, ox, oy, x, y, z, w, 0.07, h, scale, P.monitorShell, { top: 0.16 })
    const sp = (u, v) => screenPt(ox, oy, x + (0.055 + u * 0.89) * w, y + 0.07, z + (0.07 + v * 0.86) * h, scale)
    const quad = [sp(0, 0), sp(1, 0), sp(1, 1), sp(0, 1)]
    figurePoly(c, quad, online ? P.screenOnBase : P.screenOff)
    if (!online) return
    c.save()
    c.strokeStyle = screenInk
    c.lineWidth = busy ? 1.5 : 1.1
    const rows = [[0.1, 0.82, 0.5], [0.18, 0.64, 0.62], [0.18, 0.46, 0.4], [0.1, 0.28, 0.66]]
    for (const [u, v, len] of rows) {
      const from = sp(u, v), to = sp(u + len, v)
      c.beginPath(); c.moveTo(from[0], from[1]); c.lineTo(to[0], to[1]); c.stroke()
    }
    if (busy) {
      c.globalAlpha = 0.35 + 0.55 * ((Math.sin(tSec * 4 + index + x) + 1) / 2)
      const [bx, by] = sp(0.82, 0.82)
      c.fillStyle = screenInk
      c.fillRect(bx, by - 3, 3, 6)
    }
    c.restore()
  }
  const speaker = (x) => drawIsoBoxSoft(c, ox, oy, x, slot.y + 0.3, 0.75, 0.17, 0.17, 0.34, scale, '#1f242c')
  if (rig.speakers) speaker(slot.x + 0.04)
  for (const screen of rig.screens) {
    const x = slot.x + screen.x
    const mid = x + screen.w / 2
    drawIsoDiscSoft(c, ox, oy, mid, monY + 0.035, 0.77, 0.13, scale, P.monitorShell, { top: 0.1 })
    drawCylinder(c, ox, oy, mid, monY + 0.035, 0.75, 0.88, 0.04, scale, P.monitorShell)
    panel(x, monY, 0.86, screen.w, screen.h || 0.6)
  }
  if (rig.speakers) speaker(slot.x + 2.0)
  if (rig.laptop) {
    const x = slot.x + rig.laptop.x
    // Open laptop: lid behind, thin base toward the sitter.
    panel(x, slot.y + 0.46, 0.77, rig.laptop.w, 0.46)
    drawIsoBoxSoft(c, ox, oy, x, slot.y + 0.53, 0.75, rig.laptop.w, 0.46, 0.03, scale, '#8b95a5', { top: 0.2 })
  }

  // ---- Keyboard + mouse: what the hands are actually on -------------------
  // Without these the hands hovered over a bare desktop and the arms had to
  // reach to the monitor to land anywhere. The keyboard sits at the FRONT of
  // the desk, close to the sitter, so the arms fall forward-and-down.
  const kbX = S.kbX
  const kbY = S.kbY
  const kbW = S.kbW
  const kbD = S.kbD
  // Laptop-only desks have no separate keyboard or mouse.
  if (rig.screens.length) {
  drawIsoBoxSoft(c, ox, oy, kbX, kbY, 0.75, kbW, kbD, 0.045, scale,
    P.keyboard, { top: 0.06, edgeAlpha: 0.10 })
  drawIsoDiscSoft(c, ox, oy, kbX + kbW + 0.13, kbY + kbD * 0.5, 0.795, 0.065,
    scale, P.keyboard, { top: 0.16 })
  }
  if (rig.headphones) {
    drawCylinder(c, ox, oy, slot.x + 0.22, slot.y + 0.75, 0.75, 0.86, 0.13, scale, '#1f242c')
    drawIsoDiscSoft(c, ox, oy, slot.x + 0.22, slot.y + 0.75, 0.865, 0.07, scale, '#f472b6')
  }

  // A mug on the free right-hand end of the desk, so the surface is not bare.
  const mugX = S.mugX
  const mugY = S.mugY
  drawCylinder(c, ox, oy, mugX, mugY, 0.75, 0.90, 0.10, scale, P.chairBackTop)
  drawIsoDiscSoft(c, ox, oy, mugX, mugY, 0.905, 0.075, scale, P.hair, { top: 0.10 })

  // ---- Chair: plinth + gas post + cushion (the backrest paints later) -----
  // The sitter sits at the LEFT end of the desk, not on the centre line: in this
  // projection "forward" (-y) also moves a point up-and-right on screen, so a
  // centred sitter leaves their hands inside their own torso silhouette (they
  // read as sitting on their lap). Clearance is a property of (x - y): a hand
  // shows outside the torso only when its (x - y) exceeds the torso's by ~0.41.
  const chairX = S.chairX
  const chairY = S.chairY
  const chairCX = S.cx
  const chairCY = S.cy
  drawIsoDiscSoft(c, ox, oy, chairCX, chairCY, 0.02, 0.30, scale, P.chairBase, { top: 0.08 })
  drawCylinder(c, ox, oy, chairCX, chairCY, 0.02, 0.34, 0.055, scale, P.chairPost)
  drawCylinder(c, ox, oy, chairCX, chairCY, 0.34, 0.48, 0.33, scale, P.chairTop)
  // Chair BACK is drawn later (after the sitter) so it correctly occludes their
  // lower back — in iso painter's order the backrest sits at the highest +y and
  // must paint last.
  const drawChairBack = () => {
    drawIsoBoxSoft(c, ox, oy, chairX + 0.02, chairY + 0.72, 0.46, 0.86, 0.16, 0.62,
      scale, P.chairBackTop, { top: 0.14 })
  }

  // At-desk avatar only when busy
  if (busy && !entry.away) {
    const pose = deskPose(slot, entry.profile, tSec)
    const typing = pose.breath
    const cxw = S.cx // sitter centre (world)
    const cyw = S.cy
    const seatZ = S.seatZ + typing
    const topZ = S.topZ + typing

    // The sitter is a shaded FIGURE: a grounding shadow, a gradient-cylinder
    // torso (the CLOTHES carry the profile color = identity, while skin/hair stay
    // neutral), a NARROW neck so the head is not a ball glued to the shoulders,
    // two arms reaching down-forward onto the keyboard, and a sphere head.
    // The arms are painted BEFORE the torso, and that ordering is the whole fix:
    // each shoulder sits INSIDE the torso's silhouette while each hand is well
    // OUTSIDE it, so the body occludes the top of every arm and both hands stay
    // visible on the keys. Painting the arms LAST instead lays the near hand ON
    // TOP of the body (the layering bug) — only the draw order matters here.
    const armW = Math.max(1.5, 0.15 * scale)
    const armBase = shade(pcolor, -0.20)
    const project = p => screenPt(ox,oy,...p,scale)
    softShadow(c, ox, oy, cxw, cyw, 0.72, scale, P.shadowInk, 0.30)
    // Both arms remain behind the torso, preserving the approved handedness.
    for (let a=0;a<2;a++) drawPoseArm(c,project,pose.shoulders[a],pose.elbows[a],
      pose.hands[a],armW,armBase,P.skin)

    drawFigureTorso(c,ox,oy,cxw,cyw,seatZ,topZ,S.torsoR,scale,pcolor,P.trouser)
    // Only a small outer sleeve cap crosses the torso silhouette. Keep the
    // distant forearm/hand behind the body and the cap well away from the neck;
    // the anatomical shoulder and all workstation coordinates stay untouched.
    c.save()
    const torsoCentre = project([cxw,cyw,topZ])
    c.beginPath()
    c.rect(torsoCentre[0]-scale,torsoCentre[1]-0.065*scale,0.88*scale,0.25*scale)
    c.clip()
    const capEnd = pose.shoulders[0].map((v,i) => v+(pose.elbows[0][i]-v)*0.38)
    drawLimb(c,project(pose.shoulders[0]),project(capEnd),armW,armBase)
    c.restore()
    // Collar + neck. The collar (clothes, wider) frames the neck, and the head
    // sits low enough that the neck is nearly all covered — a bare skin
    // cylinder on the shoulders read as a bald patch.
    drawFigureBand(c, ox, oy, cxw, cyw, topZ - 0.07, S.collarTopZ + typing, S.collarR,
      scale, shade(pcolor, -0.14))
    drawFigureBand(c, ox, oy, cxw, cyw, topZ - 0.08, S.neckTopZ + typing, S.neckR,
      scale, P.skin)

    // Head: shaded sphere + hair; the blink is a rare, quick squash. Facing is
    // the DESK direction (-y in world = up-right on screen), so we see the back
    // of the head — the sitter is looking at the monitor, not out at us.
    const headR = S.headR * scale
    const [hx, hy] = screenPt(ox, oy, cxw, cyw, S.headCz + typing, scale)
    const blink = Math.sin(tSec * 1.4 + index * 2.1) > 0.965 ? 0.14 : 1
    drawHead(c, hx, hy, headR, {
      skin: P.skin,
      skinShadow: P.skinShadow,
      hair: P.hair,
      hairLit: P.hairLit,
      facing: DESK_FACING,
      blink,
    })

    // Backrest paints after the sitter so it occludes their back.
    drawChairBack()

    // Floating name label just above the head.
    const nameFontPx = 10
    c.font = nameFontPx + 'px system-ui, -apple-system, "Segoe UI", sans-serif'
    c.textAlign = 'center'
    drawNameBadge(c, profileName(entry), hx, hy - headR - 6, {
      fontPx: nameFontPx,
      textColor: nameInk(pcolor, P),
      borderColor: P.pillBorder,
      pillColor: P.pillColor,
      dotColor: null,
    })
    c.textAlign = 'start'
  } else {
    // Empty chair (idle/offline): still draw the backrest for a complete chair.
    drawChairBack()
  }

  // When NOT busy, the desk is empty (idle -> person is in the lounge;
  // offline -> person hasn't shown up). Still label the empty desk above the
  // chair so you can tell whose station it is. Offline reads dim (grey);
  // idle reads in the profile color.
  if (!busy || entry.away) {
    const [dnx, dny] = iso(monX + 0.4, monY + 0.4, 2.25, scale)
    const deskNameFontPx = 10
    c.save()
    c.globalAlpha = 1
    c.font = deskNameFontPx + 'px system-ui, -apple-system, "Segoe UI", sans-serif'
    c.textAlign = 'center'
    drawNameBadge(c, profileName(entry), ox + dnx, oy + dny, {
      fontPx: deskNameFontPx,
      textColor: online ? nameInk(pcolor, P) : P.offlineNameColor,
      borderColor: P.pillBorder,
      pillColor: P.pillColor,
      dotColor: null,
    })
    c.textAlign = 'start'
    c.restore()
  }

  c.restore()
}

function drawLoungeAvatar(c, ox, oy, scale, slot, entry, index, tSec, idx, palette) {
  const { stroke, textSec, textTer, accent, P } = palette
  const online = !!entry.online
  const alpha = online ? 1 : 0.35
  const pcolor = profileColor(entry.profile) || accent
  const pose = loungePose(slot, entry.profile, online ? tSec : 0)
  const project = p => screenPt(ox,oy,...p,scale)

  c.save()
  c.globalAlpha = alpha

  // Stool: a neutral column with a seat cushion on top, so the sitter has
  // something to sit on and legs that reach the floor.
  softShadow(c, ox, oy, slot.x, slot.y - 0.14, 0.62, scale, P.shadowInk, 0.26)
  drawCylinder(c, ox, oy, slot.x, slot.y, 0, 0.38, 0.28, scale, P.chairPost)
  drawCylinder(c, ox, oy, slot.x, slot.y, 0.38, 0.45, 0.33, scale, P.stool)
  drawIsoDiscSoft(c, ox, oy, slot.x, slot.y, 0.455, 0.33, scale, P.chairTop, { top: 0.16 })

  const seatZ = pose.seatZ
  const legW = Math.max(1.5, 0.17 * scale)
  for (const leg of pose.legs) {
    const hip=project(leg.hip), knee=project(leg.knee), foot=project(leg.foot)
    drawLimb(c,hip,knee,legW,P.trouser)
    drawLimb(c,knee,foot,legW*0.86,P.trouser)
    figurePoly(c,[[foot[0]-legW*.45,foot[1]-legW*.22],[foot[0]+legW*.65,foot[1]-legW*.15],[foot[0]+legW,foot[1]+legW*.40],[foot[0]-legW*.35,foot[1]+legW*.45]],P.shoe)
  }
  const topZ = pose.topZ
  const armW = Math.max(1.4, 0.145 * scale)
  const handBase = shade(pcolor,-0.16)
  // Far sleeve disappears behind the body; its hand rests visibly on the knee.
  drawPoseArm(c,project,pose.shoulders[0],pose.elbows[0],pose.lapHand,armW,handBase,P.skin)
  drawFigureTorso(c,ox,oy,slot.x,slot.y,seatZ,topZ,.26,scale,pcolor,P.trouser)
  drawFigureBand(c,ox,oy,slot.x,slot.y,topZ-0.03,topZ+0.11,0.105,scale,P.skin)
  const headR = pose.headR
  const headCZ = pose.head[2]
  const [hx,hy] = project(pose.head)
  const blink = Math.sin(tSec * 1.4 + idx * 2.1) > 0.965 ? 0.14 : 1
  drawHead(c, hx, hy, headR * scale, {
    skin: P.skin,
    skinShadow: P.skinShadow,
    hair: P.hair,
    hairLit: P.hairLit,
    facing: LOUNGE_FACING,
    blink,
  })

  // Near arm and cup share one pose. Cup rim stops at the LOWER lip, not
  // through the face; cup body and grasp paint in front of the raised forearm.
  drawPoseArm(c,project,pose.shoulders[1],pose.elbows[1],pose.hand,armW,handBase,P.skin)
  if (online) {
    const [cupX,cupY,cupZ] = pose.cup
    drawCylinder(c,ox,oy,cupX,cupY,cupZ-0.055,cupZ+0.08,0.085,scale,'#f2ede4')
    drawIsoDiscSoft(c,ox,oy,cupX,cupY,cupZ+0.082,0.067,scale,'#76543b')
    const hp=project(pose.hand)
    drawPalm(c,hp,armW*.85,P.skin,true)
  }

  // Floating name label just above the head disc.
  // Draw at full opacity (outside the avatar's dimming alpha) so the name
  // stays legible even when the avatar is offline/greyed.
  const [nhx, nhy] = iso(slot.x, slot.y, headCZ + headR, scale)
  const nameY = oy + nhy - 6
  const nameFontPx = 10
  c.save()
  c.globalAlpha = 1
  c.font = nameFontPx + 'px system-ui, -apple-system, "Segoe UI", sans-serif'
  c.textAlign = 'center'
  drawNameBadge(c, profileName(entry), ox + nhx, nameY, {
    fontPx: nameFontPx,
    textColor: nameInk(pcolor, P),
    borderColor: P.pillBorder,
    pillColor: P.pillColor,
    dotColor: null,
  })

  // Idle duration — only for online, non-busy avatars with a valid idle_since.
  // (drawLoungeAvatar is only called when !busy, so we just check online + idle_since.)
  if (online && entry.idle_since != null && Number.isFinite(entry.idle_since)) {
    const elapsedMs = Date.now() - entry.idle_since * 1000
    const idleFontPx = 9
    c.font = idleFontPx + 'px system-ui, -apple-system, "Segoe UI", sans-serif'
    // Profile-colored text on the dark pill, same as the name, so it reads
    // clearly. Placed ABOVE the name pill (smaller screen-y) so it never
    // overlaps the avatar's head/body which sit below the name.
    drawNameBadge(c, formatIdle(elapsedMs), ox + nhx, nameY - (nameFontPx + 2), {
      fontPx: idleFontPx,
      textColor: nameInk(pcolor, P),
      borderColor: P.pillBorder,
      pillColor: P.pillColor,
      dotColor: null,
    })
  }
  c.textAlign = 'start'
  c.restore()

  c.restore()
}

// ---------------------------------------------------------------------------
// React components.
// ---------------------------------------------------------------------------
function OfficeCanvas({ entries, selectedIndex, onPick }) {
  const containerRef = useRef(null)
  const canvasRef = useRef(null)
  const rafRef = useRef(0)
  const startRef = useRef(0)
  const entriesRef = useRef(entries)
  // Transform of the last drawn frame, so a click can be hit-tested against the
  // exact projection the pixels came from.
  const frameRef = useRef(null)
  const selectedRef = useRef(selectedIndex)
  const onPickRef = useRef(onPick)
  // Zoom/pan view. The rAF loop reads the ref (it must see the newest value
  // without re-subscribing); the state copy drives the overlay readout.
  const [view, updateView] = useState({ zoom: 1, panX: 0, panY: 0 })
  const viewRef = useRef(view)
  const setView = (next) => {
    // Native wheel events can arrive before React commits the next render.
    viewRef.current = next
    updateView(next)
  }
  const dragRef = useRef(null)
  const suppressClickRef = useRef(false)
  const [dragging, setDragging] = useState(false)

  useEffect(() => {
    entriesRef.current = entries
  }, [entries])

  useEffect(() => {
    selectedRef.current = selectedIndex
  }, [selectedIndex])

  useEffect(() => {
    onPickRef.current = onPick
  }, [onPick])

  useEffect(() => {
    const container = containerRef.current
    const canvas = canvasRef.current
    if (!container || !canvas) return
    const c2 = canvas.getContext('2d')
    if (!c2) return

    const resize = () => {
      const rect = container.getBoundingClientRect()
      const dpr = Math.max(1, Math.min(3, window.devicePixelRatio || 1))
      const w = Math.max(200, Math.floor(rect.width))
      const h = Math.max(200, Math.floor(rect.height))
      canvas.style.width = w + 'px'
      canvas.style.height = h + 'px'
      canvas.width = Math.floor(w * dpr)
      canvas.height = Math.floor(h * dpr)
    }
    resize()

    const ro = new ResizeObserver(() => resize())
    ro.observe(container)

    startRef.current = performance.now()

    const tick = (now) => {
      rafRef.current = 0
      if (!document.hidden) {
        const tSec = (now - startRef.current) / 1000
        try {
          frameRef.current = drawFrame(
            canvas, c2, entriesRef.current || [], tSec, selectedRef.current,
            viewRef.current,
          )
        } catch (err) {
          // Never let a draw error kill the loop.
          // eslint-disable-next-line no-console
          console.error('[office-3d] draw error', err)
        }
      }
      rafRef.current = requestAnimationFrame(tick)
    }
    rafRef.current = requestAnimationFrame(tick)

    const onVis = () => {
      if (!document.hidden && rafRef.current === 0) {
        rafRef.current = requestAnimationFrame(tick)
      }
    }
    document.addEventListener('visibilitychange', onVis)

    return () => {
      if (rafRef.current) cancelAnimationFrame(rafRef.current)
      rafRef.current = 0
      ro.disconnect()
      document.removeEventListener('visibilitychange', onVis)
    }
  }, [])

  // Canvas box + scene layout, from the LIVE DOM (not props), so a zoom always
  // uses the same numbers drawFrame just used.
  const viewport = () => {
    const rect = containerRef.current
      ? containerRef.current.getBoundingClientRect()
      : null
    return {
      cssW: Math.max(200, rect ? Math.floor(rect.width) : 640),
      cssH: Math.max(200, rect ? Math.floor(rect.height) : 400),
      L: sceneLayout(entriesRef.current || []),
    }
  }

  // Zoom keeping the point under (ax, ay) — the cursor for wheel, the canvas
  // centre for the buttons — pinned to its screen position.
  const applyZoom = (nextZoom, ax, ay) => {
    const vp = viewport()
    setView(zoomAbout(vp.cssW, vp.cssH, vp.L, viewRef.current, nextZoom, ax, ay))
  }
  const resetView = () => setView({ zoom: 1, panX: 0, panY: 0 })

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const handleWheel = (event) => {
      // React delegates wheel passively; use a native non-passive listener so
      // modifier-wheel/pinch can cancel browser zoom. Plain wheel still scrolls.
      if (!event.ctrlKey && !event.metaKey) return
      event.preventDefault()
      const rect = canvas.getBoundingClientRect()
      const delta = event.deltaMode === 1 ? event.deltaY * 16 : event.deltaY
      const factor = Math.pow(1.0018, -delta)
      applyZoom(
        viewRef.current.zoom * factor,
        event.clientX - rect.left,
        event.clientY - rect.top,
      )
    }
    canvas.addEventListener('wheel', handleWheel, { passive: false })
    return () => canvas.removeEventListener('wheel', handleWheel)
    // Captured helpers read live DOM/entriesRef/viewRef, not render-time state.
  }, [])

  // Drag to pan. A press that never moves is still a click, so the desk pick
  // keeps working; once the pointer travels past a few px it becomes a pan and
  // the click that follows the release is swallowed.
  const handlePointerDown = (event) => {
    if (event.button !== 0) return
    dragRef.current = {
      id: event.pointerId,
      x: event.clientX,
      y: event.clientY,
      panX: viewRef.current.panX,
      panY: viewRef.current.panY,
      moved: false,
    }
  }

  const handlePointerMove = (event) => {
    const d = dragRef.current
    if (!d || d.id !== event.pointerId) return
    const dx = event.clientX - d.x
    const dy = event.clientY - d.y
    if (!d.moved) {
      if (Math.abs(dx) < 3 && Math.abs(dy) < 3) return
      d.moved = true
      setDragging(true)
      try {
        event.currentTarget.setPointerCapture(event.pointerId)
      } catch (err) {
        // Capture is a nicety; the drag works without it.
      }
    }
    setView({ zoom: viewRef.current.zoom, panX: d.panX + dx, panY: d.panY + dy })
  }

  const endDrag = (event) => {
    const d = dragRef.current
    if (!d) return
    dragRef.current = null
    if (!d.moved) return
    suppressClickRef.current = true
    setDragging(false)
    try {
      event.currentTarget.releasePointerCapture(d.id)
    } catch (err) {
      // Already released.
    }
  }

  // Click a desk -> report the profile (or null for a miss). The canvas draws in
  // logical CSS px (drawFrame scales the context by dpr itself), so clientX/Y
  // minus the element rect is already in the frame's coordinate space.
  const handleClick = (event) => {
    if (suppressClickRef.current) {
      suppressClickRef.current = false
      return
    }
    const pick = onPickRef.current
    if (!pick) return
    const frame = frameRef.current
    const list = entriesRef.current || []
    if (!frame) return
    const rect = event.currentTarget.getBoundingClientRect()
    const index = hitTestDesks(
      list, frame, event.clientX - rect.left, event.clientY - rect.top,
    )
    pick(index >= 0 ? list[index] : null)
  }

  const zoomPct = Math.round(view.zoom * 100)
  const atFit = view.zoom === 1 && view.panX === 0 && view.panY === 0
  const btn =
    'px-1.5 py-1 leading-none rounded text-[var(--ui-text-secondary)] ' +
    'hover:bg-[rgba(127,127,127,0.18)] active:bg-[rgba(127,127,127,0.28)]'

  return jsxs('div', {
    ref: containerRef,
    className: cn('relative w-full h-full min-h-[380px] select-none'),
    children: [
      jsx('canvas', {
        ref: canvasRef,
        onClick: handleClick,
        onPointerDown: handlePointerDown,
        onPointerMove: handlePointerMove,
        onPointerUp: endDrag,
        onPointerCancel: endDrag,
        onDoubleClick: resetView,
        style: { touchAction: 'none' },
        title: 'Click a desk to inspect · ⌘/Ctrl + scroll to zoom · drag to pan · double-click to fit',
        className: cn(
          'block w-full h-full rounded-md border border-[var(--ui-stroke-secondary)]',
          onPick ? (dragging ? 'cursor-grabbing' : 'cursor-grab') : '',
        ),
      }),
      jsxs('div', {
        className:
          'absolute right-2 top-2 flex items-center gap-0.5 rounded-md ' +
          'border border-[var(--ui-stroke-secondary)] bg-[var(--ui-bg)] px-0.5 py-0.5 ' +
          'text-xs shadow-sm',
        children: [
          jsx('button', {
            type: 'button',
            className: btn,
            title: 'Zoom out',
            onClick: () => applyZoom(view.zoom / 1.3),
            children: '\u2212',
          }),
          jsx('button', {
            type: 'button',
            className: cn(btn, 'min-w-[3.4rem] text-center font-medium tabular-nums'),
            title: 'Back to fit (100%)',
            onClick: resetView,
            children: zoomPct + '%',
          }),
          jsx('button', {
            type: 'button',
            className: btn,
            title: 'Zoom in',
            onClick: () => applyZoom(view.zoom * 1.3),
            children: '+',
          }),
        ],
      }),
      atFit
        ? jsx('span', {
            className:
              'absolute left-2 bottom-2 pointer-events-none text-[10px] ' +
              'text-[var(--ui-text-tertiary)]',
            children: '\u2318/Ctrl + scroll to zoom \u00b7 drag to pan',
          })
        : null,
    ],
  })
}

// ---------------------------------------------------------------------------
// Preferences (desktop-half-local, persisted with ctx.storage).
// ---------------------------------------------------------------------------
const PREFS_KEY = 'prefs'
const PREFS_DEFAULTS = {
  pollSeconds: 5,
  hideOffline: false,
  notifyOnChange: false,
  excludedProfileIds: [],
}
const POLL_CHOICES = ['2', '5', '15', '60']

function readPrefs(ctx) {
  let stored = {}
  try {
    stored = ctx.storage.get(PREFS_KEY, {}) || {}
  } catch (err) {
    stored = {}
  }
  const merged = { ...PREFS_DEFAULTS, ...stored }
  // Tolerate a hand-edited or older stored value.
  const secs = Number(merged.pollSeconds)
  merged.pollSeconds =
    Number.isFinite(secs) && secs >= 2 && secs <= 300
      ? Math.round(secs)
      : PREFS_DEFAULTS.pollSeconds
  merged.hideOffline = !!merged.hideOffline
  merged.notifyOnChange = !!merged.notifyOnChange
  merged.excludedProfileIds = Array.isArray(merged.excludedProfileIds)
    ? [...new Set(merged.excludedProfileIds.filter((id) => typeof id === 'string'))]
    : []
  return merged
}

function enabledProfiles(entries, excludedProfileIds) {
  const excluded = new Set(Array.isArray(excludedProfileIds) ? excludedProfileIds : [])
  return (Array.isArray(entries) ? entries : []).filter((e) => e && !excluded.has(e.profile))
}

// Aggregate the per-profile entries into the numbers the chips show.
function summarize(entries) {
  const list = Array.isArray(entries) ? entries : []
  let online = 0, busy = 0, sessions = 0, tokens = 0, cost = 0, agents = 0
  for (const e of list) {
    if (!e || typeof e !== 'object') continue
    if (e.online) online++
    if (e.busy) busy++
    sessions += Number(e.active_sessions) || 0
    tokens += Number(e.tokens_total) || 0
    cost += Number(e.cost_total) || 0
    agents += Number(e.active_agents) || 0
  }
  return { online, busy, sessions, tokens, cost, agents }
}

// Settings ▸ Plugins ▸ Office 3D. Built from the app's own settings rows so it
// looks like core Settings.
function OfficeSettingsPage({ ctx, prefs, update }) {
  const { pollSeconds, hideOffline, notifyOnChange, excludedProfileIds } = useValue(prefs)
  const query = useOfficeQuery(ctx, pollSeconds)
  const profiles = Array.isArray(query.data) ? query.data : []
  return jsxs('div', {
    className: 'flex flex-col',
    children: [
      jsx(ListRow, {
        title: 'Refresh interval',
        description:
          'How often the office asks the backend for profile state. The canvas animates continuously; this only controls the data poll.',
        action: jsx(SegmentedControl, {
          value: String(pollSeconds),
          onChange: (value) => update({ pollSeconds: Number(value) }),
          options: POLL_CHOICES.map((s) => ({ id: s, label: s + 's' })),
        }),
      }),
      jsx(ToggleRow, {
        checked: hideOffline,
        label: 'Hide offline profiles',
        description:
          'Draw only profiles that are online, so the office shows what is actually running.',
        onChange: (on) => update({ hideOffline: on }),
      }),
      jsx(ToggleRow, {
        checked: notifyOnChange,
        label: 'Notify when a profile changes state',
        description:
          'A desktop toast when a profile goes busy, idle or offline. The status-bar chip is the poller, so keep it enabled for this to fire.',
        onChange: (on) => update({ notifyOnChange: on }),
      }),
      jsxs('section', {
        className: 'flex flex-col gap-2 py-3',
        'aria-label': 'Visible profiles',
        children: [
          jsx('h3', { className: 'text-sm font-semibold text-[var(--ui-text-secondary)]', children: 'Visible profiles' }),
          jsx('p', { className: 'text-xs text-[var(--ui-text-tertiary)]', children: 'Choose which profiles appear in the office. New profiles are shown by default; this does not stop their gateways.' }),
          query.isError ? jsx('p', { children: 'Could not load profiles. Check the backend and try again.' }) : null,
          query.isLoading ? jsx('p', { children: 'Loading profiles…' }) : null,
          jsx('div', {
            className: 'flex flex-wrap gap-2',
            children: profiles.map((entry) => {
              const enabled = !excludedProfileIds.includes(entry.profile)
              return jsx('button', {
                type: 'button',
                'aria-pressed': enabled,
                className: 'rounded-md border px-3 py-1 text-sm',
                style: {
                  backgroundColor: enabled ? 'var(--ui-accent)' : 'var(--ui-bg-tertiary)',
                  color: enabled ? 'var(--ui-bg-editor)' : 'var(--ui-text-primary)',
                  borderColor: enabled ? 'var(--ui-accent)' : 'var(--ui-stroke-secondary)',
                },
                onClick: () => update((current) => ({
                  excludedProfileIds: current.excludedProfileIds.includes(entry.profile)
                    ? current.excludedProfileIds.filter((id) => id !== entry.profile)
                    : [...current.excludedProfileIds, entry.profile],
                })),
                children: entry.profile,
              }, entry.profile)
            }),
          }),
        ],
      }),
    ],
  })
}

// Status-bar chip: a one-glance summary that is always mounted, so it is also
// where the optional state-change notifications come from.
function OfficeStatusChip({ ctx, prefs }) {
  const { pollSeconds, notifyOnChange, hideOffline, excludedProfileIds } = useValue(prefs)
  const epoch = useGatewayActivationEpoch()
  const query = useOfficeQuery(ctx, pollSeconds)
  const entries = useMemo(() => {
    const enabled = enabledProfiles(query.data, excludedProfileIds)
    return hideOffline ? enabled.filter((e) => e.online) : enabled
  }, [query.data, excludedProfileIds, hideOffline])
  const stats = useMemo(() => summarize(entries), [entries])

  // Opt-in: toast when a profile changes state. Seeded from the first payload
  // so enabling the setting (or opening the app) never fires a burst.
  const seenRef = useRef(null)
  useEffect(() => {
    if (!notifyOnChange) { seenRef.current = null; return }
    const next = new Map()
    for (const e of entries) {
      if (e && e.profile) {
        next.set(e.profile, e.busy ? 'busy' : e.online ? 'idle' : 'offline')
      }
    }
    const prev = seenRef.current?.epoch === epoch ? seenRef.current.states : null
    seenRef.current = { epoch, states: next }
    if (!prev || next.size === 0) return
    for (const [profile, state] of next) {
      const before = prev.get(profile)
      if (before && before !== state) {
        host.notify({
          kind: 'info',
          title: 'Office 3D',
          message: profileName(entries.find(e => e && e.profile === profile)) + ' is now ' + state,
          action: { label: 'Open office', onClick: () => host.navigate(OFFICE_PATH) },
        })
      }
    }
  }, [entries, notifyOnChange, epoch])

  const hasData = Array.isArray(query.data)
  const label = !hasData
    ? '—'
    : stats.busy > 0
      ? stats.busy + ' busy'
      : stats.online + ' online'

  return jsx(Tip, {
    label:
      'Office 3D — ' + stats.online + ' online · ' + stats.busy + ' busy · ' +
      stats.sessions + ' active session' + (stats.sessions === 1 ? '' : 's'),
    children: jsxs('button', {
      type: 'button',
      onClick: () => host.navigate(OFFICE_PATH),
      className: cn(
        'inline-flex h-full items-center gap-1 px-1.5 text-[0.6875rem]',
        'text-(--ui-text-tertiary) hover:text-(--ui-text-secondary)',
      ),
      children: [
        jsx('span', { 'aria-hidden': true, children: '🏢' }),
        jsx('span', { className: 'tabular-nums', children: label }),
      ],
    }),
  })
}

// Page overview uses enabled profiles, including offline ones.
function profileOverview(entries) {
  const list = Array.isArray(entries) ? entries : []
  let working = 0, idle = 0, offline = 0
  for (const e of list) {
    if (!e.online) offline++
    else if (e.busy) working++
    else idle++
  }
  return { total: list.length, working, idle, offline }
}

function officeView(entries, hideOffline, selectedProfile, excludedProfileIds) {
  const all = enabledProfiles(entries, excludedProfileIds)
  const visible = hideOffline ? all.filter((e) => e.online) : all
  // Offline-only filtering retains selection; explicitly disabled profiles do not.
  const selected = all.find((e) => e.profile === selectedProfile) || null
  return { all, visible, selected, selectedIndex: selected ? visible.indexOf(selected) : -1 }
}

function OfficeOverview({ entries }) {
  const stats = profileOverview(entries)
  return jsxs('section', {
    'aria-label': 'Global profile overview',
    'data-office-overview': true,
    className: 'flex flex-col gap-2',
    children: [
      jsx('div', {
        className: 'grid grid-cols-2 sm:grid-cols-4 gap-2',
        children: [['total', 'Total'], ['working', 'Working'], ['idle', 'Idle'], ['offline', 'Offline']].map(([key, label]) =>
          jsxs('div', {
            className: 'flex items-baseline gap-2 px-3 py-2 rounded-md border border-[var(--ui-stroke-secondary)]',
            children: [
              jsx('span', { className: 'text-lg font-semibold tabular-nums text-[var(--ui-text-secondary)]', 'data-count': key, children: stats[key] }),
              jsx('span', { className: 'text-xs text-[var(--ui-text-tertiary)]', children: label }),
            ],
          }, key)),
      }),
      jsx('p', {
        className: 'text-xs text-[var(--ui-text-tertiary)]',
        children: 'Enabled profiles · Working = online with recent session activity · Idle = online, not working · Offline = not online.',
      }),
    ],
  })
}

// ---------------------------------------------------------------------------
// Opening a profile in the main window.
// ---------------------------------------------------------------------------

// Always-available door: a fresh chat draft in that profile (the app switches
// the active backend for us).
function openProfileChat(profile, label) {
  try {
    host.newChat(profile)
  } catch (err) {
    host.notifyError(err, 'Could not open ' + label + "'s chat")
  }
}

// Resolve a profile's most recent session through the app's OWN RPC, so we can
// open it core-style. Only session METADATA is read here (id/title/timestamps) —
// never message content. Returns null when nothing resolves, and the caller
// falls back to a fresh chat. Any RPC failure (older gateway, unknown profile,
// a rejected param) degrades to null rather than throwing.
async function resolveLatestSession(profile) {
  try {
    const res = await host.request('session.list', {
      profile,
      limit: 1,
      scope: 'stored',
    })
    const rows = res && Array.isArray(res.sessions) ? res.sessions : []
    const first = rows[0]
    const id = first && (first.session_id || first.id)
    return id ? String(id) : null
  } catch (err) {
    return null
  }
}

function openStoredSession(profile, sessionId) {
  Promise.resolve(host.openSession(sessionId, { profile })).catch((err) =>
    host.notifyError(err, 'Could not open that session'),
  )
}

// One label/value row in the detail panel.
function OfficeMetric({ label, value, tone }) {
  return jsxs('div', {
    className: 'flex items-baseline justify-between gap-3',
    children: [
      jsx('span', {
        className: 'text-xs text-[var(--ui-text-tertiary)]',
        children: label,
      }),
      jsx('span', {
        className: 'text-sm font-semibold tabular-nums text-[var(--ui-text-secondary)]',
        style: tone ? { color: tone } : undefined,
        children: value,
      }),
    ],
  })
}

function OfficeDetailPanel({ entry, onClose }) {
  const pcolor = profileColor(entry.profile) || '#888'
  const state = entry.busy ? 'busy' : entry.online ? 'idle' : 'offline'
  const [sessionId, setSessionId] = useState(null)

  // Resolve the profile's newest session lazily, so "Open latest session" only
  // shows up when there is one to open.
  useEffect(() => {
    let cancelled = false
    setSessionId(null)
    resolveLatestSession(entry.profile).then((id) => {
      if (!cancelled) setSessionId(id)
    })
    return () => {
      cancelled = true
    }
  }, [entry.profile])

  const idle =
    entry.online && !entry.busy && typeof entry.idle_since === 'number'
      ? formatIdle(Date.now() - entry.idle_since * 1000)
      : null

  const button = (label, onClick, primary) =>
    jsx('button', {
      type: 'button',
      onClick,
      className: cn(
        'px-2.5 py-1 rounded-md text-xs font-medium border',
        primary
          ? 'border-[var(--ui-accent)] text-[var(--ui-accent)] hover:bg-[var(--ui-accent)] hover:text-[var(--ui-bg)]'
          : 'border-[var(--ui-stroke-secondary)] text-[var(--ui-text-secondary)] hover:text-[var(--ui-text)]',
      ),
      children: label,
    })

  return jsxs('div', {
    className: 'flex flex-col gap-2.5 p-3 rounded-md border border-[var(--ui-stroke-secondary)] bg-[var(--ui-bg)]',
    children: [
      jsxs('div', {
        className: 'flex flex-wrap items-center gap-2 min-w-0',
        children: [
          jsx('span', {
            className: 'inline-block h-2.5 w-2.5 rounded-full shrink-0',
            style: { backgroundColor: pcolor },
          }),
          jsx('span', {
            className: 'min-w-0 max-w-full text-sm font-semibold text-[var(--ui-text-secondary)] truncate',
            children: profileName(entry),
          }),
          jsx('span', {
            className: 'text-xs text-[var(--ui-text-tertiary)]',
            children: idle ? '· ' + state + ' · ' + idle : '· ' + state,
          }),
          jsx('span', { className: 'flex-1' }),
          jsx('button', {
            type: 'button',
            onClick: onClose,
            title: 'Close',
            'aria-label': 'Close profile details',
            className: 'text-xs text-[var(--ui-text-tertiary)] hover:text-[var(--ui-text-secondary)]',
            children: '✕',
          }),
        ],
      }),
      jsx(OfficeMetric, { label: 'Sessions active in last 90s', value: String(entry.active_sessions | 0) }),
      jsx(OfficeMetric, { label: 'Unended recorded sessions', value: String(entry.open_sessions | 0) }),
      jsx(OfficeMetric, { label: 'Gateway-reported agents', value: String(entry.active_agents | 0) }),
      jsx(OfficeMetric, { label: 'Recorded-session tokens', value: formatCompact(Number(entry.tokens_total) || 0) }),
      jsx(OfficeMetric, {
        label: 'Recorded-session cost',
        value: '$' + (Number(entry.cost_total) || 0).toFixed(2),
        tone: Number(entry.cost_total) > 0 ? '#ffd479' : undefined,
      }),
      jsxs('div', {
        className: 'flex flex-wrap gap-2 pt-0.5',
        children: [
          button('Open chat', () => openProfileChat(entry.profile, profileName(entry)), true),
          sessionId
            ? button('Open latest session', () => openStoredSession(entry.profile, sessionId))
            : null,
        ],
      }),
      jsx('div', {
        className: 'text-[10px] leading-snug text-[var(--ui-text-tertiary)]',
        children:
          'Usage sums all recorded sessions in this profile’s state.db, not today or this visit. Tokens = input + output; cost = actual USD, falling back to estimated. Missing or unreadable data returns zero. Recent activity does not necessarily mean a running task; unended sessions may be stale. Agents are gateway-reported, not live desktop chats.',
      }),
      jsxs('div', {
        className: 'flex flex-col gap-2 border-t border-[var(--ui-stroke-secondary)] pt-2',
        children: [
      entry.description
        ? jsx('p', { className: 'text-xs text-[var(--ui-text-secondary)]', 'data-office-role': true, children: entry.description })
        : null,
      jsx(OfficeMetric, { label: 'Equipo', value: teamOf(entry.profile).label }),
      jsx(OfficeMetric, { label: 'Puesto', value: rigOf(entry.profile).name }),
      entry.model ? jsx(OfficeMetric, { label: 'Modelo (última sesión)', value: String(entry.model) }) : null,
      entry.sessions_24h != null ? jsx(OfficeMetric, { label: 'Sesiones iniciadas en 24 h', value: String(entry.sessions_24h) }) : null,
      entry.tokens_24h != null ? jsx(OfficeMetric, { label: 'Tokens de esas sesiones', value: formatCompact(Number(entry.tokens_24h) || 0) }) : null,
      entry.last_session_activity
        ? jsx(OfficeMetric, { label: 'Última actividad', value: new Date(entry.last_session_activity * 1000).toLocaleString('es-PE') })
        : null,
        ],
      }),
    ],
  })
}

function OfficeLeaderboard({ entries, selectedProfile, onSelect }) {
  const [metric, setMetric] = useState('tokens')
  const rows = useMemo(() => {
    const list = (Array.isArray(entries) ? entries : []).slice()
    list.sort((a, b) => leaderValue(b, metric) - leaderValue(a, metric))
    return list
  }, [entries, metric])

  const body = rows.map((entry, i) =>
    jsxs('button', {
      type: 'button',
      onClick: () => onSelect(entry),
      'data-profile-row': entry.profile,
      className: cn(
        'flex w-full min-w-0 items-center gap-2 px-2 py-2 rounded-md text-left',
        entry.profile === selectedProfile
          ? 'bg-[var(--ui-accent)]/15'
          : 'hover:bg-[var(--ui-bg)]',
      ),
      children: [
        jsx('span', {
          className: 'w-4 text-right text-[10px] tabular-nums text-[var(--ui-text-tertiary)]',
          children: String(i + 1),
        }),
        jsx('span', {
          className: 'inline-block h-2 w-2 rounded-full shrink-0',
          style: { backgroundColor: profileColor(entry.profile) || '#888' },
        }),
        jsx('span', {
          className: 'flex-1 min-w-0 truncate text-xs text-[var(--ui-text-secondary)]',
          children: profileName(entry) + ' (' + entry.profile + ')',
        }),
        jsx('span', {
          className: 'text-xs font-semibold tabular-nums text-[var(--ui-text-secondary)]',
          children: metric === 'tokens'
            ? formatCompact(Number(entry.tokens_total) || 0)
            : '$' + (Number(entry.cost_total) || 0).toFixed(2),
        }),
      ],
    }, entry.profile))

  return jsxs('div', {
    className: 'flex flex-col gap-2 p-3 rounded-md border border-[var(--ui-stroke-secondary)] bg-[var(--ui-bg)]',
    children: [
      jsxs('div', {
        className: 'flex flex-wrap items-center justify-between gap-2',
        children: [
          jsx('span', {
            className: 'text-xs font-semibold text-[var(--ui-text-secondary)]',
            children: 'Recorded-session usage',
          }),
          jsx(SegmentedControl, {
            value: metric,
            onChange: (value) => setMetric(value === 'cost' ? 'cost' : 'tokens'),
            options: [
              { id: 'tokens', label: 'tokens' },
              { id: 'cost', label: 'cost' },
            ],
          }),
        ],
      }),
      body.length
        ? jsx('div', { className: 'flex flex-col gap-0.5 max-h-[360px] overflow-y-auto min-w-0', children: body })
        : jsx('div', {
            className: 'text-xs text-[var(--ui-text-tertiary)]',
            children: 'No profiles to rank yet.',
          }),
      jsx('div', {
        className: 'text-[10px] leading-snug text-[var(--ui-text-tertiary)]',
        children: 'Visible profiles only · All recorded sessions (not today). Cost uses actual USD or estimated fallback. Click a profile to inspect.',
      }),
    ],
  })
}

// Which number the leaderboard ranks on.
function leaderValue(entry, metric) {
  if (!entry || typeof entry !== 'object') return 0
  return metric === 'cost'
    ? Number(entry.cost_total) || 0
    : Number(entry.tokens_total) || 0
}

function OfficePage({ ctx, prefs }) {
  const { pollSeconds, hideOffline, excludedProfileIds = [] } = useValue(prefs)
  const [selectedProfile, setSelectedProfile] = useState(null)
  const epoch = useGatewayActivationEpoch()
  useEffect(() => { setSelectedProfile(null) }, [epoch])
  // Pause polling while the document is hidden (other tab / minimized).
  // Canvas rAF already stops on visibilitychange; the query must too,
  // otherwise we keep opening backend work on a page nobody sees.
  // The status-bar chip polls the same query key, so this never doubles up.
  const query = useOfficeQuery(ctx, pollSeconds)

  // Selecting a desk or a leaderboard row. Held by profile NAME, not index, so
  // it survives a re-sort or a filtered-out row.
  const pick = (entry) => setSelectedProfile(entry && entry.profile ? entry.profile : null)

  let body
  if (query.isLoading) {
    body = jsx('div', {
      className: 'w-full h-[420px]',
      children: jsx(Skeleton, { className: 'w-full h-full rounded-md' }),
    })
  } else if (query.isError) {
    body = jsx(ErrorState, {
      title: 'Could not load office state',
      description: String(query.error && query.error.message ? query.error.message : query.error || 'unknown error'),
    })
  } else {
    const { all, visible: entries, selected: selectedEntry, selectedIndex } = officeView(query.data, hideOffline, selectedProfile, excludedProfileIds)
    const empty = all.length === 0
      ? jsx(EmptyState, { title: 'No enabled profiles', description: 'Enable profiles in Office 3D Settings, or check the backend response.' })
      : entries.length === 0
        ? jsx(EmptyState, { title: 'Every profile is offline', description: 'Offline profiles are hidden. Turn off "Hide offline profiles" in Settings to see their desks and usage.' })
        : null
    body = jsxs('div', {
      className: 'flex flex-col gap-3 min-w-0',
      children: [
        jsx(OfficeOverview, { entries: all }),
        jsx('p', {
          className: 'text-xs text-[var(--ui-text-tertiary)]',
          'data-office-filter': true,
          children: 'Showing ' + entries.length + ' of ' + all.length + ' profiles in scene and usage list' + (hideOffline ? ' · Offline hidden' : ' · Offline included'),
        }),
        jsxs('div', {
          className: 'grid grid-cols-1 lg:grid-cols-[minmax(0,1fr)_300px] items-start gap-3 min-w-0',
          children: [
            jsx('div', {
              className: 'min-w-0',
              style: empty ? undefined : { height: 'clamp(480px, 74vh, 920px)' },
              children: empty || jsx(OfficeCanvas, { entries, selectedIndex, onPick: pick }),
            }),
            jsxs('aside', {
              'aria-label': 'Profile usage and details',
              className: 'min-w-0 w-full flex flex-col gap-2',
              children: [
                selectedEntry && selectedIndex < 0
                  ? jsx('p', { className: 'text-xs text-[var(--ui-text-tertiary)]', children: profileName(selectedEntry) + ' is hidden from the scene/list. Details remain selected.' })
                  : null,
                selectedEntry
                  ? jsx(OfficeDetailPanel, { key: selectedEntry.profile, entry: selectedEntry, onClose: () => setSelectedProfile(null) })
                  : selectedProfile && !excludedProfileIds.includes(selectedProfile)
                    ? jsx('p', { className: 'text-xs text-[var(--ui-text-tertiary)]', children: 'The selected profile is no longer in the backend response.' })
                    : null,
                jsx(OfficeLeaderboard, { entries, selectedProfile, onSelect: pick }),
              ],
            }),
          ],
        }),
      ],
    })
  }

  return jsx('div', {
    className: 'flex flex-col gap-3 p-4 w-full h-full min-h-0 min-w-0 overflow-y-auto',
    'data-office-page': true,
    children: [
      jsxs('div', {
        className: 'flex flex-wrap items-baseline justify-between gap-2',
        children: [
          jsx('h1', {
            className: 'text-lg font-semibold text-[var(--ui-text-secondary)]',
            children: 'Office 3D',
          }),
          jsx('span', {
            className: 'text-xs text-[var(--ui-text-tertiary)]',
            children:
              'Isometric 2D · click a desk to inspect · ⌘/Ctrl + scroll to zoom · ' +
              'refreshes every ' + pollSeconds + 's',
          }),
        ],
      }),
      body,
    ],
  })
}

// ---------------------------------------------------------------------------
// Plugin registration.
// ---------------------------------------------------------------------------
export default {
  id: 'office-3d',
  name: 'Office 3D',
  defaultEnabled: true,
  register(c) {
    const ctx = c
    // Desktop-half-local preferences, shared by every surface through one atom
    // and persisted with ctx.storage.
    const prefs = atom(readPrefs(ctx))
    const update = (patch) => {
      const current = prefs.get()
      const next = { ...current, ...(typeof patch === 'function' ? patch(current) : patch) }
      prefs.set(next)
      try {
        ctx.storage.set(PREFS_KEY, next)
      } catch (err) {
        // A storage failure must not break the settings page.
      }
    }
    const openOffice = () => host.navigate(OFFICE_PATH)

    c.register({
      id: 'page',
      area: ROUTES_AREA,
      data: { path: OFFICE_PATH },
      render: () => jsx(OfficePage, { ctx, prefs }),
    })
    c.register({
      id: 'nav',
      area: SIDEBAR_NAV_AREA,
      data: { path: OFFICE_PATH, label: 'Office', codicon: 'home' },
    })
    // Status-bar chip: the always-mounted summary, and the poller that feeds
    // the optional state-change notifications.
    c.register({
      id: 'status',
      area: STATUSBAR_AREAS.right,
      order: 120,
      render: () => jsx(OfficeStatusChip, { ctx, prefs }),
    })
    c.register({
      id: 'palette-open',
      area: PALETTE_AREA,
      data: {
        id: 'office-3d.open.row',
        label: 'Open Office 3D',
        keywords: ['office', 'profiles', 'agents', 'busy', 'desk'],
        // Render the live keybind combo as the row's hotkey hint.
        action: 'office-3d.open',
        run: openOffice,
      },
    })
    c.register({
      id: 'keybind-open',
      area: KEYBINDS_AREA,
      data: {
        id: 'office-3d.open',
        label: 'Open Office 3D',
        category: 'view',
        defaults: ['mod+shift+o'],
        run: openOffice,
      },
    })
    // Settings ▸ Plugins ▸ Office 3D. Feature-detected so the plugin still
    // loads on hosts that predate ctx.registerSettingsPage.
    ctx.registerSettingsPage?.({
      id: 'settings',
      title: 'Office 3D',
      icon: 'organization',
      order: 0,
      render: () => jsx(OfficeSettingsPage, { ctx, prefs, update }),
    })
  },
}