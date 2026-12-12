/* Handwriting pad: pointer events with pen pressure, palm rejection while a pen is in use,
   undo, and export of just the written area as a PNG for the handwriting reader and OneNote. */
(function () {
  "use strict";

  function InkPad(canvas, opts) {
    this.canvas = canvas;
    this.ctx = canvas.getContext("2d");
    this.strokes = [];
    this.current = null;
    this.activePointer = null;
    this.lastPenAt = 0;
    this.onChange = (opts && opts.onChange) || function () {};
    this.onIdle = (opts && opts.onIdle) || function () {};
    this.idleMs = (opts && opts.idleMs) || 1200;
    this._idleTimer = null;
    this._bind();
    this.resize();
  }

  InkPad.prototype.resize = function () {
    var r = this.canvas.getBoundingClientRect();
    var dpr = window.devicePixelRatio || 1;
    this.canvas.width = Math.max(1, Math.round(r.width * dpr));
    this.canvas.height = Math.max(1, Math.round(r.height * dpr));
    this.ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    this.redraw();
  };

  InkPad.prototype._bind = function () {
    var self = this, c = this.canvas;
    c.addEventListener("pointerdown", function (e) {
      if (e.pointerType === "pen") self.lastPenAt = Date.now();
      // Palm rejection: while a pen is (or was just) in use, ignore touches.
      if (e.pointerType === "touch" && Date.now() - self.lastPenAt < 1500) return;
      if (self.activePointer !== null) return;
      if (e.button > 0 && e.pointerType === "mouse") return;
      if (e.pointerType === "pen" && e.buttons === 32) { self.eraseAt(self._pt(e)); return; } // pen eraser end
      e.preventDefault();
      c.setPointerCapture(e.pointerId);
      self.activePointer = e.pointerId;
      self.current = { pen: e.pointerType === "pen", pts: [self._pt(e)] };
      self.strokes.push(self.current);
      clearTimeout(self._idleTimer);
      self.redraw();
    });
    c.addEventListener("pointermove", function (e) {
      if (e.pointerId !== self.activePointer || !self.current) return;
      e.preventDefault();
      if (e.pointerType === "pen") self.lastPenAt = Date.now();
      var evs = e.getCoalescedEvents ? e.getCoalescedEvents() : [e];
      if (!evs.length) evs = [e];
      for (var i = 0; i < evs.length; i++) self.current.pts.push(self._pt(evs[i]));
      self._drawTail(self.current);
    });
    function end(e) {
      if (e.pointerId !== self.activePointer) return;
      self.activePointer = null;
      if (self.current && self.current.pts.length === 1) self.current.pts.push(self.current.pts[0]);
      self.current = null;
      self.redraw();
      self.onChange();
      clearTimeout(self._idleTimer);
      self._idleTimer = setTimeout(function () { if (self.strokes.length) self.onIdle(); }, self.idleMs);
    }
    c.addEventListener("pointerup", end);
    c.addEventListener("pointercancel", end);
  };

  InkPad.prototype._pt = function (e) {
    var r = this.canvas.getBoundingClientRect();
    // Mouse and most fingers report 0 or 0.5; only trust real pen pressure.
    var p = e.pointerType === "pen" && e.pressure > 0 ? e.pressure : 0.5;
    return [e.clientX - r.left, e.clientY - r.top, p];
  };

  InkPad.prototype._width = function (s, p) { return s.pen ? 1.2 + p * 3.6 : 3; };

  InkPad.prototype._seg = function (ctx, s, a, b) {
    ctx.lineWidth = this._width(s, (a[2] + b[2]) / 2);
    ctx.beginPath();
    ctx.moveTo(a[0], a[1]);
    ctx.lineTo(b[0], b[1]);
    ctx.stroke();
  };

  InkPad.prototype._drawStroke = function (ctx, s, dx, dy) {
    ctx.strokeStyle = "#1c1c1e";
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    dx = dx || 0; dy = dy || 0;
    for (var i = 1; i < s.pts.length; i++) {
      var a = s.pts[i - 1], b = s.pts[i];
      this._seg(ctx, s, [a[0] - dx, a[1] - dy, a[2]], [b[0] - dx, b[1] - dy, b[2]]);
    }
  };

  InkPad.prototype._drawTail = function (s) {
    var n = s.pts.length;
    if (n < 2) return;
    this.ctx.strokeStyle = "#1c1c1e";
    this.ctx.lineCap = "round";
    this._seg(this.ctx, s, s.pts[n - 2], s.pts[n - 1]);
  };

  InkPad.prototype.redraw = function () {
    var r = this.canvas.getBoundingClientRect();
    this.ctx.clearRect(0, 0, r.width, r.height);
    for (var i = 0; i < this.strokes.length; i++) this._drawStroke(this.ctx, this.strokes[i]);
  };

  InkPad.prototype.eraseAt = function (pt) {
    this.strokes = this.strokes.filter(function (s) {
      return !s.pts.some(function (q) { return Math.hypot(q[0] - pt[0], q[1] - pt[1]) < 12; });
    });
    this.redraw();
    this.onChange();
  };

  InkPad.prototype.undo = function () { this.strokes.pop(); this.redraw(); this.onChange(); };
  InkPad.prototype.clear = function () { this.strokes = []; this.redraw(); this.onChange(); };
  InkPad.prototype.isEmpty = function () { return this.strokes.length === 0; };

  /** PNG of just the written area (dark ink on white, with margin), or null when empty. */
  InkPad.prototype.toPng = function () {
    if (!this.strokes.length) return Promise.resolve(null);
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    this.strokes.forEach(function (s) { s.pts.forEach(function (p) {
      minX = Math.min(minX, p[0]); minY = Math.min(minY, p[1]); maxX = Math.max(maxX, p[0]); maxY = Math.max(maxY, p[1]);
    }); });
    var pad = 16, scale = 2;
    var w = Math.max(50, Math.ceil(maxX - minX + pad * 2)), h = Math.max(50, Math.ceil(maxY - minY + pad * 2));
    var off = document.createElement("canvas");
    off.width = w * scale; off.height = h * scale;
    var ctx = off.getContext("2d");
    ctx.scale(scale, scale);
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, w, h);
    var self = this;
    this.strokes.forEach(function (s) { self._drawStroke(ctx, s, minX - pad, minY - pad); });
    return new Promise(function (res) { off.toBlob(res, "image/png"); });
  };

  window.InkPad = InkPad;
})();
