import { normalizeViewerZoomLevel, parsePresentation, toPptxViewerError, PptxFontManager, performanceNow, performanceMeasurement, NormalizedPresentationViewer } from './internal.js';
export { OFFICE_FONT_FALLBACKS, PptxViewerError, createPptxThumbnailRenderer, extractPresentationBlocks, initWasm, parsePresentation, presentationParsingDefaults, resolvePptxFontFamily, setWasmSource } from './internal.js';

// ../../node_modules/.pnpm/preact@10.29.8/node_modules/preact/dist/preact.module.js
var n;
var l;
var u;
var i;
var r;
var o;
var e;
var f;
var c;
var a;
var s;
var h;
var p;
var v;
var d = {};
var w = [];
var _ = /acit|ex(?:s|g|n|p|$)|rph|grid|ows|mnc|ntw|ine[ch]|zoo|^ord|itera/i;
var g = Array.isArray;
function m(n2, l3) {
  for (var u4 in l3) n2[u4] = l3[u4];
  return n2;
}
function b(n2) {
  n2 && n2.parentNode && n2.parentNode.removeChild(n2);
}
function k(l3, u4, t3) {
  var i3, r3, o3, e3 = {};
  for (o3 in u4) "key" == o3 ? i3 = u4[o3] : "ref" == o3 ? r3 = u4[o3] : e3[o3] = u4[o3];
  if (arguments.length > 2 && (e3.children = arguments.length > 3 ? n.call(arguments, 2) : t3), "function" == typeof l3 && null != l3.defaultProps) for (o3 in l3.defaultProps) void 0 === e3[o3] && (e3[o3] = l3.defaultProps[o3]);
  return x(l3, e3, i3, r3, null);
}
function x(n2, t3, i3, r3, o3) {
  var e3 = { type: n2, props: t3, key: i3, ref: r3, __k: null, __: null, __b: 0, __e: null, __c: null, constructor: void 0, __v: null == o3 ? ++u : o3, __i: -1, __u: 0 };
  return null == o3 && null != l.vnode && l.vnode(e3), e3;
}
function S(n2) {
  return n2.children;
}
function C(n2, l3) {
  this.props = n2, this.context = l3;
}
function $(n2, l3) {
  if (null == l3) return n2.__ ? $(n2.__, n2.__i + 1) : null;
  for (var u4; l3 < n2.__k.length; l3++) if (null != (u4 = n2.__k[l3]) && null != u4.__e) return u4.__e;
  return "function" == typeof n2.type ? $(n2) : null;
}
function I(n2) {
  if (n2.__P && n2.__d) {
    var u4 = n2.__v, t3 = u4.__e, i3 = [], r3 = [], o3 = m({}, u4);
    o3.__v = u4.__v + 1, l.vnode && l.vnode(o3), q(n2.__P, o3, u4, n2.__n, n2.__P.namespaceURI, 32 & u4.__u ? [t3] : null, i3, null == t3 ? $(u4) : t3, !!(32 & u4.__u), r3), o3.__v = u4.__v, o3.__.__k[o3.__i] = o3, D(i3, o3, r3), u4.__e = u4.__ = null, o3.__e != t3 && P(o3);
  }
}
function P(n2) {
  if (null != (n2 = n2.__) && null != n2.__c) return n2.__e = n2.__c.base = null, n2.__k.some(function(l3) {
    if (null != l3 && null != l3.__e) return n2.__e = n2.__c.base = l3.__e;
  }), P(n2);
}
function A(n2) {
  (!n2.__d && (n2.__d = true) && i.push(n2) && !H.__r++ || r != l.debounceRendering) && ((r = l.debounceRendering) || o)(H);
}
function H() {
  try {
    for (var n2, l3 = 1; i.length; ) i.length > l3 && i.sort(e), n2 = i.shift(), l3 = i.length, I(n2);
  } finally {
    i.length = H.__r = 0;
  }
}
function L(n2, l3, u4, t3, i3, r3, o3, e3, f4, c3, a3) {
  var s3, h3, p3, v3, y3, _3, g4 = t3 && t3.__k || w, m3 = l3.length;
  for (f4 = T(u4, l3, g4, f4, m3), s3 = 0; s3 < m3; s3++) null != (p3 = u4.__k[s3]) && (h3 = -1 != p3.__i && g4[p3.__i] || d, p3.__i = s3, _3 = q(n2, p3, h3, i3, r3, o3, e3, f4, c3, a3), v3 = p3.__e, p3.ref && h3.ref != p3.ref && (h3.ref && J(h3.ref, null, p3), a3.push(p3.ref, p3.__c || v3, p3)), null == y3 && null != v3 && (y3 = v3), 4 & p3.__u ? (f4 = j(p3, f4, n2), h3.__e && (h3.__e = null)) : "function" == typeof p3.type && void 0 !== _3 ? f4 = _3 : v3 && (f4 = v3.nextSibling), p3.__u &= -7);
  return u4.__e = y3, f4;
}
function T(n2, l3, u4, t3, i3) {
  var r3, o3, e3, f4, c3, a3 = u4.length, s3 = a3, h3 = 0;
  for (n2.__k = new Array(i3), r3 = 0; r3 < i3; r3++) null != (o3 = l3[r3]) && "boolean" != typeof o3 && "function" != typeof o3 ? ("string" == typeof o3 || "number" == typeof o3 || "bigint" == typeof o3 || o3.constructor == String ? o3 = n2.__k[r3] = x(null, o3, null, null, null) : g(o3) ? o3 = n2.__k[r3] = x(S, { children: o3 }, null, null, null) : void 0 === o3.constructor && o3.__b > 0 ? o3 = n2.__k[r3] = x(o3.type, o3.props, o3.key, o3.ref ? o3.ref : null, o3.__v) : n2.__k[r3] = o3, f4 = r3 + h3, o3.__ = n2, o3.__b = n2.__b + 1, e3 = null, -1 != (c3 = o3.__i = O(o3, u4, f4, s3)) && (s3--, (e3 = u4[c3]) && (e3.__u |= 2)), null == e3 || null == e3.__v ? (-1 == c3 && (i3 > a3 ? h3-- : i3 < a3 && h3++), "function" != typeof o3.type && (o3.__u |= 4)) : c3 != f4 && (c3 == f4 - 1 ? h3-- : c3 == f4 + 1 ? h3++ : (c3 > f4 ? h3-- : h3++, o3.__u |= 4))) : n2.__k[r3] = null;
  if (s3) for (r3 = 0; r3 < a3; r3++) null != (e3 = u4[r3]) && 0 == (2 & e3.__u) && (e3.__e == t3 && (t3 = $(e3)), K(e3, e3));
  return t3;
}
function j(n2, l3, u4) {
  var t3, i3;
  if ("function" == typeof n2.type) {
    for (t3 = n2.__k, i3 = 0; t3 && i3 < t3.length; i3++) t3[i3] && (t3[i3].__ = n2, l3 = j(t3[i3], l3, u4));
    return l3;
  }
  n2.__e != l3 && (l3 && n2.type && !l3.parentNode && (l3 = $(n2)), l3 = u4.insertBefore(n2.__e, l3 || null));
  do {
    l3 = l3 && l3.nextSibling;
  } while (null != l3 && 8 == l3.nodeType);
  return l3;
}
function F(n2, l3) {
  return l3 = l3 || [], null == n2 || "boolean" == typeof n2 || (g(n2) ? n2.some(function(n3) {
    F(n3, l3);
  }) : l3.push(n2)), l3;
}
function O(n2, l3, u4, t3) {
  var i3, r3, o3, e3 = n2.key, f4 = n2.type, c3 = l3[u4], a3 = null != c3 && 0 == (2 & c3.__u);
  if (null === c3 && null == e3 || a3 && e3 == c3.key && f4 == c3.type) return u4;
  if (t3 > (a3 ? 1 : 0)) {
    for (i3 = u4 - 1, r3 = u4 + 1; i3 >= 0 || r3 < l3.length; ) if (null != (c3 = l3[o3 = i3 >= 0 ? i3-- : r3++]) && 0 == (2 & c3.__u) && e3 == c3.key && f4 == c3.type) return o3;
  }
  return -1;
}
function z(n2, l3, u4) {
  "-" == l3[0] ? n2.setProperty(l3, null == u4 ? "" : u4) : n2[l3] = null == u4 ? "" : "number" != typeof u4 || _.test(l3) ? u4 : u4 + "px";
}
function N(n2, l3, u4, t3, i3) {
  var r3, o3;
  n: if ("style" == l3) if ("string" == typeof u4) n2.style.cssText = u4;
  else {
    if ("string" == typeof t3 && (n2.style.cssText = t3 = ""), t3) for (l3 in t3) u4 && l3 in u4 || z(n2.style, l3, "");
    if (u4) for (l3 in u4) t3 && u4[l3] == t3[l3] || z(n2.style, l3, u4[l3]);
  }
  else if ("o" == l3[0] && "n" == l3[1]) r3 = l3 != (l3 = l3.replace(s, "$1")), o3 = l3.toLowerCase(), l3 = o3 in n2 || "onFocusOut" == l3 || "onFocusIn" == l3 ? o3.slice(2) : l3.slice(2), n2.l || (n2.l = {}), n2.l[l3 + r3] = u4, u4 ? t3 ? u4[a] = t3[a] : (u4[a] = h, n2.addEventListener(l3, r3 ? v : p, r3)) : n2.removeEventListener(l3, r3 ? v : p, r3);
  else {
    if ("http://www.w3.org/2000/svg" == i3) l3 = l3.replace(/xlink(H|:h)/, "h").replace(/sName$/, "s");
    else if ("width" != l3 && "height" != l3 && "href" != l3 && "list" != l3 && "form" != l3 && "tabIndex" != l3 && "download" != l3 && "rowSpan" != l3 && "colSpan" != l3 && "role" != l3 && "popover" != l3 && l3 in n2) try {
      n2[l3] = null == u4 ? "" : u4;
      break n;
    } catch (n3) {
    }
    "function" == typeof u4 || (null == u4 || false === u4 && "-" != l3[4] ? n2.removeAttribute(l3) : n2.setAttribute(l3, "popover" == l3 && 1 == u4 ? "" : u4));
  }
}
function V(n2) {
  return function(u4) {
    if (this.l) {
      var t3 = this.l[u4.type + n2];
      if (null == u4[c]) u4[c] = h++;
      else if (u4[c] < t3[a]) return;
      return t3(l.event ? l.event(u4) : u4);
    }
  };
}
function q(n2, u4, t3, i3, r3, o3, e3, f4, c3, a3) {
  var s3, h3, p3, v3, y3, d3, _3, k3, x3, M3, I2, P4, A4, H3, T4, j4, F3 = u4.type;
  if (void 0 !== u4.constructor) return null;
  128 & t3.__u && (c3 = !!(32 & t3.__u), o3 = [f4 = u4.__e = t3.__e]), (s3 = l.__b) && s3(u4);
  n: if ("function" == typeof F3) {
    h3 = e3.length;
    try {
      if (x3 = u4.props, M3 = F3.prototype && F3.prototype.render, I2 = (s3 = F3.contextType) && i3[s3.__c], P4 = s3 ? I2 ? I2.props.value : s3.__ : i3, t3.__c ? k3 = (p3 = u4.__c = t3.__c).__ = p3.__E : (M3 ? u4.__c = p3 = new F3(x3, P4) : (u4.__c = p3 = new C(x3, P4), p3.constructor = F3, p3.render = Q), I2 && I2.sub(p3), p3.state || (p3.state = {}), p3.__n = i3, v3 = p3.__d = true, p3.__h = [], p3._sb = []), M3 && null == p3.__s && (p3.__s = p3.state), M3 && null != F3.getDerivedStateFromProps && (p3.__s == p3.state && (p3.__s = m({}, p3.__s)), m(p3.__s, F3.getDerivedStateFromProps(x3, p3.__s))), y3 = p3.props, d3 = p3.state, p3.__v = u4, v3) M3 && null == F3.getDerivedStateFromProps && null != p3.componentWillMount && p3.componentWillMount(), M3 && null != p3.componentDidMount && p3.__h.push(p3.componentDidMount);
      else {
        if (M3 && null == F3.getDerivedStateFromProps && x3 !== y3 && null != p3.componentWillReceiveProps && p3.componentWillReceiveProps(x3, P4), u4.__v == t3.__v || !p3.__e && null != p3.shouldComponentUpdate && false === p3.shouldComponentUpdate(x3, p3.__s, P4)) {
          u4.__v != t3.__v && (p3.props = x3, p3.state = p3.__s, p3.__d = false), u4.__e = t3.__e, u4.__k = t3.__k, u4.__k.some(function(n3) {
            n3 && (n3.__ = u4);
          }), w.push.apply(p3.__h, p3._sb), p3._sb = [], p3.__h.length && e3.push(p3), f4 = $(t3);
          break n;
        }
        null != p3.componentWillUpdate && p3.componentWillUpdate(x3, p3.__s, P4), M3 && null != p3.componentDidUpdate && p3.__h.push(function() {
          p3.componentDidUpdate(y3, d3, _3);
        });
      }
      if (p3.context = P4, p3.props = x3, p3.__P = n2, p3.__e = false, A4 = l.__r, H3 = 0, M3) p3.state = p3.__s, p3.__d = false, A4 && A4(u4), s3 = p3.render(p3.props, p3.state, p3.context), w.push.apply(p3.__h, p3._sb), p3._sb = [];
      else do {
        p3.__d = false, A4 && A4(u4), s3 = p3.render(p3.props, p3.state, p3.context), p3.state = p3.__s;
      } while (p3.__d && ++H3 < 25);
      p3.state = p3.__s, null != p3.getChildContext && (i3 = m(m({}, i3), p3.getChildContext())), M3 && !v3 && null != p3.getSnapshotBeforeUpdate && (_3 = p3.getSnapshotBeforeUpdate(y3, d3)), T4 = null != s3 && s3.type === S && null == s3.key ? E(s3.props.children) : s3, f4 = L(n2, g(T4) ? T4 : [T4], u4, t3, i3, r3, o3, e3, f4, c3, a3), p3.base = u4.__e, u4.__u &= -161, p3.__h.length && e3.push(p3), k3 && (p3.__E = p3.__ = null);
    } catch (n3) {
      if (e3.length = h3, u4.__v = null, c3 || null != o3) {
        if (n3.then) {
          for (u4.__u |= c3 ? 160 : 128; f4 && 8 == f4.nodeType && f4.nextSibling; ) f4 = f4.nextSibling;
          null != o3 && (o3[o3.indexOf(f4)] = null), u4.__e = f4;
        } else if (null != o3) for (j4 = o3.length; j4--; ) b(o3[j4]);
      } else u4.__e = t3.__e;
      null == u4.__k && (u4.__k = t3.__k || []), n3.then || B(u4), l.__e(n3, u4, t3);
    }
  } else null == o3 && u4.__v == t3.__v ? (u4.__k = t3.__k, u4.__e = t3.__e) : f4 = u4.__e = G(t3.__e, u4, t3, i3, r3, o3, e3, c3, a3);
  return (s3 = l.diffed) && s3(u4), 128 & u4.__u ? void 0 : f4;
}
function B(n2) {
  n2 && (n2.__c && (n2.__c.__e = true), n2.__k && n2.__k.some(B));
}
function D(n2, u4, t3) {
  for (var i3 = 0; i3 < t3.length; i3++) J(t3[i3], t3[++i3], t3[++i3]);
  l.__c && l.__c(u4, n2), n2.some(function(u5) {
    try {
      n2 = u5.__h, u5.__h = [], n2.some(function(n3) {
        n3.call(u5);
      });
    } catch (n3) {
      l.__e(n3, u5.__v);
    }
  });
}
function E(n2) {
  return "object" != typeof n2 || null == n2 || n2.__b > 0 ? n2 : g(n2) ? n2.map(E) : void 0 !== n2.constructor ? null : m({}, n2);
}
function G(u4, t3, i3, r3, o3, e3, f4, c3, a3) {
  var s3, h3, p3, v3, y3, w3, _3, m3 = i3.props || d, k3 = t3.props, x3 = t3.type;
  if ("svg" == x3 ? o3 = "http://www.w3.org/2000/svg" : "math" == x3 ? o3 = "http://www.w3.org/1998/Math/MathML" : o3 || (o3 = "http://www.w3.org/1999/xhtml"), null != e3) {
    for (s3 = 0; s3 < e3.length; s3++) if ((y3 = e3[s3]) && "setAttribute" in y3 == !!x3 && (x3 ? y3.localName == x3 : 3 == y3.nodeType)) {
      u4 = y3, e3[s3] = null;
      break;
    }
  }
  if (null == u4) {
    if (null == x3) return document.createTextNode(k3);
    u4 = document.createElementNS(o3, x3, k3.is && k3), c3 && (l.__m && l.__m(t3, e3), c3 = false), e3 = null;
  }
  if (null == x3) m3 === k3 || c3 && u4.data == k3 || (u4.data = k3);
  else {
    if (e3 = "textarea" == x3 && null != k3.defaultValue ? null : e3 && n.call(u4.childNodes), !c3 && null != e3) for (m3 = {}, s3 = 0; s3 < u4.attributes.length; s3++) m3[(y3 = u4.attributes[s3]).name] = y3.value;
    for (s3 in m3) y3 = m3[s3], "dangerouslySetInnerHTML" == s3 ? p3 = y3 : "children" == s3 || s3 in k3 || "value" == s3 && "defaultValue" in k3 || "checked" == s3 && "defaultChecked" in k3 || N(u4, s3, null, y3, o3);
    for (s3 in k3) y3 = k3[s3], "children" == s3 ? v3 = y3 : "dangerouslySetInnerHTML" == s3 ? h3 = y3 : "value" == s3 ? w3 = y3 : "checked" == s3 ? _3 = y3 : c3 && "function" != typeof y3 || m3[s3] === y3 || N(u4, s3, y3, m3[s3], o3);
    if (h3) c3 || p3 && (h3.__html == p3.__html || h3.__html == u4.innerHTML) || (u4.innerHTML = h3.__html), t3.__k = [];
    else if (p3 && (u4.innerHTML = ""), L("template" == t3.type ? u4.content : u4, g(v3) ? v3 : [v3], t3, i3, r3, "foreignObject" == x3 ? "http://www.w3.org/1999/xhtml" : o3, e3, f4, e3 ? e3[0] : i3.__k && $(i3, 0), c3, a3), null != e3) for (s3 = e3.length; s3--; ) b(e3[s3]);
    c3 && "textarea" != x3 || (s3 = "value", "progress" == x3 && null == w3 ? u4.removeAttribute("value") : null != w3 && (w3 !== u4[s3] || "progress" == x3 && !w3 || "option" == x3 && w3 != m3[s3]) && N(u4, s3, w3, m3[s3], o3), s3 = "checked", null != _3 && _3 != u4[s3] && N(u4, s3, _3, m3[s3], o3));
  }
  return u4;
}
function J(n2, u4, t3) {
  try {
    if ("function" == typeof n2) {
      var i3 = "function" == typeof n2.__u;
      i3 && n2.__u(), i3 && null == u4 || (n2.__u = n2(u4));
    } else n2.current = u4;
  } catch (n3) {
    l.__e(n3, t3);
  }
}
function K(n2, u4, t3) {
  var i3, r3;
  if (l.unmount && l.unmount(n2), (i3 = n2.ref) && (i3.current && i3.current != n2.__e || J(i3, null, u4)), null != (i3 = n2.__c)) {
    if (i3.componentWillUnmount) try {
      i3.componentWillUnmount();
    } catch (n3) {
      l.__e(n3, u4);
    }
    i3.base = i3.__P = i3.__n = null;
  }
  if (i3 = n2.__k) for (r3 = 0; r3 < i3.length; r3++) i3[r3] && K(i3[r3], u4, t3 || "function" != typeof n2.type);
  t3 || b(n2.__e), n2.__c = n2.__ = n2.__e = void 0;
}
function Q(n2, l3, u4) {
  return this.constructor(n2, u4);
}
function R(u4, t3, i3) {
  var r3, o3, e3, f4;
  t3 == document && (t3 = document.documentElement), l.__ && l.__(u4, t3), o3 = (r3 = "function" == "undefined") ? null : t3.__k, e3 = [], f4 = [], q(t3, u4 = (t3).__k = k(S, null, [u4]), o3 || d, d, t3.namespaceURI, o3 ? null : t3.firstChild ? n.call(t3.childNodes) : null, e3, o3 ? o3.__e : t3.firstChild, r3, f4), D(e3, u4, f4), u4.props.children = null;
}
n = w.slice, l = { __e: function(n2, l3, u4, t3) {
  for (var i3, r3, o3; l3 = l3.__; ) if ((i3 = l3.__c) && !i3.__) try {
    if ((r3 = i3.constructor) && null != r3.getDerivedStateFromError && (i3.setState(r3.getDerivedStateFromError(n2)), o3 = i3.__d), null != i3.componentDidCatch && (i3.componentDidCatch(n2, t3 || {}), o3 = i3.__d), o3) return i3.__E = i3;
  } catch (l4) {
    n2 = l4;
  }
  throw n2;
} }, u = 0, C.prototype.setState = function(n2, l3) {
  var u4;
  u4 = null != this.__s && this.__s != this.state ? this.__s : this.__s = m({}, this.state), "function" == typeof n2 && (n2 = n2(m({}, u4), this.props)), n2 && m(u4, n2), null != n2 && this.__v && (l3 && this._sb.push(l3), A(this));
}, C.prototype.forceUpdate = function(n2) {
  this.__v && (this.__e = true, n2 && this.__h.push(n2), A(this));
}, C.prototype.render = S, i = [], o = "function" == typeof Promise ? Promise.prototype.then.bind(Promise.resolve()) : setTimeout, e = function(n2, l3) {
  return n2.__v.__b - l3.__v.__b;
}, H.__r = 0, f = Math.random().toString(8), c = "__d" + f, a = "__a" + f, s = /(PointerCapture)$|Capture$/i, h = 0, p = V(false), v = V(true);

// ../../node_modules/.pnpm/preact@10.29.8/node_modules/preact/hooks/dist/hooks.module.js
var t2;
var r2;
var u2;
var i2;
var o2 = 0;
var f2 = [];
var c2 = l;
var e2 = c2.__b;
var a2 = c2.__r;
var v2 = c2.diffed;
var l2 = c2.__c;
var m2 = c2.unmount;
var p2 = c2.__;
function s2(n2, t3) {
  c2.__h && c2.__h(r2, n2, o2 || t3), o2 = 0;
  var u4 = r2.__H || (r2.__H = { __: [], __h: [] });
  return n2 >= u4.__.length && u4.__.push({}), u4.__[n2];
}
function d2(n2) {
  return o2 = 1, y2(D2, n2);
}
function y2(n2, u4, i3) {
  var o3 = s2(t2++, 2);
  if (o3.t = n2, !o3.__c && (o3.__ = [D2(void 0, u4), function(n3) {
    var t3 = o3.__N ? o3.__N[0] : o3.__[0], r3 = o3.t(t3, n3);
    t3 !== r3 && (o3.__N = [r3, o3.__[1]], o3.__c.setState({}));
  }], o3.__c = r2, !r2.__f)) {
    var f4 = function(n3, t3, r3) {
      if (!o3.__c.__H) return true;
      var u5 = false, i4 = o3.__c.props !== n3;
      if (o3.__c.__H.__.some(function(n4) {
        if (n4.__N) {
          u5 = true;
          var t4 = n4.__[0];
          n4.__ = n4.__N, n4.__N = void 0, t4 !== n4.__[0] && (i4 = true);
        }
      }), c3) {
        var f5 = c3.call(this, n3, t3, r3);
        return u5 ? f5 || i4 : f5;
      }
      return !u5 || i4;
    };
    r2.__f = true;
    var c3 = r2.shouldComponentUpdate, e3 = r2.componentWillUpdate;
    r2.componentWillUpdate = function(n3, t3, r3) {
      if (this.__e) {
        var u5 = c3;
        c3 = void 0, f4(n3, t3, r3), c3 = u5;
      }
      e3 && e3.call(this, n3, t3, r3);
    }, r2.shouldComponentUpdate = f4;
  }
  return o3.__N || o3.__;
}
function h2(n2, u4) {
  var i3 = s2(t2++, 3);
  !c2.__s && C2(i3.__H, u4) && (i3.__ = n2, i3.u = u4, r2.__H.__h.push(i3));
}
function _2(n2, u4) {
  var i3 = s2(t2++, 4);
  !c2.__s && C2(i3.__H, u4) && (i3.__ = n2, i3.u = u4, r2.__h.push(i3));
}
function A2(n2) {
  return o2 = 5, T2(function() {
    return { current: n2 };
  }, []);
}
function F2(n2, t3, r3) {
  o2 = 6, _2(function() {
    if ("function" == typeof n2) {
      var r4 = n2(t3());
      return function() {
        n2(null), r4 && "function" == typeof r4 && r4();
      };
    }
    if (n2) return n2.current = t3(), function() {
      return n2.current = null;
    };
  }, null == r3 ? r3 : r3.concat(n2));
}
function T2(n2, r3) {
  var u4 = s2(t2++, 7);
  return C2(u4.__H, r3) && (u4.__ = n2(), u4.__H = r3, u4.__h = n2), u4.__;
}
function q2(n2, t3) {
  return o2 = 8, T2(function() {
    return n2;
  }, t3);
}
function j2() {
  for (var n2; n2 = f2.shift(); ) {
    var t3 = n2.__H;
    if (n2.__P && t3) try {
      t3.__h.some(z2), t3.__h.some(B2), t3.__h = [];
    } catch (r3) {
      t3.__h = [], c2.__e(r3, n2.__v);
    }
  }
}
c2.__b = function(n2) {
  r2 = null, e2 && e2(n2);
}, c2.__ = function(n2, t3) {
  n2 && t3.__k && t3.__k.__m && (n2.__m = t3.__k.__m), p2 && p2(n2, t3);
}, c2.__r = function(n2) {
  a2 && a2(n2), t2 = 0;
  var i3 = (r2 = n2.__c).__H;
  i3 && (u2 === r2 ? (i3.__h = [], r2.__h = [], i3.__.some(function(n3) {
    n3.__N && (n3.__ = n3.__N), n3.u = n3.__N = void 0;
  })) : (i3.__h.some(z2), i3.__h.some(B2), i3.__h = [], t2 = 0)), u2 = r2;
}, c2.diffed = function(n2) {
  v2 && v2(n2);
  var t3 = n2.__c;
  t3 && t3.__H && (t3.__H.__h.length && (1 !== f2.push(t3) && i2 === c2.requestAnimationFrame || ((i2 = c2.requestAnimationFrame) || w2)(j2)), t3.__H.__.some(function(n3) {
    n3.u && (n3.__H = n3.u, n3.u = void 0);
  })), u2 = r2 = null;
}, c2.__c = function(n2, t3) {
  t3.some(function(n3) {
    try {
      n3.__h.some(z2), n3.__h = n3.__h.filter(function(n4) {
        return !n4.__ || B2(n4);
      });
    } catch (r3) {
      t3.some(function(n4) {
        n4.__h && (n4.__h = []);
      }), t3 = [], c2.__e(r3, n3.__v);
    }
  }), l2 && l2(n2, t3);
}, c2.unmount = function(n2) {
  m2 && m2(n2);
  var t3, r3 = n2.__c;
  r3 && r3.__H && (r3.__H.__.some(function(n3) {
    try {
      z2(n3);
    } catch (n4) {
      t3 = n4;
    }
  }), r3.__H = void 0, t3 && c2.__e(t3, r3.__v));
};
var k2 = "function" == typeof requestAnimationFrame;
function w2(n2) {
  var t3, r3 = function() {
    clearTimeout(u4), k2 && cancelAnimationFrame(t3), setTimeout(n2);
  }, u4 = setTimeout(r3, 35);
  k2 && (t3 = requestAnimationFrame(r3));
}
function z2(n2) {
  var t3 = r2, u4 = n2.__c;
  "function" == typeof u4 && (n2.__c = void 0, u4()), r2 = t3;
}
function B2(n2) {
  var t3 = r2;
  n2.__c = n2.__(), r2 = t3;
}
function C2(n2, t3) {
  return !n2 || n2.length !== t3.length || t3.some(function(t4, r3) {
    return t4 !== n2[r3];
  });
}
function D2(n2, t3) {
  return "function" == typeof t3 ? t3(n2) : t3;
}

// ../../node_modules/.pnpm/preact@10.29.8/node_modules/preact/compat/dist/compat.module.js
function g3(n2, t3) {
  for (var e3 in t3) n2[e3] = t3[e3];
  return n2;
}
function E2(n2, t3) {
  for (var e3 in n2) if ("__source" !== e3 && !(e3 in t3)) return true;
  for (var r3 in t3) if ("__source" !== r3 && n2[r3] !== t3[r3]) return true;
  return false;
}
function M2(n2, t3) {
  this.props = n2, this.context = t3;
}
(M2.prototype = new C()).isPureReactComponent = true, M2.prototype.shouldComponentUpdate = function(n2, t3) {
  return E2(this.props, n2) || E2(this.state, t3);
};
var T3 = l.__b;
l.__b = function(n2) {
  n2.type && n2.type.__f && n2.ref && (n2.props.ref = n2.ref, n2.ref = null), T3 && T3(n2);
};
var A3 = "undefined" != typeof Symbol && Symbol.for && /* @__PURE__ */ Symbol.for("react.forward_ref") || 3911;
function D3(n2) {
  function t3(t4) {
    var e3 = g3({}, t4);
    return delete e3.ref, n2(e3, t4.ref || null);
  }
  return t3.$$typeof = A3, t3.render = n2, t3.prototype.isReactComponent = t3.__f = true, t3.displayName = "ForwardRef(" + (n2.displayName || n2.name) + ")", t3;
}
var O2 = l.__e;
l.__e = function(n2, t3, e3, r3) {
  if (n2.then) {
    for (var u4, o3 = t3; o3 = o3.__; ) if ((u4 = o3.__c) && u4.__c) return null == t3.__e && (t3.__e = e3.__e, t3.__k = e3.__k || []), u4.__c(n2, t3);
  }
  O2(n2, t3, e3, r3);
};
var U2 = l.unmount;
function V2(n2, t3, e3) {
  return n2 && (n2.__c && n2.__c.__H && (n2.__c.__H.__.forEach(function(n3) {
    "function" == typeof n3.__c && n3.__c();
  }), n2.__c.__H = null), null != (n2 = g3({}, n2)).__c && (n2.__c.__P === e3 && (n2.__c.__P = t3), n2.__c.__e = true, n2.__c = null), n2.__k = n2.__k && n2.__k.map(function(n3) {
    return V2(n3, t3, e3);
  })), n2;
}
function W2(n2, t3, e3) {
  return n2 && e3 && (n2.__v = null, n2.__k = n2.__k && n2.__k.map(function(n3) {
    return W2(n3, t3, e3);
  }), n2.__c && n2.__c.__P === t3 && (n2.__e && e3.appendChild(n2.__e), n2.__c.__e = true, n2.__c.__P = e3)), n2;
}
function P3() {
  this.__u = 0, this.o = null, this.__b = null;
}
function j3(n2) {
  var t3 = n2.__ && n2.__.__c;
  return t3 && t3.__a && t3.__a(n2);
}
function B3() {
  this.i = null, this.l = null;
}
l.unmount = function(n2) {
  var t3 = n2.__c;
  t3 && (t3.__z = true), t3 && t3.__R && t3.__R(), t3 && 32 & n2.__u && (n2.type = null), U2 && U2(n2);
}, (P3.prototype = new C()).__c = function(n2, t3) {
  var e3 = t3.__c, r3 = this;
  null == r3.o && (r3.o = []), r3.o.push(e3);
  var u4 = j3(r3.__v), o3 = false, i3 = function() {
    o3 || r3.__z || (o3 = true, e3.__R = null, u4 ? u4(f4) : f4());
  };
  e3.__R = i3;
  var l3 = e3.__P;
  e3.__P = null;
  var f4 = function() {
    if (!--r3.__u) {
      if (r3.state.__a) {
        var n3 = r3.state.__a;
        r3.__v.__k[0] = W2(n3, n3.__c.__P, n3.__c.__O);
      }
      var t4;
      for (r3.setState({ __a: r3.__b = null }); t4 = r3.o.pop(); ) t4.__P = l3, t4.forceUpdate();
    }
  };
  r3.__u++ || 32 & t3.__u || r3.setState({ __a: r3.__b = r3.__v.__k[0] }), n2.then(i3, i3);
}, P3.prototype.componentWillUnmount = function() {
  this.o = [];
}, P3.prototype.render = function(n2, e3) {
  if (this.__b) {
    if (this.__v.__k) {
      var r3 = document.createElement("div"), o3 = this.__v.__k[0].__c;
      this.__v.__k[0] = V2(this.__b, r3, o3.__O = o3.__P);
    }
    this.__b = null;
  }
  var i3 = e3.__a && k(S, null, n2.fallback);
  return i3 && (i3.__u &= -33), [k(S, null, e3.__a ? null : n2.children), i3];
};
var H2 = function(n2, t3, e3) {
  if (++e3[1] === e3[0] && n2.l.delete(t3), n2.props.revealOrder && ("t" !== n2.props.revealOrder[0] || !n2.l.size)) for (e3 = n2.i; e3; ) {
    for (; e3.length > 3; ) e3.pop()();
    if (e3[1] < e3[0]) break;
    n2.i = e3 = e3[2];
  }
};
function Z(n2) {
  return this.getChildContext = function() {
    return n2.context;
  }, n2.children;
}
function Y(n2) {
  var e3 = this, r3 = n2.h;
  if (e3.componentWillUnmount = function() {
    R(null, e3.v), e3.v = null, e3.h = null;
  }, e3.h && e3.h !== r3 && e3.componentWillUnmount(), !e3.v) {
    for (var u4 = e3.__v; null !== u4 && !u4.__m && null !== u4.__; ) u4 = u4.__;
    e3.h = r3, e3.v = { nodeType: 1, parentNode: r3, childNodes: [], __k: { __m: u4.__m }, contains: function() {
      return true;
    }, namespaceURI: r3.namespaceURI, insertBefore: function(n3, t3) {
      this.childNodes.push(n3), e3.h.insertBefore(n3, t3);
    }, removeChild: function(n3) {
      this.childNodes.splice(this.childNodes.indexOf(n3) >>> 1, 1), e3.h.removeChild(n3);
    } };
  }
  R(k(Z, { context: e3.context }, n2.__v), e3.v);
}
function $2(n2, e3) {
  var r3 = k(Y, { __v: n2, h: e3 });
  return r3.containerInfo = e3, r3;
}
(B3.prototype = new C()).__a = function(n2) {
  var t3 = this, e3 = j3(t3.__v), r3 = t3.l.get(n2);
  return r3[0]++, function(u4) {
    var o3 = function() {
      t3.props.revealOrder ? (r3.push(u4), H2(t3, n2, r3)) : u4();
    };
    e3 ? e3(o3) : o3();
  };
}, B3.prototype.render = function(n2) {
  this.i = null, this.l = /* @__PURE__ */ new Map();
  var t3 = F(n2.children);
  n2.revealOrder && "b" === n2.revealOrder[0] && t3.reverse();
  for (var e3 = t3.length; e3--; ) this.l.set(t3[e3], this.i = [1, 0, this.i]);
  return n2.children;
}, B3.prototype.componentDidUpdate = B3.prototype.componentDidMount = function() {
  var n2 = this;
  this.l.forEach(function(t3, e3) {
    H2(n2, e3, t3);
  });
};
var q3 = "undefined" != typeof Symbol && Symbol.for && /* @__PURE__ */ Symbol.for("react.element") || 60103;
var G2 = /^(?:accent|alignment|arabic|baseline|cap|clip(?!PathU)|color|dominant|fill|flood|font|glyph(?!R)|horiz|image(!S)|letter|lighting|marker(?!H|W|U)|overline|paint|pointer|shape|stop|strikethrough|stroke|text(?!L)|transform|underline|unicode|units|v|vector|vert|word|writing|x(?!C))[A-Z]/;
var J2 = /^on(Ani|Tra|Tou|BeforeInp|Compo)/;
var K2 = /[A-Z0-9]/g;
var Q2 = "undefined" != typeof document;
var X2 = function(n2) {
  return ("undefined" != typeof Symbol && "symbol" == typeof /* @__PURE__ */ Symbol() ? /fil|che|rad/ : /fil|che|ra/).test(n2);
};
function nn(n2, t3, e3) {
  return null == t3.__k && (t3.textContent = ""), R(n2, t3), n2 ? n2.__c : null;
}
C.prototype.isReactComponent = true, ["componentWillMount", "componentWillReceiveProps", "componentWillUpdate"].forEach(function(t3) {
  Object.defineProperty(C.prototype, t3, { configurable: true, get: function() {
    return this["UNSAFE_" + t3];
  }, set: function(n2) {
    Object.defineProperty(this, t3, { configurable: true, writable: true, value: n2 });
  } });
});
var en = l.event;
l.event = function(n2) {
  return en && (n2 = en(n2)), n2.persist = function() {
  }, n2.isPropagationStopped = function() {
    return this.cancelBubble;
  }, n2.isDefaultPrevented = function() {
    return this.defaultPrevented;
  }, n2.nativeEvent = n2;
};
var un = { configurable: true, get: function() {
  return this.class;
} };
var on = l.vnode;
l.vnode = function(n2) {
  "string" == typeof n2.type && (function(n3) {
    var t3 = n3.props, e3 = n3.type, u4 = {}, o3 = -1 == e3.indexOf("-");
    for (var i3 in t3) {
      var l3 = t3[i3];
      if (!("value" === i3 && "defaultValue" in t3 && null == l3 || Q2 && "children" === i3 && "noscript" === e3 || "class" === i3 || "className" === i3)) {
        var f4 = i3.toLowerCase();
        "defaultValue" === i3 && "value" in t3 && null == t3.value ? i3 = "value" : "download" === i3 && true === l3 ? l3 = "" : "translate" === f4 && "no" === l3 ? l3 = false : "o" === f4[0] && "n" === f4[1] ? "ondoubleclick" === f4 ? i3 = "ondblclick" : "onchange" !== f4 || "input" !== e3 && "textarea" !== e3 || X2(t3.type) ? "onfocus" === f4 ? i3 = "onfocusin" : "onblur" === f4 ? i3 = "onfocusout" : J2.test(i3) && (i3 = f4) : f4 = i3 = "oninput" : o3 && G2.test(i3) ? i3 = i3.replace(K2, "-$&").toLowerCase() : null === l3 && (l3 = void 0), "oninput" === f4 && u4[i3 = f4] && (i3 = "oninputCapture"), u4[i3] = l3;
      }
    }
    "select" == e3 && (u4.multiple && Array.isArray(u4.value) && (u4.value = F(t3.children).forEach(function(n4) {
      n4.props.selected = -1 != u4.value.indexOf(n4.props.value);
    })), null != u4.defaultValue && (u4.value = F(t3.children).forEach(function(n4) {
      n4.props.selected = u4.multiple ? -1 != u4.defaultValue.indexOf(n4.props.value) : u4.defaultValue == n4.props.value;
    }))), t3.class && !t3.className ? (u4.class = t3.class, Object.defineProperty(u4, "className", un)) : t3.className && (u4.class = u4.className = t3.className), n3.props = u4;
  })(n2), n2.$$typeof = q3, on && on(n2);
};
var ln = l.__r;
l.__r = function(n2) {
  ln && ln(n2), n2.__c;
};
var fn = l.diffed;
l.diffed = function(n2) {
  fn && fn(n2);
  var t3 = n2.props, e3 = n2.__e;
  null != e3 && "textarea" === n2.type && "value" in t3 && t3.value !== e3.value && (e3.value = null == t3.value ? "" : t3.value);
};
function pn(n2) {
  return !!n2.__k && (R(null, n2), true);
}
var bn = function(n2, t3) {
  var r3, u4 = l.debounceRendering;
  l.debounceRendering = function(n3) {
    r3 = n3;
  };
  try {
    var o3 = n2(t3);
    return r3 && r3(), o3;
  } finally {
    l.debounceRendering = u4;
  }
};

// ../../node_modules/.pnpm/preact@10.29.8/node_modules/preact/compat/client.mjs
function createRoot(container) {
  return {
    // eslint-disable-next-line
    render: function(children) {
      nn(children, container);
    },
    // eslint-disable-next-line
    unmount: function() {
      pn(container);
    }
  };
}

// ../../node_modules/.pnpm/preact@10.29.8/node_modules/preact/jsx-runtime/dist/jsxRuntime.module.js
var f3 = 0;
function u3(e3, t3, n2, o3, i3, u4) {
  t3 || (t3 = {});
  var a3, c3, p3 = t3;
  if ("ref" in p3) for (c3 in p3 = {}, t3) "ref" == c3 ? a3 = t3[c3] : p3[c3] = t3[c3];
  var l3 = { type: e3, props: p3, key: n2, ref: a3, __k: null, __: null, __b: 0, __e: null, __c: null, constructor: void 0, __v: --f3, __i: -1, __u: 0, __source: i3, __self: u4 };
  if ("function" == typeof e3 && (a3 = e3.defaultProps)) for (c3 in a3) void 0 === p3[c3] && (p3[c3] = a3[c3]);
  return l.vnode && l.vnode(l3), l3;
}

// src/block-geometry.tsx
function slides(root) {
  return [
    ...root.matches("[data-rpv-slide-index]") ? [root] : [],
    ...root.querySelectorAll("[data-rpv-slide-index]")
  ].filter((s3) => s3.dataset.rpvCitationSurface !== "thumbnail");
}
function clippedBox(element, surface, input) {
  let box = { left: input.left, top: input.top, right: input.right, bottom: input.bottom };
  for (let parent = element; parent; parent = parent.parentElement) {
    const style = getComputedStyle(parent);
    if (parent.hidden || style.display === "none" || style.visibility === "hidden" || Number(style.opacity) === 0)
      return;
    if (parent !== element || parent === surface) {
      const bounds = parent.getBoundingClientRect();
      if (parent === surface || /hidden|clip|scroll|auto/.test(style.overflowX)) {
        box.left = Math.max(box.left, bounds.left);
        box.right = Math.min(box.right, bounds.right);
      }
      if (parent === surface || /hidden|clip|scroll|auto/.test(style.overflowY)) {
        box.top = Math.max(box.top, bounds.top);
        box.bottom = Math.min(box.bottom, bounds.bottom);
      }
    }
    if (parent === surface) break;
  }
  return box.right > box.left && box.bottom > box.top ? box : void 0;
}
function rangeRects(element, source, expected) {
  const text = element.dataset.rpvSourceText;
  if (text === void 0 || source.offsetEncoding !== "utf-16")
    return { rects: [], error: "unsupported_range" };
  const start = source.start ?? 0, end = source.end ?? text.length;
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start || end > text.length || source.start === void 0 !== (source.end === void 0))
    return { rects: [], error: "unsupported_range" };
  const splitsSurrogate = (at) => at > 0 && at < text.length && /[\uD800-\uDBFF]/.test(text[at - 1]) && /[\uDC00-\uDFFF]/.test(text[at]);
  if (splitsSurrogate(start) || splitsSurrogate(end))
    return { rects: [], error: "unsupported_range" };
  if (expected !== void 0 && text.slice(start, end) !== expected)
    return { rects: [], error: "range_text_mismatch" };
  const rects = [];
  const covered = [];
  for (const span of element.querySelectorAll("[data-rpv-source-start]")) {
    if (span.closest("[data-rpv-text-paragraph]") !== element) continue;
    const from = Number(span.dataset.rpvSourceStart), to = Number(span.dataset.rpvSourceEnd);
    const lo = Math.max(start, from), hi = Math.min(end, to);
    if (hi <= lo) continue;
    const original = span.dataset.rpvSourceText ?? "";
    if (original !== text.slice(from, to)) return { rects: [], error: "range_text_mismatch" };
    if (span.dataset.rpvMath !== void 0) {
      if (source.start !== void 0) return { rects: [], error: "unsupported_range" };
      rects.push(span.getBoundingClientRect());
      covered.push([lo, hi]);
      continue;
    }
    if (span.textContent !== original) return { rects: [], error: "range_text_mismatch" };
    const walker = document.createTreeWalker(span, NodeFilter.SHOW_TEXT);
    let offset = from;
    while (walker.nextNode()) {
      const node = walker.currentNode;
      const next = offset + node.length;
      if (Math.min(hi, next) > Math.max(lo, offset)) {
        const range = document.createRange();
        range.setStart(node, Math.max(lo, offset) - offset);
        range.setEnd(node, Math.min(hi, next) - offset);
        rects.push(...range.getClientRects());
      }
      offset = next;
    }
    covered.push([lo, hi]);
  }
  let cursor = start;
  for (const [lo, hi] of covered.sort((a3, b2) => a3[0] - b2[0])) {
    if (/[^\t\n]/.test(text.slice(cursor, lo))) return { rects: [], error: "unsupported_range" };
    cursor = Math.max(cursor, hi);
  }
  if (/[^\t\n]/.test(text.slice(cursor, end))) return { rects: [], error: "unsupported_range" };
  return { rects };
}
function resolvePptxSourceGeometry(root, refs, expectedText) {
  const fragments = [], issues = [];
  const surfaces = slides(root);
  for (const source of refs) {
    const issue = (reason) => issues.push({ source, reason });
    if (source.story !== "slide") {
      issue("not_on_slide");
      continue;
    }
    if (!source.documentId || surfaces.length && !surfaces.some((s3) => s3.dataset.rpvDocumentId === source.documentId)) {
      issue("document_mismatch");
      continue;
    }
    const surface = surfaces.find(
      (s3) => s3.dataset.rpvDocumentId === source.documentId && Number(s3.dataset.rpvSlideIndex) === source.slideIndex
    );
    if (!surface) {
      issue("not_mounted");
      continue;
    }
    if (surface.dataset.rpvSlideId !== source.slideId || !source.nodePath.length || source.nodePath.some((n2) => !Number.isInteger(n2) || n2 < 0)) {
      issue("source_mismatch");
      continue;
    }
    const node = [...surface.querySelectorAll("[data-rpv-node-path]")].find(
      (n2) => n2.dataset.rpvNodePath === source.nodePath.join(".")
    );
    if (!node || node.dataset.rpvNodeId !== source.nodeId || source.partName !== void 0 && (node.closest("[data-rpv-source-part]")?.dataset.rpvSourcePart ?? surface.dataset.rpvSourcePart) !== source.partName || source.sourceId !== void 0 && node.dataset.rpvSourceId !== source.sourceId) {
      issue("source_mismatch");
      continue;
    }
    let target = node;
    if (source.rowIndex !== void 0 || source.columnIndex !== void 0) {
      const cell = [...node.querySelectorAll("[data-rpv-cell-row]")].find(
        (c3) => c3.closest("[data-rpv-node-path]") === node && Number(c3.dataset.rpvCellRow) === source.rowIndex && Number(c3.dataset.rpvCellColumn) === source.columnIndex
      );
      if (!cell) {
        issue("source_mismatch");
        continue;
      }
      target = cell;
    }
    if (source.paragraphIndex !== void 0) {
      const paragraph = [...target.querySelectorAll("[data-rpv-text-paragraph]")].find(
        (p3) => p3.closest("[data-rpv-node-path]") === node && Number(p3.dataset.rpvTextParagraph) === source.paragraphIndex && (target === node ? !p3.closest("[data-rpv-cell-row]") : p3.closest("[data-rpv-cell-row]") === target)
      );
      if (!paragraph) {
        issue("source_mismatch");
        continue;
      }
      target = paragraph;
    } else if (source.start !== void 0 || source.end !== void 0) {
      issue("unsupported_range");
      continue;
    }
    const measured = source.paragraphIndex !== void 0 ? rangeRects(target, source, expectedText) : { rects: [target.getBoundingClientRect()] };
    if (measured.error) {
      issue(measured.error);
      continue;
    }
    const bounds = surface.getBoundingClientRect();
    const width = parseFloat(surface.style.width), height = parseFloat(surface.style.height);
    if (!(bounds.width > 0 && bounds.height > 0 && width > 0 && height > 0)) {
      issue("not_visible");
      continue;
    }
    let count = 0;
    for (const rect of measured.rects) {
      const box = clippedBox(target, surface, rect);
      if (!box) continue;
      fragments.push({
        documentId: source.documentId,
        nodeId: source.nodeId,
        slideIndex: source.slideIndex,
        slideWidth: width,
        slideHeight: height,
        coordinateSpace: "slide-css-px",
        boundingBox: {
          left: (box.left - bounds.left) * width / bounds.width,
          right: (box.right - bounds.left) * width / bounds.width,
          top: (box.top - bounds.top) * height / bounds.height,
          bottom: (box.bottom - bounds.top) * height / bounds.height
        }
      });
      count += 1;
    }
    if (!count) issue("not_visible");
  }
  const reasons = new Set(issues.map((i3) => i3.reason));
  return {
    scope: "mounted_slides",
    fragments,
    issues,
    status: fragments.length ? issues.length ? "partially_rendered" : "rendered" : reasons.size === 1 && reasons.has("not_mounted") ? "not_mounted" : reasons.size === 1 && reasons.has("not_visible") ? "not_visible" : "unresolved"
  };
}
function resolvePptxBlockGeometries(root, blocks) {
  return new Map(
    blocks.map((block) => [
      block.id,
      resolvePptxSourceGeometry(
        root,
        block.sourceRefs,
        block.sourceRefs.length === 1 && block.sourceRefs[0]?.paragraphIndex !== void 0 ? block.content : void 0
      )
    ])
  );
}
function resolvePptxWordGeometries(root, words) {
  return resolvePptxBlockGeometries(root, words);
}
function normalizedPptxBoundingBox(fragment) {
  const b2 = fragment.boundingBox;
  return {
    left: b2.left / fragment.slideWidth,
    top: b2.top / fragment.slideHeight,
    right: b2.right / fragment.slideWidth,
    bottom: b2.bottom / fragment.slideHeight
  };
}
async function revealPptxSource(controller, root, source) {
  if (controller.getDocument()?.documentId !== source.documentId)
    return {
      scope: "mounted_slides",
      status: "unresolved",
      fragments: [],
      issues: [{ source, reason: "document_mismatch" }]
    };
  if (source.story !== "slide")
    return {
      scope: "mounted_slides",
      status: "unresolved",
      fragments: [],
      issues: [{ source, reason: "not_on_slide" }]
    };
  await controller.goToSlide(source.slideIndex);
  await new Promise((resolve) => requestAnimationFrame(() => resolve()));
  return resolvePptxSourceGeometry(root, [source]);
}
function PptxBlockHighlights({
  rootRef,
  block,
  blocks,
  color = "#2563eb",
  onGeometry,
  onGeometries,
  colorForBlock
}) {
  const targets = T2(
    () => [
      ...new Map([...blocks ?? [], ...block ? [block] : []].map((b2) => [b2.id, b2])).values()
    ],
    [block, blocks]
  );
  const [geometry, setGeometry] = d2(/* @__PURE__ */ new Map());
  const callback = A2({ onGeometry, onGeometries, block });
  callback.current = { onGeometry, onGeometries, block };
  h2(() => {
    const root = rootRef.current;
    if (!root || !targets.length) {
      setGeometry(/* @__PURE__ */ new Map());
      return;
    }
    let frame = 0, stopped = false;
    const update = () => {
      frame = 0;
      if (stopped) return;
      const next = resolvePptxBlockGeometries(root, targets);
      setGeometry(
        (previous) => JSON.stringify([...previous]) === JSON.stringify([...next]) ? previous : next
      );
      callback.current.onGeometries?.(next);
      const active = callback.current.block && next.get(callback.current.block.id);
      if (active) callback.current.onGeometry?.(active);
    };
    const schedule = () => {
      if (!frame && !stopped) frame = requestAnimationFrame(update);
    };
    const resize = new ResizeObserver(schedule);
    resize.observe(root);
    const mutations = new MutationObserver((records) => {
      if (records.some(
        (record) => !(record.target instanceof Element && record.target.closest("[data-rpv-block-highlight]")) && (record.type !== "childList" || [...record.addedNodes, ...record.removedNodes].some(
          (n2) => !(n2 instanceof Element && n2.hasAttribute("data-rpv-block-highlight"))
        ))
      )) {
        for (const surface of slides(root)) resize.observe(surface);
        schedule();
      }
    });
    mutations.observe(root, {
      subtree: true,
      childList: true,
      characterData: true,
      attributes: true,
      attributeFilter: ["style", "class", "hidden", "data-rpv-document-id"]
    });
    for (const surface of slides(root)) resize.observe(surface);
    document.fonts?.addEventListener("loadingdone", schedule);
    void document.fonts?.ready.then(schedule);
    window.addEventListener("resize", schedule);
    root.addEventListener("scroll", schedule, true);
    root.addEventListener("load", schedule, true);
    update();
    return () => {
      stopped = true;
      cancelAnimationFrame(frame);
      mutations.disconnect();
      resize.disconnect();
      document.fonts?.removeEventListener("loadingdone", schedule);
      window.removeEventListener("resize", schedule);
      root.removeEventListener("scroll", schedule, true);
      root.removeEventListener("load", schedule, true);
    };
  }, [rootRef, targets]);
  const surfaces = rootRef.current ? slides(rootRef.current) : [];
  return /* @__PURE__ */ u3(S, { children: targets.flatMap(
    (target) => (geometry.get(target.id)?.fragments ?? []).map((fragment, index) => {
      const surface = surfaces.find(
        (s3) => s3.dataset.rpvDocumentId === fragment.documentId && Number(s3.dataset.rpvSlideIndex) === fragment.slideIndex
      );
      if (!surface) return null;
      const box = fragment.boundingBox;
      const tint = colorForBlock?.(target) ?? color;
      return $2(
        /* @__PURE__ */ u3(
          "div",
          {
            "data-rpv-block-highlight": "",
            "aria-hidden": "true",
            style: {
              position: "absolute",
              pointerEvents: "none",
              left: box.left,
              top: box.top,
              width: box.right - box.left,
              height: box.bottom - box.top,
              boxSizing: "border-box",
              border: `${target.id === block?.id ? 2 : 1}px solid ${tint}`,
              background: `color-mix(in srgb, ${tint} 14%, transparent)`,
              zIndex: 2147483646
            }
          }
        ),
        surface,
        `${target.id}/${index}`
      );
    })
  ) });
}

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/lazy-measurements.js
function createLazyMeasurementsView(count, flat, getItemKey) {
  const cache = new Array(count);
  return new Proxy(cache, {
    get(target, prop, receiver) {
      if (typeof prop === "string") {
        const c3 = prop.charCodeAt(0);
        if (c3 >= 48 && c3 <= 57) {
          const i3 = +prop;
          if (Number.isInteger(i3) && i3 >= 0 && i3 < count) {
            let v3 = target[i3];
            if (!v3) {
              const s3 = flat[i3 * 2];
              v3 = target[i3] = {
                index: i3,
                key: getItemKey(i3),
                start: s3,
                size: flat[i3 * 2 + 1],
                end: s3 + flat[i3 * 2 + 1],
                lane: 0
              };
            }
            return v3;
          }
        }
        if (prop === "length") return count;
      }
      return Reflect.get(target, prop, receiver);
    }
  });
}

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/utils.js
function memo(getDeps, fn2, opts) {
  let deps = opts.initialDeps ?? [];
  let result;
  let isInitial = true;
  function memoizedFunction() {
    var _a;
    const debugEnabled = !!opts.key && !!((_a = opts.debug) == null ? void 0 : _a.call(opts));
    let depTime = 0;
    if (debugEnabled) depTime = Date.now();
    const newDeps = getDeps();
    const depsChanged = newDeps.length !== deps.length || newDeps.some((dep, index) => deps[index] !== dep);
    if (!depsChanged) {
      return result;
    }
    deps = newDeps;
    let resultTime = 0;
    if (debugEnabled) resultTime = Date.now();
    result = fn2(...newDeps);
    if (debugEnabled) {
      const depEndTime = Math.round((Date.now() - depTime) * 100) / 100;
      const resultEndTime = Math.round((Date.now() - resultTime) * 100) / 100;
      const resultFpsPercentage = resultEndTime / 16;
      const pad = (str, num) => {
        str = String(str);
        while (str.length < num) {
          str = " " + str;
        }
        return str;
      };
      console.info(
        `%c\u23F1 ${pad(resultEndTime, 5)} /${pad(depEndTime, 5)} ms`,
        `
            font-size: .6rem;
            font-weight: bold;
            color: hsl(${Math.max(
          0,
          Math.min(120 - 120 * resultFpsPercentage, 120)
        )}deg 100% 31%);`,
        opts == null ? void 0 : opts.key
      );
    }
    if ((opts == null ? void 0 : opts.onChange) && !(isInitial && opts.skipInitialOnChange)) {
      opts.onChange(result);
    }
    isInitial = false;
    return result;
  }
  memoizedFunction.updateDeps = (newDeps) => {
    deps = newDeps;
  };
  return memoizedFunction;
}
function notUndefined(value, msg) {
  if (value === void 0) {
    throw new Error(`Unexpected undefined${""}`);
  } else {
    return value;
  }
}
var approxEqual = (a3, b2) => Math.abs(a3 - b2) < 1.01;
var debounce = (targetWindow, fn2, ms) => {
  let timeoutId;
  return function(...args) {
    targetWindow.clearTimeout(timeoutId);
    timeoutId = targetWindow.setTimeout(() => fn2.apply(this, args), ms);
  };
};

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/index.js
var _isIOSResult;
var isIOSWebKit = () => {
  if (_isIOSResult !== void 0) return _isIOSResult;
  if (typeof navigator === "undefined") return _isIOSResult = false;
  if (/iP(hone|od|ad)/.test(navigator.userAgent)) return _isIOSResult = true;
  const mtp = navigator.maxTouchPoints;
  return _isIOSResult = navigator.platform === "MacIntel" && mtp !== void 0 && mtp > 0;
};
var getRect = (element) => {
  const { offsetWidth, offsetHeight } = element;
  return { width: offsetWidth, height: offsetHeight };
};
var defaultKeyExtractor = (index) => index;
var defaultRangeExtractor = (range) => {
  const start = Math.max(range.startIndex - range.overscan, 0);
  const end = Math.min(range.endIndex + range.overscan, range.count - 1);
  const len = end - start + 1;
  const arr = new Array(len);
  for (let i3 = 0; i3 < len; i3++) {
    arr[i3] = start + i3;
  }
  return arr;
};
var observeElementRect = (instance, cb) => {
  const element = instance.scrollElement;
  if (!element) {
    return;
  }
  const targetWindow = instance.targetWindow;
  if (!targetWindow) {
    return;
  }
  const handler = (rect) => {
    const { width, height } = rect;
    cb({ width: Math.round(width), height: Math.round(height) });
  };
  handler(getRect(element));
  if (!targetWindow.ResizeObserver) {
    return () => {
    };
  }
  const observer = new targetWindow.ResizeObserver((entries) => {
    const run = () => {
      const entry = entries[0];
      if (entry == null ? void 0 : entry.borderBoxSize) {
        const box = entry.borderBoxSize[0];
        if (box) {
          handler({ width: box.inlineSize, height: box.blockSize });
          return;
        }
      }
      handler(getRect(element));
    };
    instance.options.useAnimationFrameWithResizeObserver ? requestAnimationFrame(run) : run();
  });
  observer.observe(element, { box: "border-box" });
  return () => {
    observer.unobserve(element);
  };
};
var addEventListenerOptions = {
  passive: true
};
var supportsScrollend = typeof window == "undefined" ? true : "onscrollend" in window;
var observeOffset = (instance, cb, readOffset) => {
  const element = instance.scrollElement;
  if (!element) {
    return;
  }
  const targetWindow = instance.targetWindow;
  if (!targetWindow) {
    return;
  }
  const registerScrollendEvent = instance.options.useScrollendEvent && supportsScrollend;
  let offset = 0;
  const fallback = registerScrollendEvent ? null : debounce(
    targetWindow,
    () => cb(offset, false),
    instance.options.isScrollingResetDelay
  );
  const createHandler = (isScrolling) => () => {
    offset = readOffset(element);
    fallback == null ? void 0 : fallback();
    cb(offset, isScrolling);
  };
  const handler = createHandler(true);
  const endHandler = createHandler(false);
  element.addEventListener("scroll", handler, addEventListenerOptions);
  if (registerScrollendEvent) {
    element.addEventListener("scrollend", endHandler, addEventListenerOptions);
  }
  return () => {
    element.removeEventListener("scroll", handler);
    if (registerScrollendEvent) {
      element.removeEventListener("scrollend", endHandler);
    }
  };
};
var observeElementOffset = (instance, cb) => observeOffset(instance, cb, (el) => {
  const { horizontal, isRtl } = instance.options;
  return horizontal ? el.scrollLeft * (isRtl && -1 || 1) : el.scrollTop;
});
var measureElement = (element, entry, instance) => {
  if (instance.options.useCachedMeasurements) {
    const index = instance.indexFromElement(element);
    const key = instance.options.getItemKey(index);
    return instance.itemSizeCache.get(key) ?? instance.options.estimateSize(index);
  }
  if (entry == null ? void 0 : entry.borderBoxSize) {
    const box = entry.borderBoxSize[0];
    if (box) {
      const size = Math.round(
        box[instance.options.horizontal ? "inlineSize" : "blockSize"]
      );
      return size;
    }
  }
  if (!entry) {
    const index = instance.indexFromElement(element);
    const key = instance.options.getItemKey(index);
    const cachedSize = instance.itemSizeCache.get(key);
    if (cachedSize !== void 0) {
      return cachedSize;
    }
  }
  return element[instance.options.horizontal ? "offsetWidth" : "offsetHeight"];
};
var scrollWithAdjustments = (offset, {
  adjustments = 0,
  behavior
}, instance) => {
  var _a, _b;
  (_b = (_a = instance.scrollElement) == null ? void 0 : _a.scrollTo) == null ? void 0 : _b.call(_a, {
    [instance.options.horizontal ? "left" : "top"]: offset + adjustments,
    behavior
  });
};
var elementScroll = scrollWithAdjustments;
var Virtualizer = class {
  constructor(opts) {
    this.unsubs = [];
    this.scrollElement = null;
    this.targetWindow = null;
    this.isScrolling = false;
    this.scrollState = null;
    this.measurementsCache = [];
    this._flatMeasurements = null;
    this.itemSizeCache = /* @__PURE__ */ new Map();
    this.itemSizeCacheVersion = 0;
    this.laneAssignments = /* @__PURE__ */ new Map();
    this.pendingMin = null;
    this.prevLanes = void 0;
    this.lanesChangedFlag = false;
    this.lanesSettling = false;
    this.pendingScrollAnchor = null;
    this.scrollRect = null;
    this.scrollOffset = null;
    this.scrollDirection = null;
    this.scrollAdjustments = 0;
    this._iosDeferredAdjustment = 0;
    this._iosTouching = false;
    this._iosJustTouchEnded = false;
    this._iosTouchEndTimerId = null;
    this._intendedScrollOffset = null;
    this.elementsCache = /* @__PURE__ */ new Map();
    this.now = () => {
      var _a, _b, _c;
      return ((_c = (_b = (_a = this.targetWindow) == null ? void 0 : _a.performance) == null ? void 0 : _b.now) == null ? void 0 : _c.call(_b)) ?? Date.now();
    };
    this.observer = /* @__PURE__ */ (() => {
      let _ro = null;
      const get = () => {
        if (_ro) {
          return _ro;
        }
        if (!this.targetWindow || !this.targetWindow.ResizeObserver) {
          return null;
        }
        return _ro = new this.targetWindow.ResizeObserver((entries) => {
          entries.forEach((entry) => {
            const run = () => {
              const node = entry.target;
              const index = this.indexFromElement(node);
              if (!node.isConnected) {
                this.observer.unobserve(node);
                for (const [cacheKey, cachedNode] of this.elementsCache) {
                  if (cachedNode === node) {
                    this.elementsCache.delete(cacheKey);
                    break;
                  }
                }
                return;
              }
              if (this.shouldMeasureDuringScroll(index)) {
                this.resizeItem(
                  index,
                  this.options.measureElement(node, entry, this)
                );
              }
            };
            this.options.useAnimationFrameWithResizeObserver ? requestAnimationFrame(run) : run();
          });
        });
      };
      return {
        disconnect: () => {
          var _a;
          (_a = get()) == null ? void 0 : _a.disconnect();
          _ro = null;
        },
        observe: (target) => {
          var _a;
          return (_a = get()) == null ? void 0 : _a.observe(target, { box: "border-box" });
        },
        unobserve: (target) => {
          var _a;
          return (_a = get()) == null ? void 0 : _a.unobserve(target);
        }
      };
    })();
    this.range = null;
    this.setOptions = (opts2) => {
      var _a, _b;
      const merged = {
        debug: false,
        initialOffset: 0,
        overscan: 1,
        paddingStart: 0,
        paddingEnd: 0,
        scrollPaddingStart: 0,
        scrollPaddingEnd: 0,
        horizontal: false,
        getItemKey: defaultKeyExtractor,
        rangeExtractor: defaultRangeExtractor,
        onChange: () => {
        },
        measureElement,
        initialRect: { width: 0, height: 0 },
        scrollMargin: 0,
        gap: 0,
        indexAttribute: "data-index",
        initialMeasurementsCache: [],
        lanes: 1,
        anchorTo: "start",
        followOnAppend: false,
        scrollEndThreshold: 1,
        isScrollingResetDelay: 150,
        enabled: true,
        isRtl: false,
        useScrollendEvent: false,
        useAnimationFrameWithResizeObserver: false,
        laneAssignmentMode: "estimate",
        useCachedMeasurements: false
      };
      for (const key in opts2) {
        const v3 = opts2[key];
        if (v3 !== void 0) merged[key] = v3;
      }
      const prevOptions = this.options;
      let anchor = null;
      let followOnAppend = null;
      let edgeKeysChanged = false;
      if (prevOptions !== void 0 && prevOptions.enabled && merged.enabled && merged.anchorTo === "end" && this.scrollElement !== null) {
        const prevCount = prevOptions.count;
        const nextCount = merged.count;
        const measurements = this.getMeasurements();
        const prevFirstKey = prevCount > 0 ? ((_a = measurements[0]) == null ? void 0 : _a.key) ?? prevOptions.getItemKey(0) : null;
        const prevLastKey = prevCount > 0 ? ((_b = measurements[prevCount - 1]) == null ? void 0 : _b.key) ?? prevOptions.getItemKey(prevCount - 1) : null;
        const didCountChange = nextCount !== prevCount;
        const didEdgeKeysChange = didCountChange || prevCount > 0 && nextCount > 0 && (merged.getItemKey(0) !== prevFirstKey || merged.getItemKey(nextCount - 1) !== prevLastKey);
        if (didEdgeKeysChange) {
          edgeKeysChanged = true;
          const item = prevCount > 0 ? this.getVirtualItemForOffset(this.getScrollOffset()) ?? measurements[0] : null;
          if (item) {
            anchor = [item.key, this.getScrollOffset() - item.start];
          }
          const behavior = merged.followOnAppend === true ? "auto" : merged.followOnAppend || null;
          if (behavior && nextCount > prevCount && this.isAtEnd(prevOptions.scrollEndThreshold) && (prevCount === 0 || merged.getItemKey(nextCount - 1) !== prevLastKey)) {
            followOnAppend = behavior;
          }
        }
      }
      this.options = merged;
      if (edgeKeysChanged) {
        this.pendingMin = 0;
        this.itemSizeCacheVersion++;
      }
      let anchorResolved = false;
      let anchorDelta = 0;
      if (anchor && this.scrollOffset !== null) {
        const [anchorKey, anchorOffset] = anchor;
        const newMeasurements = this.getMeasurements();
        const { count, getItemKey } = this.options;
        let idx = 0;
        while (idx < count && getItemKey(idx) !== anchorKey) {
          idx++;
        }
        if (idx < count) {
          const anchorItem = newMeasurements[idx];
          if (anchorItem) {
            const newOffset = anchorItem.start + anchorOffset;
            if (newOffset !== this.scrollOffset) {
              anchorDelta = newOffset - this.scrollOffset;
              this.scrollOffset = newOffset;
              anchorResolved = true;
            }
          }
        }
      }
      if (anchorResolved || followOnAppend) {
        this.pendingScrollAnchor = [
          anchorResolved ? anchor[0] : null,
          anchorResolved ? anchor[1] : 0,
          followOnAppend,
          anchorDelta
        ];
      }
    };
    this.notify = (sync) => {
      var _a, _b;
      (_b = (_a = this.options).onChange) == null ? void 0 : _b.call(_a, this, sync);
    };
    this.maybeNotify = memo(
      () => {
        this.calculateRange();
        return [
          this.isScrolling,
          this.range ? this.range.startIndex : null,
          this.range ? this.range.endIndex : null
        ];
      },
      (isScrolling) => {
        this.notify(isScrolling);
      },
      {
        key: "maybeNotify",
        debug: () => this.options.debug,
        initialDeps: [
          this.isScrolling,
          this.range ? this.range.startIndex : null,
          this.range ? this.range.endIndex : null
        ]
      }
    );
    this.cleanup = () => {
      this.unsubs.filter(Boolean).forEach((d3) => d3());
      this.unsubs = [];
      this.observer.disconnect();
      if (this.rafId != null && this.targetWindow) {
        this.targetWindow.cancelAnimationFrame(this.rafId);
        this.rafId = null;
      }
      this.scrollState = null;
      this._iosDeferredAdjustment = 0;
      this._iosTouching = false;
      this._iosJustTouchEnded = false;
      this.scrollElement = null;
      this.targetWindow = null;
    };
    this._didMount = () => {
      return () => {
        this.cleanup();
      };
    };
    this._willUpdate = () => {
      var _a;
      const scrollElement = this.options.enabled ? this.options.getScrollElement() : null;
      if (this.scrollElement !== scrollElement) {
        this.cleanup();
        if (!scrollElement) {
          this.maybeNotify();
          return;
        }
        this.scrollElement = scrollElement;
        if (this.scrollElement && "ownerDocument" in this.scrollElement) {
          this.targetWindow = this.scrollElement.ownerDocument.defaultView;
        } else {
          this.targetWindow = ((_a = this.scrollElement) == null ? void 0 : _a.window) ?? null;
        }
        this.elementsCache.forEach((cached) => {
          this.observer.observe(cached);
        });
        this.unsubs.push(
          this.options.observeElementRect(this, (rect) => {
            this.scrollRect = rect;
            this.maybeNotify();
          })
        );
        this.unsubs.push(
          this.options.observeElementOffset(this, (offset, isScrolling) => {
            if (isScrolling && this._intendedScrollOffset === null && offset === this.scrollOffset) {
              return;
            }
            if (this._intendedScrollOffset !== null && Math.abs(offset - this._intendedScrollOffset) < 1.5) {
              offset = this._intendedScrollOffset;
            }
            this._intendedScrollOffset = null;
            this.scrollAdjustments = 0;
            const prevOffset = this.getScrollOffset();
            this.scrollDirection = isScrolling ? prevOffset === offset ? this.scrollDirection : prevOffset < offset ? "forward" : "backward" : null;
            this.scrollOffset = offset;
            this.isScrolling = isScrolling;
            this._flushIosDeferredIfReady();
            if (this.scrollState) {
              this.scheduleScrollReconcile();
            }
            this.maybeNotify();
          })
        );
        if ("addEventListener" in this.scrollElement) {
          const scrollEl = this.scrollElement;
          const onTouchStart = () => {
            this._iosTouching = true;
            this._iosJustTouchEnded = false;
            if (this._iosTouchEndTimerId !== null && this.targetWindow != null) {
              this.targetWindow.clearTimeout(this._iosTouchEndTimerId);
              this._iosTouchEndTimerId = null;
            }
          };
          const onTouchEnd = () => {
            this._iosTouching = false;
            if (!isIOSWebKit() || this.targetWindow == null) {
              return;
            }
            this._iosJustTouchEnded = true;
            this._iosTouchEndTimerId = this.targetWindow.setTimeout(() => {
              this._iosJustTouchEnded = false;
              this._iosTouchEndTimerId = null;
              this._flushIosDeferredIfReady();
            }, 150);
          };
          scrollEl.addEventListener(
            "touchstart",
            onTouchStart,
            addEventListenerOptions
          );
          scrollEl.addEventListener(
            "touchend",
            onTouchEnd,
            addEventListenerOptions
          );
          this.unsubs.push(() => {
            scrollEl.removeEventListener("touchstart", onTouchStart);
            scrollEl.removeEventListener("touchend", onTouchEnd);
            if (this._iosTouchEndTimerId !== null && this.targetWindow != null) {
              this.targetWindow.clearTimeout(this._iosTouchEndTimerId);
              this._iosTouchEndTimerId = null;
            }
          });
        }
        this._scrollToOffset(this.getScrollOffset(), {
          adjustments: void 0,
          behavior: void 0
        });
      }
      const anchor = this.pendingScrollAnchor;
      this.pendingScrollAnchor = null;
      if (anchor && this.scrollElement && this.options.enabled) {
        const [key, _offset, followOnAppend, anchorDelta] = anchor;
        if (key !== null && !followOnAppend) {
          if (isIOSWebKit() && (this.isScrolling || this._iosTouching || this._iosJustTouchEnded)) {
            if (anchorDelta !== 0) {
              this._iosDeferredAdjustment += anchorDelta;
            }
          } else {
            this._scrollToOffset(this.getScrollOffset(), {
              adjustments: void 0,
              behavior: void 0
            });
          }
        }
        if (followOnAppend) {
          this.scrollToEnd({ behavior: followOnAppend });
        }
      }
    };
    this._flushIosDeferredIfReady = () => {
      if (this._iosDeferredAdjustment === 0) return;
      if (this.isScrolling) return;
      if (this._iosTouching) return;
      if (this._iosJustTouchEnded) return;
      const cur = this.getScrollOffset();
      const max = this.getMaxScrollOffset();
      if (cur < 0 || cur > max) return;
      const delta = this._iosDeferredAdjustment;
      this._iosDeferredAdjustment = 0;
      this._scrollToOffset(cur, {
        adjustments: this.scrollAdjustments += delta,
        behavior: void 0
      });
    };
    this.rafId = null;
    this.getSize = () => {
      if (!this.options.enabled) {
        this.scrollRect = null;
        return 0;
      }
      this.scrollRect = this.scrollRect ?? this.options.initialRect;
      return this.scrollRect[this.options.horizontal ? "width" : "height"];
    };
    this.getScrollOffset = () => {
      if (!this.options.enabled) {
        this.scrollOffset = null;
        return 0;
      }
      this.scrollOffset = this.scrollOffset ?? (typeof this.options.initialOffset === "function" ? this.options.initialOffset() : this.options.initialOffset);
      return this.scrollOffset;
    };
    this.getMeasurementOptions = memo(
      () => [
        this.options.count,
        this.options.paddingStart,
        this.options.scrollMargin,
        this.options.getItemKey,
        this.options.enabled,
        this.options.lanes,
        this.options.laneAssignmentMode,
        this.options.gap
      ],
      (count, paddingStart, scrollMargin, getItemKey, enabled, lanes, laneAssignmentMode, gap) => {
        const lanesChanged = this.prevLanes !== void 0 && this.prevLanes !== lanes;
        if (lanesChanged) {
          this.lanesChangedFlag = true;
        }
        this.prevLanes = lanes;
        this.pendingMin = null;
        return {
          count,
          paddingStart,
          scrollMargin,
          getItemKey,
          enabled,
          lanes,
          laneAssignmentMode,
          gap
        };
      },
      {
        key: false
      }
    );
    this.getMeasurements = memo(
      () => [this.getMeasurementOptions(), this.itemSizeCacheVersion],
      ({
        count,
        paddingStart,
        scrollMargin,
        getItemKey,
        enabled,
        lanes,
        laneAssignmentMode,
        gap
      }, _itemSizeCacheVersion) => {
        const itemSizeCache = this.itemSizeCache;
        if (!enabled) {
          this.measurementsCache = [];
          this.itemSizeCache.clear();
          this.laneAssignments.clear();
          return [];
        }
        if (this.laneAssignments.size > count) {
          for (const index of this.laneAssignments.keys()) {
            if (index >= count) {
              this.laneAssignments.delete(index);
            }
          }
        }
        if (this.lanesChangedFlag) {
          this.lanesChangedFlag = false;
          this.lanesSettling = true;
          this.measurementsCache = [];
          this.itemSizeCache.clear();
          this.laneAssignments.clear();
          this.pendingMin = null;
        }
        if (this.measurementsCache.length === 0 && !this.lanesSettling) {
          this.measurementsCache = this.options.initialMeasurementsCache;
          this.measurementsCache.forEach((item) => {
            this.itemSizeCache.set(item.key, item.size);
          });
        }
        const min = this.lanesSettling ? 0 : this.pendingMin ?? 0;
        this.pendingMin = null;
        if (this.lanesSettling && this.measurementsCache.length === count) {
          this.lanesSettling = false;
        }
        if (lanes === 1) {
          const need = count * 2;
          let flat = this._flatMeasurements;
          if (!flat || flat.length < need) {
            const next = new Float64Array(need);
            if (flat && min > 0) next.set(flat.subarray(0, min * 2));
            flat = next;
            this._flatMeasurements = flat;
          }
          let runningStart;
          if (min === 0) {
            runningStart = paddingStart + scrollMargin;
          } else {
            const prevIdx = min - 1;
            runningStart = flat[prevIdx * 2] + flat[prevIdx * 2 + 1] + gap;
          }
          for (let i3 = min; i3 < count; i3++) {
            const key = getItemKey(i3);
            const measuredSize = itemSizeCache.get(key);
            const size = typeof measuredSize === "number" ? measuredSize : this.options.estimateSize(i3);
            flat[i3 * 2] = runningStart;
            flat[i3 * 2 + 1] = size;
            runningStart += size + gap;
          }
          const view = createLazyMeasurementsView(count, flat, getItemKey);
          this.measurementsCache = view;
          return view;
        }
        const measurements = this.measurementsCache.slice(0, min);
        const laneLastIndex = new Array(lanes).fill(
          void 0
        );
        const laneEnds = new Float64Array(lanes);
        let filledLanes = 0;
        for (let m3 = 0; m3 < min; m3++) {
          const item = measurements[m3];
          if (item) {
            if (laneLastIndex[item.lane] === void 0) filledLanes++;
            laneLastIndex[item.lane] = m3;
            laneEnds[item.lane] = item.end;
          }
        }
        for (let i3 = min; i3 < count; i3++) {
          const key = getItemKey(i3);
          const cachedLane = this.laneAssignments.get(i3);
          let lane;
          let start;
          const shouldCacheLane = laneAssignmentMode === "estimate" || itemSizeCache.has(key);
          if (cachedLane !== void 0 && this.options.lanes > 1) {
            lane = cachedLane;
            const prevIndex = laneLastIndex[lane];
            const prevInLane = prevIndex !== void 0 ? measurements[prevIndex] : void 0;
            start = prevInLane ? prevInLane.end + gap : paddingStart + scrollMargin;
          } else if (filledLanes === lanes) {
            let bestLane = 0;
            let bestEnd = laneEnds[0];
            let bestIdx = laneLastIndex[0];
            for (let l3 = 1; l3 < lanes; l3++) {
              const e3 = laneEnds[l3];
              if (e3 < bestEnd || e3 === bestEnd && laneLastIndex[l3] < bestIdx) {
                bestLane = l3;
                bestEnd = e3;
                bestIdx = laneLastIndex[l3];
              }
            }
            lane = bestLane;
            start = bestEnd + gap;
            if (shouldCacheLane) {
              this.laneAssignments.set(i3, lane);
            }
          } else {
            lane = i3 % this.options.lanes;
            start = paddingStart + scrollMargin;
            if (shouldCacheLane) {
              this.laneAssignments.set(i3, lane);
            }
          }
          const measuredSize = itemSizeCache.get(key);
          const size = typeof measuredSize === "number" ? measuredSize : this.options.estimateSize(i3);
          const end = start + size;
          measurements[i3] = {
            index: i3,
            start,
            size,
            end,
            key,
            lane
          };
          if (laneLastIndex[lane] === void 0) filledLanes++;
          laneLastIndex[lane] = i3;
          laneEnds[lane] = end;
        }
        this.measurementsCache = measurements;
        return measurements;
      },
      {
        key: "getMeasurements",
        debug: () => this.options.debug
      }
    );
    this.calculateRange = memo(
      () => [
        this.getMeasurements(),
        this.getSize(),
        this.getScrollOffset(),
        this.options.lanes
      ],
      (measurements, outerSize, scrollOffset, lanes) => {
        if (measurements.length === 0 || outerSize === 0) {
          this.range = null;
          return null;
        }
        this.range = calculateRangeImpl(
          measurements,
          outerSize,
          scrollOffset,
          lanes,
          // Pass the typed array so binary search + forward-walk can read
          // start/end directly from Float64Array, skipping the Proxy traps.
          lanes === 1 && this._flatMeasurements != null ? this._flatMeasurements : null
        );
        return this.range;
      },
      {
        key: "calculateRange",
        debug: () => this.options.debug
      }
    );
    this.getVirtualIndexes = memo(
      () => {
        let startIndex = null;
        let endIndex = null;
        const range = this.calculateRange();
        if (range) {
          startIndex = range.startIndex;
          endIndex = range.endIndex;
        }
        this.maybeNotify.updateDeps([this.isScrolling, startIndex, endIndex]);
        return [
          this.options.rangeExtractor,
          this.options.overscan,
          this.options.count,
          startIndex,
          endIndex
        ];
      },
      (rangeExtractor, overscan, count, startIndex, endIndex) => {
        return startIndex === null || endIndex === null ? [] : rangeExtractor({
          startIndex,
          endIndex,
          overscan,
          count
        });
      },
      {
        key: "getVirtualIndexes",
        debug: () => this.options.debug
      }
    );
    this.indexFromElement = (node) => {
      const attributeName = this.options.indexAttribute;
      const indexStr = node.getAttribute(attributeName);
      if (!indexStr) {
        console.warn(
          `Missing attribute name '${attributeName}={index}' on measured element.`
        );
        return -1;
      }
      return parseInt(indexStr, 10);
    };
    this.shouldMeasureDuringScroll = (index) => {
      var _a;
      if (!this.scrollState || this.scrollState.behavior !== "smooth") {
        return true;
      }
      const scrollIndex = this.scrollState.index ?? ((_a = this.getVirtualItemForOffset(this.scrollState.lastTargetOffset)) == null ? void 0 : _a.index);
      if (scrollIndex !== void 0 && this.range) {
        const bufferSize = Math.max(
          this.options.overscan,
          Math.ceil((this.range.endIndex - this.range.startIndex) / 2)
        );
        const minIndex = Math.max(0, scrollIndex - bufferSize);
        const maxIndex = Math.min(
          this.options.count - 1,
          scrollIndex + bufferSize
        );
        return index >= minIndex && index <= maxIndex;
      }
      return true;
    };
    this.measureElement = (node) => {
      if (!node) {
        this.elementsCache.forEach((cached, key2) => {
          if (!cached.isConnected) {
            this.observer.unobserve(cached);
            this.elementsCache.delete(key2);
          }
        });
        return;
      }
      const index = this.indexFromElement(node);
      const key = this.options.getItemKey(index);
      const prevNode = this.elementsCache.get(key);
      if (prevNode !== node) {
        if (prevNode) {
          this.observer.unobserve(prevNode);
        }
        this.observer.observe(node);
        this.elementsCache.set(key, node);
      }
      if ((!this.isScrolling || this.scrollState) && this.shouldMeasureDuringScroll(index)) {
        this.resizeItem(index, this.options.measureElement(node, void 0, this));
      }
    };
    this.resizeItem = (index, size) => {
      var _a, _b;
      if (index < 0 || index >= this.options.count) return;
      let cachedSize;
      let itemStart;
      let key;
      const flat = this._flatMeasurements;
      if (this.options.lanes === 1 && flat !== null) {
        key = this.options.getItemKey(index);
        itemStart = flat[index * 2];
        cachedSize = flat[index * 2 + 1];
      } else {
        const item = this.measurementsCache[index];
        if (!item) return;
        key = item.key;
        itemStart = item.start;
        cachedSize = item.size;
      }
      const itemSize = this.itemSizeCache.get(key) ?? cachedSize;
      const delta = size - itemSize;
      if (delta !== 0) {
        const wasAtEnd = this.options.anchorTo === "end" && ((_a = this.scrollState) == null ? void 0 : _a.behavior) !== "smooth" && this.getVirtualDistanceFromEnd() <= this.options.scrollEndThreshold;
        const prevTotalSize = wasAtEnd ? this.getTotalSize() : 0;
        const shouldAdjustScroll = ((_b = this.scrollState) == null ? void 0 : _b.behavior) !== "smooth" && (this.shouldAdjustScrollPositionOnItemSizeChange !== void 0 ? this.shouldAdjustScrollPositionOnItemSizeChange(
          // The callback expects a VirtualItem; build one lazily only
          // when the consumer actually supplied a custom predicate.
          this.measurementsCache[index] ?? {
            index,
            key,
            start: itemStart,
            size: cachedSize,
            end: itemStart + cachedSize,
            lane: 0
          },
          delta,
          this
        ) : (
          // Default: adjust when the resize is an above-viewport item.
          // First measurement (!has(key)): always adjust — the item
          // has never been sized, so the estimate→actual delta must
          // be compensated regardless of scroll direction.
          // Re-measurement (has(key)): skip during backward scroll
          // to avoid the "items jump while scrolling up" cascade.
          itemStart < this.getScrollOffset() + this.scrollAdjustments && (!this.itemSizeCache.has(key) || this.scrollDirection !== "backward")
        ));
        if (this.pendingMin === null || index < this.pendingMin) {
          this.pendingMin = index;
        }
        this.itemSizeCache.set(key, size);
        this.itemSizeCacheVersion++;
        if (wasAtEnd) {
          this.applyScrollAdjustment(this.getTotalSize() - prevTotalSize);
        } else if (shouldAdjustScroll) {
          this.applyScrollAdjustment(delta);
        }
        this.notify(false);
      }
    };
    this.getVirtualItems = memo(
      () => [this.getVirtualIndexes(), this.getMeasurements()],
      (indexes, measurements) => {
        const virtualItems = [];
        for (let k3 = 0, len = indexes.length; k3 < len; k3++) {
          const i3 = indexes[k3];
          const measurement = measurements[i3];
          virtualItems.push(measurement);
        }
        return virtualItems;
      },
      {
        key: "getVirtualItems",
        debug: () => this.options.debug
      }
    );
    this.getVirtualItemForOffset = (offset) => {
      const measurements = this.getMeasurements();
      if (measurements.length === 0) {
        return void 0;
      }
      const flat = this._flatMeasurements;
      const useFlat = this.options.lanes === 1 && flat != null;
      const idx = findNearestBinarySearch(
        0,
        measurements.length - 1,
        useFlat ? (i3) => flat[i3 * 2] : (i3) => notUndefined(measurements[i3]).start,
        offset
      );
      return notUndefined(measurements[idx]);
    };
    this.getMaxScrollOffset = () => {
      if (!this.scrollElement) return 0;
      if ("scrollHeight" in this.scrollElement) {
        return this.options.horizontal ? this.scrollElement.scrollWidth - this.scrollElement.clientWidth : this.scrollElement.scrollHeight - this.scrollElement.clientHeight;
      } else {
        const doc = this.scrollElement.document.documentElement;
        return this.options.horizontal ? doc.scrollWidth - this.scrollElement.innerWidth : doc.scrollHeight - this.scrollElement.innerHeight;
      }
    };
    this.getVirtualDistanceFromEnd = () => {
      return Math.max(
        this.getTotalSize() - this.getSize() - this.getScrollOffset(),
        0
      );
    };
    this.getDistanceFromEnd = () => {
      return Math.max(this.getMaxScrollOffset() - this.getScrollOffset(), 0);
    };
    this.isAtEnd = (threshold = this.options.scrollEndThreshold) => {
      return this.getDistanceFromEnd() <= threshold;
    };
    this.getOffsetForAlignment = (toOffset, align, itemSize = 0) => {
      if (!this.scrollElement) return 0;
      const size = this.getSize();
      const scrollOffset = this.getScrollOffset();
      if (align === "auto") {
        align = toOffset >= scrollOffset + size ? "end" : "start";
      }
      if (align === "center") {
        toOffset += (itemSize - size) / 2;
      } else if (align === "end") {
        toOffset -= size;
      }
      const maxOffset = this.getMaxScrollOffset();
      return Math.max(Math.min(maxOffset, toOffset), 0);
    };
    this.getOffsetForIndex = (index, align = "auto") => {
      index = Math.max(0, Math.min(index, this.options.count - 1));
      const size = this.getSize();
      const scrollOffset = this.getScrollOffset();
      const item = this.measurementsCache[index];
      if (!item) return;
      if (align === "auto") {
        if (item.end >= scrollOffset + size - this.options.scrollPaddingEnd) {
          align = "end";
        } else if (item.start <= scrollOffset + this.options.scrollPaddingStart) {
          align = "start";
        } else {
          return [scrollOffset, align];
        }
      }
      if (align === "end" && index === this.options.count - 1) {
        return [this.getMaxScrollOffset(), align];
      }
      const toOffset = align === "end" ? item.end + this.options.scrollPaddingEnd : item.start - this.options.scrollPaddingStart;
      return [
        this.getOffsetForAlignment(toOffset, align, item.size),
        align
      ];
    };
    this.scrollToOffset = (toOffset, { align = "start", behavior = "auto" } = {}) => {
      const offset = this.getOffsetForAlignment(toOffset, align);
      const now = this.now();
      this.scrollState = {
        index: null,
        align,
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollToIndex = (index, {
      align: initialAlign = "auto",
      behavior = "auto"
    } = {}) => {
      index = Math.max(0, Math.min(index, this.options.count - 1));
      const offsetInfo = this.getOffsetForIndex(index, initialAlign);
      if (!offsetInfo) {
        return;
      }
      const [offset, align] = offsetInfo;
      const now = this.now();
      this.scrollState = {
        index,
        align,
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollBy = (delta, { behavior = "auto" } = {}) => {
      const offset = this.getScrollOffset() + delta;
      const now = this.now();
      this.scrollState = {
        index: null,
        align: "start",
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollToEnd = ({ behavior = "auto" } = {}) => {
      if (this.options.count > 0) {
        this.scrollToIndex(this.options.count - 1, {
          align: "end",
          behavior
        });
        return;
      }
      this.scrollToOffset(Math.max(this.getTotalSize() - this.getSize(), 0), {
        behavior
      });
    };
    this.getTotalSize = () => {
      var _a;
      const measurements = this.getMeasurements();
      let end;
      if (measurements.length === 0) {
        end = this.options.paddingStart;
      } else if (this.options.lanes === 1) {
        const lastIdx = measurements.length - 1;
        const flat = this._flatMeasurements;
        if (flat != null) {
          end = flat[lastIdx * 2] + flat[lastIdx * 2 + 1];
        } else {
          end = ((_a = measurements[lastIdx]) == null ? void 0 : _a.end) ?? 0;
        }
      } else {
        const endByLane = Array(this.options.lanes).fill(null);
        let endIndex = measurements.length - 1;
        while (endIndex >= 0 && endByLane.some((val) => val === null)) {
          const item = measurements[endIndex];
          if (endByLane[item.lane] === null) {
            endByLane[item.lane] = item.end;
          }
          endIndex--;
        }
        end = Math.max(...endByLane.filter((val) => val !== null));
      }
      return Math.max(
        end - this.options.scrollMargin + this.options.paddingEnd,
        0
      );
    };
    this.takeSnapshot = () => {
      const snapshot = [];
      if (this.itemSizeCache.size === 0) return snapshot;
      const m3 = this.getMeasurements();
      for (const item of m3) {
        if (item && this.itemSizeCache.has(item.key)) {
          snapshot.push({
            index: item.index,
            key: item.key,
            start: item.start,
            size: item.size,
            end: item.end,
            lane: item.lane
          });
        }
      }
      return snapshot;
    };
    this._scrollToOffset = (offset, {
      adjustments,
      behavior
    }) => {
      this._intendedScrollOffset = offset + (adjustments ?? 0);
      this.options.scrollToFn(offset, { behavior, adjustments }, this);
    };
    this.measure = () => {
      this.pendingMin = null;
      this.itemSizeCache.clear();
      this.laneAssignments.clear();
      this.itemSizeCacheVersion++;
      this.notify(false);
    };
    this.setOptions(opts);
  }
  applyScrollAdjustment(delta, behavior) {
    if (delta === 0) return;
    if (this.options.debug) {
      console.info("correction", delta);
    }
    if (isIOSWebKit() && (this.isScrolling || this._iosTouching || this._iosJustTouchEnded)) {
      this._iosDeferredAdjustment += delta;
    } else {
      this._scrollToOffset(this.getScrollOffset(), {
        adjustments: this.scrollAdjustments += delta,
        behavior
      });
      if (this.scrollOffset !== null) {
        this.scrollOffset += this.scrollAdjustments;
        this.scrollAdjustments = 0;
      }
    }
  }
  scheduleScrollReconcile() {
    if (!this.targetWindow) {
      this.scrollState = null;
      return;
    }
    if (this.rafId != null) return;
    this.rafId = this.targetWindow.requestAnimationFrame(() => {
      this.rafId = null;
      this.reconcileScroll();
    });
  }
  reconcileScroll() {
    if (!this.scrollState) return;
    const el = this.scrollElement;
    if (!el) return;
    const MAX_RECONCILE_MS = 5e3;
    if (this.now() - this.scrollState.startedAt > MAX_RECONCILE_MS) {
      this.scrollState = null;
      return;
    }
    const offsetInfo = this.scrollState.index != null ? this.getOffsetForIndex(this.scrollState.index, this.scrollState.align) : void 0;
    const targetOffset = offsetInfo ? offsetInfo[0] : this.scrollState.lastTargetOffset;
    const STABLE_FRAMES = 1;
    const targetChanged = targetOffset !== this.scrollState.lastTargetOffset;
    if (!targetChanged && approxEqual(targetOffset, this.getScrollOffset())) {
      this.scrollState.stableFrames++;
      if (this.scrollState.stableFrames >= STABLE_FRAMES) {
        if (this.getScrollOffset() !== targetOffset) {
          this._scrollToOffset(targetOffset, {
            adjustments: void 0,
            behavior: "auto"
          });
        }
        this.scrollState = null;
        return;
      }
    } else {
      this.scrollState.stableFrames = 0;
      if (targetChanged) {
        const viewport = this.getSize() || 600;
        const distance = Math.abs(targetOffset - this.getScrollOffset());
        const keepSmooth = this.scrollState.behavior === "smooth" && distance > viewport;
        this.scrollState.lastTargetOffset = targetOffset;
        if (!keepSmooth) {
          this.scrollState.behavior = "auto";
        }
        this._scrollToOffset(targetOffset, {
          adjustments: void 0,
          behavior: keepSmooth ? "smooth" : "auto"
        });
      }
    }
    this.scheduleScrollReconcile();
  }
};
var findNearestBinarySearch = (low, high, getCurrentValue, value) => {
  while (low <= high) {
    const middle = (low + high) / 2 | 0;
    const currentValue = getCurrentValue(middle);
    if (currentValue < value) {
      low = middle + 1;
    } else if (currentValue > value) {
      high = middle - 1;
    } else {
      return middle;
    }
  }
  if (low > 0) {
    return low - 1;
  } else {
    return 0;
  }
};
function findNearestBinarySearchFlat(flat, high, value) {
  let low = 0;
  while (low <= high) {
    const middle = (low + high) / 2 | 0;
    const currentValue = flat[middle * 2];
    if (currentValue < value) {
      low = middle + 1;
    } else if (currentValue > value) {
      high = middle - 1;
    } else {
      return middle;
    }
  }
  return low > 0 ? low - 1 : 0;
}
function calculateRangeImpl(measurements, outerSize, scrollOffset, lanes, flat) {
  const lastIndex = measurements.length - 1;
  if (measurements.length <= lanes) {
    return { startIndex: 0, endIndex: lastIndex };
  }
  if (lanes === 1 && flat !== null) {
    const startIndex2 = findNearestBinarySearchFlat(
      flat,
      lastIndex,
      scrollOffset
    );
    let endIndex2 = startIndex2;
    const limit = scrollOffset + outerSize;
    while (endIndex2 < lastIndex && flat[endIndex2 * 2] + flat[endIndex2 * 2 + 1] < limit) {
      endIndex2++;
    }
    return { startIndex: startIndex2, endIndex: endIndex2 };
  }
  const getStart = (index) => measurements[index].start;
  let startIndex = findNearestBinarySearch(0, lastIndex, getStart, scrollOffset);
  let endIndex = startIndex;
  if (lanes === 1) {
    while (endIndex < lastIndex && measurements[endIndex].end < scrollOffset + outerSize) {
      endIndex++;
    }
  } else if (lanes > 1) {
    const endPerLane = Array(lanes).fill(0);
    while (endIndex < lastIndex && endPerLane.some((pos) => pos < scrollOffset + outerSize)) {
      const item = measurements[endIndex];
      endPerLane[item.lane] = item.end;
      endIndex++;
    }
    const startPerLane = Array(lanes).fill(scrollOffset + outerSize);
    while (startIndex >= 0 && startPerLane.some((pos) => pos >= scrollOffset)) {
      const item = measurements[startIndex];
      startPerLane[item.lane] = item.start;
      startIndex--;
    }
    startIndex = Math.max(0, startIndex - startIndex % lanes);
    endIndex = Math.min(lastIndex, endIndex + (lanes - 1 - endIndex % lanes));
  }
  return { startIndex, endIndex };
}

// ../../node_modules/.pnpm/@tanstack+react-virtual@3.14.6_react-dom@19.2.7_react@19.2.7__react@19.2.7/node_modules/@tanstack/react-virtual/dist/esm/index.js
var useIsomorphicLayoutEffect = typeof document !== "undefined" ? _2 : h2;
function useVirtualizerBase({
  useFlushSync = true,
  directDomUpdates = false,
  directDomUpdatesMode = "transform",
  ...options
}) {
  const rerender = y2((x3) => x3 + 1, 0)[1];
  const directRef = A2({
    enabled: directDomUpdates,
    mode: directDomUpdatesMode,
    container: null,
    lastSize: null,
    // Keyed by the element itself so a remounted node (same key, new DOM
    // node — e.g. when `enabled` is toggled off then on) is treated as fresh
    // and gets its style written.
    lastPositions: /* @__PURE__ */ new WeakMap(),
    prevRange: null
  });
  directRef.current.enabled = directDomUpdates;
  directRef.current.mode = directDomUpdatesMode;
  const applyDirectStyles = (instance2) => {
    const state = directRef.current;
    if (!state.enabled || !state.container) return;
    const totalSize = instance2.getTotalSize();
    if (totalSize !== state.lastSize) {
      state.lastSize = totalSize;
      const sizeAxis = instance2.options.horizontal ? "width" : "height";
      state.container.style[sizeAxis] = `${totalSize}px`;
    }
    const horizontal = !!instance2.options.horizontal;
    const useTransform = state.mode === "transform";
    const posAxis = horizontal ? "left" : "top";
    const scrollMargin = instance2.options.scrollMargin;
    const items = instance2.getVirtualItems();
    for (const item of items) {
      const next = item.start - scrollMargin;
      const el = instance2.elementsCache.get(item.key);
      if (!el) continue;
      if (state.lastPositions.get(el) === next) continue;
      state.lastPositions.set(el, next);
      if (useTransform) {
        el.style.transform = horizontal ? `translate3d(${next}px, 0, 0)` : `translate3d(0, ${next}px, 0)`;
      } else {
        el.style[posAxis] = `${next}px`;
      }
    }
  };
  const resolvedOptions = {
    ...options,
    onChange: (instance2, sync) => {
      var _a;
      const state = directRef.current;
      let shouldRerender = true;
      if (state.enabled) {
        applyDirectStyles(instance2);
        const range = instance2.range;
        const prev = state.prevRange;
        shouldRerender = !prev || prev.isScrolling !== instance2.isScrolling || prev.startIndex !== (range == null ? void 0 : range.startIndex) || prev.endIndex !== (range == null ? void 0 : range.endIndex);
        if (shouldRerender) {
          state.prevRange = range ? {
            startIndex: range.startIndex,
            endIndex: range.endIndex,
            isScrolling: instance2.isScrolling
          } : null;
        }
      }
      if (shouldRerender) {
        if (useFlushSync && sync) {
          bn(rerender);
        } else {
          rerender();
        }
      }
      (_a = options.onChange) == null ? void 0 : _a.call(options, instance2, sync);
    }
  };
  const [instance] = d2(() => {
    const v3 = new Virtualizer(resolvedOptions);
    return Object.assign(v3, {
      containerRef: (node) => {
        const state = directRef.current;
        state.container = node;
        state.lastSize = null;
        if (node && state.enabled) {
          const total = v3.getTotalSize();
          state.lastSize = total;
          const axis = v3.options.horizontal ? "width" : "height";
          node.style[axis] = `${total}px`;
        }
      }
    });
  });
  instance.setOptions(resolvedOptions);
  useIsomorphicLayoutEffect(() => {
    return instance._didMount();
  }, []);
  useIsomorphicLayoutEffect(() => {
    return instance._willUpdate();
  });
  useIsomorphicLayoutEffect(() => {
    applyDirectStyles(instance);
  });
  return instance;
}
function useVirtualizer(options) {
  return useVirtualizerBase({
    observeElementRect,
    observeElementOffset,
    scrollToFn: elementScroll,
    ...options
  });
}
var THUMBNAIL_ROW_ESTIMATE = 123;
var THUMBNAIL_OVERSCAN = 1;
var THUMBNAIL_INITIAL_RECT = { height: 780, width: 184 };
var observeThumbnailFilmstripRect = (instance, callback) => {
  const element = instance.scrollElement;
  if (!element) return;
  const publish = () => {
    const rect = element.getBoundingClientRect();
    callback({
      height: rect.height || element.clientHeight || THUMBNAIL_INITIAL_RECT.height,
      width: rect.width || element.clientWidth || THUMBNAIL_INITIAL_RECT.width
    });
  };
  publish();
  if (typeof ResizeObserver === "undefined") return;
  const observer = new ResizeObserver(publish);
  observer.observe(element);
  return () => observer.disconnect();
};
var clampSlide = (index, count) => Math.max(0, Math.min(Math.max(0, count - 1), Math.floor(index)));
function viewerShellStyle(height) {
  return {
    "--rpv-height": typeof height === "number" ? `${height}px` : height ?? "min(76vh, 780px)"
  };
}
function stableRequestValue(value, seen = /* @__PURE__ */ new WeakSet()) {
  if (value === null || typeof value !== "object") return value;
  if (typeof Headers !== "undefined" && value instanceof Headers) {
    return [...value.entries()].sort(([first], [second]) => first.localeCompare(second));
  }
  if (typeof URLSearchParams !== "undefined" && value instanceof URLSearchParams) {
    return [...value.entries()];
  }
  if (value instanceof Date) return value.toISOString();
  if (value instanceof ArrayBuffer) return [...new Uint8Array(value)];
  if (ArrayBuffer.isView(value)) {
    return [...new Uint8Array(value.buffer, value.byteOffset, value.byteLength)];
  }
  if (typeof Blob !== "undefined" && value instanceof Blob) {
    return { type: value.type, size: value.size };
  }
  if (seen.has(value)) return "[circular]";
  seen.add(value);
  if (Array.isArray(value)) return value.map((item) => stableRequestValue(item, seen));
  return Object.fromEntries(
    Object.entries(value).sort(([first], [second]) => first.localeCompare(second)).map(([key, entry]) => [key, stableRequestValue(entry, seen)])
  );
}
function requestInitKey(value) {
  if (!value) return "";
  try {
    return JSON.stringify(stableRequestValue(value)) ?? "";
  } catch {
    return String(value);
  }
}
async function createAdapter(target, parsed, props, getCurrentProps, onCurrentSlideChange, onZoomChange, reportWarning, isCurrent) {
  const fontManager = new PptxFontManager(props.fonts, (warning) => {
    if (isCurrent()) reportWarning(warning);
  });
  const fontStartedAt = performanceNow();
  await fontManager.prepare(parsed.document);
  getCurrentProps().onPerformanceMeasurement?.(
    performanceMeasurement("embedded-font-preparation", fontStartedAt)
  );
  if (!isCurrent()) {
    fontManager.destroy();
    throw new Error("Viewer adapter creation was superseded.");
  }
  let destroyed = false;
  const active = () => !destroyed && isCurrent();
  const callbacks = {
    onSlideChange: (index) => {
      if (active()) onCurrentSlideChange(index);
    },
    onZoomChange: (state) => {
      if (active()) onZoomChange(state);
    },
    onSlideRendered: (index, element) => {
      if (!active()) return;
      fontManager.applyTo(element, index);
      getCurrentProps().onSlideRendered?.(index, element);
    },
    onSlideUnmounted: (index) => {
      if (active()) getCurrentProps().onSlideUnmounted?.(index);
    },
    onNodeError: (nodeId, error) => {
      if (!active()) return;
      reportWarning({
        code: "degraded-rendering",
        severity: "warning",
        nodeId,
        feature: "normalized-renderer",
        message: `A slide element could not be rendered: ${error instanceof Error ? error.message : String(error)}`
      });
    }
  };
  const normalized = new NormalizedPresentationViewer(target, parsed.document, callbacks);
  return {
    updatePresentation: (next) => normalized.updatePresentation(next.document),
    async render(mode, slideIndex) {
      const startedAt = performanceNow();
      if (mode === "continuous") {
        const virtualization = typeof props.virtualization === "object" ? props.virtualization : {};
        await normalized.renderList({
          enabled: props.virtualization !== false,
          initialSlides: virtualization.initialSlides ?? 3,
          overscanViewport: virtualization.overscanViewport ?? 1.5,
          batchSize: virtualization.batchSize ?? 3,
          ...virtualization.scrollElement ? { scrollElement: virtualization.scrollElement } : {},
          initialSlideIndex: slideIndex
        });
      } else {
        await normalized.renderSlide(slideIndex);
      }
      getCurrentProps().onPerformanceMeasurement?.(
        performanceMeasurement("slide-dom-svg-rendering", startedAt, slideIndex)
      );
    },
    goToSlide: (index, options) => normalized.goToSlide(index, options),
    setZoom: (level) => normalized.setZoom(level),
    resolveZoom: (level) => normalized.resolveZoom(level),
    search: (query, options) => normalized.searchText(query, options),
    highlight: (result, options) => normalized.highlightSearchResult(result, options),
    clearHighlights: () => normalized.clearSearchHighlights(),
    async renderThumbnail(index, thumbnailTarget, width) {
      if (!active()) return () => {
      };
      const handle = normalized.renderThumbnailToContainer(index, thumbnailTarget, { width });
      await handle.ready;
      if (!active()) {
        handle.dispose();
        return () => {
        };
      }
      fontManager.applyTo(thumbnailTarget, index);
      return () => handle.dispose();
    },
    destroy: () => {
      if (destroyed) return;
      destroyed = true;
      normalized.destroy();
      fontManager.destroy();
    }
  };
}
function Thumbnail({ adapter, index, active, width, onSelect, onRendered }) {
  const targetRef = A2(null);
  h2(() => {
    const target = targetRef.current;
    if (!target) return;
    let disposed = false;
    let cleanup;
    void adapter.renderThumbnail(index, target, width).then((nextCleanup) => {
      if (disposed) nextCleanup();
      else {
        cleanup = nextCleanup;
        onRendered?.(index, target);
      }
    }).catch(() => void 0);
    return () => {
      disposed = true;
      cleanup?.();
    };
  }, [adapter, index, onRendered, width]);
  return /* @__PURE__ */ u3(
    "button",
    {
      type: "button",
      className: "rpv-thumbnail",
      "data-active": active || void 0,
      "aria-label": `Go to slide ${index + 1}`,
      "aria-current": active ? "page" : void 0,
      onClick: onSelect,
      children: [
        /* @__PURE__ */ u3("span", { className: "rpv-thumbnail__number", children: String(index + 1).padStart(2, "0") }),
        /* @__PURE__ */ u3("span", { className: "rpv-thumbnail__canvas", ref: targetRef })
      ]
    }
  );
}
var ReactPptxViewer = D3(
  function ReactPptxViewer2(props, forwardedRef) {
    const {
      source,
      mode = "continuous",
      slideIndex: controlledSlide,
      initialSlide = 0,
      zoom: controlledZoom,
      defaultZoom,
      fitMode = "contain",
      showToolbar = false,
      showThumbnails = false,
      showNotes = false,
      showDiagnostics = false,
      showSlideLabels = false,
      searchQuery,
      searchOptions,
      activeSearchResult,
      searchHighlightOptions,
      className,
      style,
      width,
      height,
      virtualization,
      fonts,
      parseOptions,
      renderLoading,
      renderError,
      renderThumbnail,
      emptyState,
      toolbarClassName,
      viewportClassName,
      toolbarStyle,
      viewportStyle,
      onReady,
      onLoad,
      onError,
      onWarning,
      onSlideChange: _onSlideChange,
      onZoomChange: _onZoomChange,
      onSlideRendered: _onSlideRendered,
      onSlideUnmounted: _onSlideUnmounted,
      onPerformanceMeasurement: _onPerformanceMeasurement,
      onSearchResults,
      onThumbnailRendered,
      onViewportReady,
      ...divProps
    } = props;
    const viewportRef = A2(null);
    const filmstripRef = A2(null);
    const adapterRef = A2(void 0);
    const adapterGenerationRef = A2(0);
    const preservedScrollRef = A2(null);
    const latestPropsRef = A2(props);
    latestPropsRef.current = props;
    const [adapterState, setAdapterState] = d2(null);
    const [parsed, setParsed] = d2(null);
    const [adapterParsed, setAdapterParsed] = d2(null);
    const latestParsedRef = A2(parsed);
    latestParsedRef.current = parsed;
    const [error, setError] = d2(null);
    const [loading, setLoading] = d2(true);
    const [internalSlide, setInternalSlide] = d2(initialSlide);
    const [internalZoom, setInternalZoom] = d2(
      () => normalizeViewerZoomLevel(defaultZoom ?? (fitMode === "contain" ? "automatic" : 100))
    );
    const [resolvedZoom, setResolvedZoom] = d2(
      () => typeof defaultZoom === "number" ? normalizeViewerZoomLevel(defaultZoom) : 100
    );
    const [results, setResults] = d2([]);
    const [runtimeWarnings, setRuntimeWarnings] = d2([]);
    const virtualizationOptions = typeof virtualization === "object" ? virtualization : {};
    const virtualizationEnabled = virtualization !== false && virtualizationOptions.enabled !== false;
    const initialSlides = virtualizationOptions.initialSlides ?? 3;
    const overscanViewport = virtualizationOptions.overscanViewport ?? 1.5;
    const batchSize = virtualizationOptions.batchSize ?? 3;
    const scrollElement = virtualizationOptions.scrollElement ?? null;
    const parseFormatHint = parseOptions?.formatHint;
    const parseInclude3dModels = parseOptions?.include3dModels;
    const parseMaxInputBytes = parseOptions?.maxInputBytes;
    const parseFetchInit = parseOptions?.fetchInit;
    const parseFetchInitKey = requestInitKey(parseFetchInit);
    const slide = clampSlide(controlledSlide ?? internalSlide, parsed?.document.slides.length ?? 0);
    const zoom = normalizeViewerZoomLevel(controlledZoom ?? internalZoom);
    const latestSlideRef = A2(slide);
    const latestZoomRef = A2(zoom);
    const latestResolvedZoomRef = A2(resolvedZoom);
    const latestControlledZoomRef = A2(controlledZoom);
    const lastPublishedZoomRef = A2(void 0);
    const lastViewerSlideRef = A2(void 0);
    latestSlideRef.current = slide;
    latestZoomRef.current = zoom;
    latestResolvedZoomRef.current = resolvedZoom;
    latestControlledZoomRef.current = controlledZoom;
    const notifyZoomChange = q2((state) => {
      const previous = lastPublishedZoomRef.current;
      if (previous?.level === state.level && Math.abs(previous.resolvedZoom - state.resolvedZoom) <= 0.01) {
        return;
      }
      lastPublishedZoomRef.current = state;
      latestPropsRef.current.onZoomChange?.(state);
    }, []);
    const publishZoomChange = q2(
      (state) => {
        setResolvedZoom(state.resolvedZoom);
        latestResolvedZoomRef.current = state.resolvedZoom;
        notifyZoomChange(state);
      },
      [notifyZoomChange]
    );
    const thumbnailCount = showThumbnails ? parsed?.document.slides.length ?? 0 : 0;
    const getThumbnailKey = q2(
      (index) => parsed?.document.slides[index]?.id ?? index,
      [parsed]
    );
    const thumbnailVirtualizer = useVirtualizer({
      count: thumbnailCount,
      enabled: thumbnailCount > 0,
      estimateSize: () => THUMBNAIL_ROW_ESTIMATE,
      getItemKey: getThumbnailKey,
      getScrollElement: () => filmstripRef.current,
      initialRect: THUMBNAIL_INITIAL_RECT,
      observeElementRect: observeThumbnailFilmstripRect,
      overscan: THUMBNAIL_OVERSCAN,
      useFlushSync: false
    });
    const virtualThumbnails = thumbnailVirtualizer.getVirtualItems();
    h2(() => {
      if (!showThumbnails || thumbnailCount === 0) return;
      thumbnailVirtualizer.scrollToIndex(slide, { align: "auto" });
    }, [showThumbnails, slide, thumbnailCount, thumbnailVirtualizer]);
    const controller = T2(
      () => ({
        async goToSlide(index, options) {
          const next = clampSlide(index, parsed?.document.slides.length ?? 0);
          setInternalSlide(next);
          await adapterRef.current?.goToSlide(next, options);
        },
        async next() {
          await this.goToSlide(latestSlideRef.current + 1, {
            behavior: "smooth",
            block: "center"
          });
        },
        async previous() {
          await this.goToSlide(latestSlideRef.current - 1, {
            behavior: "smooth",
            block: "center"
          });
        },
        async setZoom(level) {
          const next = normalizeViewerZoomLevel(level);
          const adapter = adapterRef.current;
          if (latestControlledZoomRef.current !== void 0) {
            notifyZoomChange({
              level: next,
              resolvedZoom: adapter?.resolveZoom(next) ?? (typeof next === "number" ? next : latestResolvedZoomRef.current)
            });
            return;
          }
          setInternalZoom(next);
          latestZoomRef.current = next;
          if (adapter) await adapter.setZoom(next);
          else {
            publishZoomChange({
              level: next,
              resolvedZoom: typeof next === "number" ? next : latestResolvedZoomRef.current
            });
          }
        },
        async setFitMode(nextMode) {
          await this.setZoom(nextMode === "contain" ? "automatic" : 100);
        },
        search(query, options) {
          return adapterRef.current?.search(query, options) ?? [];
        },
        async highlightSearchResult(result, options) {
          setInternalSlide(result.slideIndex);
          await adapterRef.current?.highlight(result, options);
        },
        clearSearchHighlights() {
          adapterRef.current?.clearHighlights();
        },
        isReady: () => Boolean(adapterRef.current),
        async renderThumbnail(index, target, options) {
          const adapter = adapterRef.current;
          if (!adapter) throw new Error("The PowerPoint viewer is not ready to render thumbnails.");
          const count = parsed?.document.slides.length ?? 0;
          if (!Number.isInteger(index) || index < 0 || index >= count) {
            throw new RangeError(`Slide ${index} does not exist.`);
          }
          return adapter.renderThumbnail(index, target, options?.width ?? 144);
        },
        getDocument: () => latestParsedRef.current?.document ?? null,
        getSlideIndex: () => latestSlideRef.current,
        getZoom: () => latestZoomRef.current,
        getResolvedZoom: () => latestResolvedZoomRef.current
      }),
      [adapterState?.generation, notifyZoomChange, parsed, publishZoomChange]
    );
    F2(forwardedRef, () => controller, [controller]);
    h2(() => {
      const abort = new AbortController();
      if (typeof source === "object" && source !== null && "kind" in source && source.kind === "parsed-presentation") {
        const updated = adapterRef.current?.updatePresentation(source) ?? false;
        const viewport = !updated && adapterRef.current ? scrollElement ?? viewportRef.current : null;
        preservedScrollRef.current = viewport ? { top: viewport.scrollTop, left: viewport.scrollLeft } : null;
        latestParsedRef.current = source;
        setParsed(source);
        if (!updated) setAdapterParsed(source);
        setError(null);
        setLoading(false);
        setRuntimeWarnings([]);
        latestPropsRef.current.onLoad?.(source);
        for (const warning of source.warnings) latestPropsRef.current.onWarning?.(warning);
        if (updated) latestPropsRef.current.onReady?.(controller);
        return () => abort.abort();
      }
      preservedScrollRef.current = null;
      adapterGenerationRef.current += 1;
      const previousAdapter = adapterRef.current;
      adapterRef.current = void 0;
      previousAdapter?.destroy();
      setAdapterState(null);
      setLoading(true);
      setError(null);
      setParsed(null);
      setAdapterParsed(null);
      setRuntimeWarnings([]);
      void parsePresentation(source, {
        signal: abort.signal,
        ...parseFormatHint ? { formatHint: parseFormatHint } : {},
        ...parseInclude3dModels !== void 0 ? { include3dModels: parseInclude3dModels } : {},
        ...parseMaxInputBytes !== void 0 ? { maxInputBytes: parseMaxInputBytes } : {},
        ...parseFetchInit ? { fetchInit: parseFetchInit } : {},
        onPerformanceMeasurement: (measurement) => latestPropsRef.current.onPerformanceMeasurement?.(measurement)
      }).then((next) => {
        if (abort.signal.aborted) return;
        setParsed(next);
        setAdapterParsed(next);
        latestPropsRef.current.onLoad?.(next);
        for (const warning of next.warnings) latestPropsRef.current.onWarning?.(warning);
      }).catch((reason) => {
        if (abort.signal.aborted) return;
        const nextError = toPptxViewerError(
          reason,
          "parse-failed",
          "Could not open the presentation."
        );
        setError(nextError);
        latestPropsRef.current.onError?.(nextError);
      }).finally(() => {
        if (!abort.signal.aborted) setLoading(false);
      });
      return () => abort.abort();
    }, [source, parseFormatHint, parseInclude3dModels, parseMaxInputBytes, parseFetchInitKey]);
    h2(() => {
      const viewport = viewportRef.current;
      if (viewport) onViewportReady?.(viewport);
    }, [onViewportReady]);
    h2(() => {
      const target = viewportRef.current;
      if (!adapterParsed || !target || error) return;
      const generation = ++adapterGenerationRef.current;
      let disposed = false;
      let createdAdapter;
      const isCurrent = () => !disposed && adapterGenerationRef.current === generation && !error;
      const adapterProps = {
        ...props,
        virtualization: !virtualizationEnabled ? false : {
          enabled: virtualizationEnabled,
          initialSlides,
          overscanViewport,
          batchSize,
          ...scrollElement ? { scrollElement } : {}
        }
      };
      setAdapterState(null);
      void (async () => {
        try {
          const adapter = await createAdapter(
            target,
            latestParsedRef.current ?? adapterParsed,
            adapterProps,
            () => latestPropsRef.current,
            (index) => {
              if (!isCurrent()) return;
              if (preservedScrollRef.current) return;
              lastViewerSlideRef.current = index;
              setInternalSlide(index);
              latestPropsRef.current.onSlideChange?.(index);
            },
            publishZoomChange,
            (warning) => {
              if (!isCurrent()) return;
              setRuntimeWarnings(
                (current) => current.some(
                  (item) => item.code === warning.code && item.feature === warning.feature
                ) ? current : [...current, warning]
              );
              latestPropsRef.current.onWarning?.(warning);
            },
            isCurrent
          );
          createdAdapter = adapter;
          if (!isCurrent()) {
            adapter.destroy();
            return;
          }
          await adapter.setZoom(latestZoomRef.current);
          if (!isCurrent()) {
            adapter.destroy();
            return;
          }
          const rendering = adapter.render(mode, latestSlideRef.current);
          const preservedScroll = preservedScrollRef.current;
          const restoreScroll = () => {
            if (!preservedScroll || !isCurrent()) return;
            const viewport = scrollElement ?? target;
            viewport.scrollTop = preservedScroll.top;
            viewport.scrollLeft = preservedScroll.left;
          };
          restoreScroll();
          await rendering;
          restoreScroll();
          if (isCurrent()) preservedScrollRef.current = null;
          if (!isCurrent()) {
            adapter.destroy();
            return;
          }
          adapterRef.current = adapter;
          setAdapterState({ adapter, generation });
          if (!isCurrent()) return;
          latestPropsRef.current.onReady?.(controller);
        } catch (reason) {
          if (!isCurrent()) return;
          const nextError = toPptxViewerError(
            reason,
            "render-failed",
            "Could not render the presentation."
          );
          setError(nextError);
          latestPropsRef.current.onError?.(nextError);
        }
      })();
      return () => {
        disposed = true;
        if (adapterGenerationRef.current === generation) adapterGenerationRef.current += 1;
        if (adapterRef.current === createdAdapter) adapterRef.current = void 0;
        createdAdapter?.destroy();
        setAdapterState((current) => current?.generation === generation ? null : current);
      };
    }, [
      adapterParsed,
      error,
      mode,
      fonts,
      virtualizationEnabled,
      initialSlides,
      overscanViewport,
      batchSize,
      scrollElement,
      publishZoomChange
    ]);
    h2(() => {
      if (adapterState && controlledSlide !== void 0 && slide !== lastViewerSlideRef.current) {
        void adapterState.adapter.goToSlide(slide, { behavior: "instant" });
      }
    }, [adapterState, controlledSlide, slide]);
    h2(() => {
      if (adapterState) void adapterState.adapter.setZoom(zoom);
    }, [adapterState, zoom]);
    h2(() => {
      if (controlledZoom !== void 0 || defaultZoom !== void 0) return;
      setInternalZoom(fitMode === "contain" ? "automatic" : 100);
    }, [controlledZoom, defaultZoom, fitMode]);
    h2(() => {
      const adapter = adapterState?.adapter;
      if (!adapter || searchQuery === void 0 || searchQuery === "") {
        setResults([]);
        onSearchResults?.([]);
        adapter?.clearHighlights();
        return;
      }
      const next = adapter.search(searchQuery, searchOptions);
      setResults(next);
      onSearchResults?.(next);
    }, [adapterState, parsed, searchQuery, searchOptions, onSearchResults]);
    h2(() => {
      const adapter = adapterState?.adapter;
      if (!adapter) return;
      if (activeSearchResult === null || activeSearchResult === void 0) {
        adapter.clearHighlights();
        return;
      }
      const result = typeof activeSearchResult === "number" ? results[activeSearchResult] : activeSearchResult;
      if (result) void controller.highlightSearchResult(result, searchHighlightOptions);
    }, [adapterState, activeSearchResult, results, searchHighlightOptions, controller]);
    const go = q2(
      (index) => {
        setInternalSlide(index);
        void controller.goToSlide(index, { behavior: "smooth", block: "center" });
      },
      [controller]
    );
    const notes = parsed?.document.slides[slide]?.notes ?? [];
    return /* @__PURE__ */ u3(
      "div",
      {
        ...divProps,
        className: ["rpv-root", className].filter(Boolean).join(" "),
        style: { ...viewerShellStyle(height), ...width !== void 0 ? { width } : {}, ...style },
        "data-rpv-scroll-owner": scrollElement ? "external" : "internal",
        children: [
          showToolbar && parsed ? /* @__PURE__ */ u3(
            "div",
            {
              className: ["rpv-toolbar", toolbarClassName].filter(Boolean).join(" "),
              style: toolbarStyle,
              children: [
                /* @__PURE__ */ u3("div", { className: "rpv-toolbar__cluster", children: [
                  /* @__PURE__ */ u3(
                    "button",
                    {
                      type: "button",
                      onClick: () => void controller.previous(),
                      disabled: slide === 0,
                      "aria-label": "Previous slide",
                      children: "\u2190"
                    }
                  ),
                  /* @__PURE__ */ u3("span", { className: "rpv-toolbar__count", children: [
                    slide + 1,
                    " / ",
                    parsed.document.slides.length
                  ] }),
                  /* @__PURE__ */ u3(
                    "button",
                    {
                      type: "button",
                      onClick: () => void controller.next(),
                      disabled: slide >= parsed.document.slides.length - 1,
                      "aria-label": "Next slide",
                      children: "\u2192"
                    }
                  )
                ] }),
                /* @__PURE__ */ u3("div", { className: "rpv-toolbar__cluster", children: [
                  /* @__PURE__ */ u3(
                    "button",
                    {
                      type: "button",
                      onClick: () => void controller.setZoom(resolvedZoom - 10),
                      "aria-label": "Zoom out",
                      children: "\u2212"
                    }
                  ),
                  /* @__PURE__ */ u3("span", { className: "rpv-toolbar__count", children: [
                    Math.round(resolvedZoom),
                    "%"
                  ] }),
                  /* @__PURE__ */ u3(
                    "button",
                    {
                      type: "button",
                      onClick: () => void controller.setZoom(resolvedZoom + 10),
                      "aria-label": "Zoom in",
                      children: "+"
                    }
                  )
                ] })
              ]
            }
          ) : null,
          /* @__PURE__ */ u3("div", { className: "rpv-workspace", children: [
            showThumbnails && parsed ? /* @__PURE__ */ u3("nav", { ref: filmstripRef, className: "rpv-filmstrip", "aria-label": "Slide thumbnails", children: /* @__PURE__ */ u3(
              "div",
              {
                className: "rpv-filmstrip__sizer",
                style: { height: thumbnailVirtualizer.getTotalSize() },
                children: virtualThumbnails.map((virtualThumbnail) => {
                  const item = parsed.document.slides[virtualThumbnail.index];
                  if (!item) return null;
                  const index = virtualThumbnail.index;
                  return /* @__PURE__ */ u3(
                    "div",
                    {
                      ref: thumbnailVirtualizer.measureElement,
                      className: "rpv-filmstrip__item",
                      "data-index": index,
                      style: { transform: `translateY(${virtualThumbnail.start}px)` },
                      children: renderThumbnail ? renderThumbnail({
                        slideIndex: index,
                        slideCount: parsed.document.slides.length,
                        isCurrent: index === slide,
                        goToSlide: () => go(index)
                      }) : adapterState ? /* @__PURE__ */ u3(
                        Thumbnail,
                        {
                          adapter: adapterState.adapter,
                          index,
                          active: index === slide,
                          width: 144,
                          onSelect: () => go(index),
                          ...onThumbnailRendered ? { onRendered: onThumbnailRendered } : {}
                        }
                      ) : null
                    },
                    virtualThumbnail.key
                  );
                })
              }
            ) }) : null,
            /* @__PURE__ */ u3("main", { className: "rpv-stage", children: [
              loading ? /* @__PURE__ */ u3("div", { className: "rpv-status", children: renderLoading?.() ?? /* @__PURE__ */ u3(S, { children: [
                /* @__PURE__ */ u3("span", { className: "rpv-spinner" }),
                "Opening presentation\u2026"
              ] }) }) : null,
              error ? /* @__PURE__ */ u3("div", { className: "rpv-status rpv-status--error", children: renderError?.(error) ?? /* @__PURE__ */ u3(S, { children: [
                /* @__PURE__ */ u3("strong", { children: "Couldn\u2019t open this deck." }),
                /* @__PURE__ */ u3("span", { children: error.message })
              ] }) }) : null,
              !loading && !error && parsed?.document.slides.length === 0 ? /* @__PURE__ */ u3("div", { className: "rpv-status", children: emptyState ?? "This presentation has no slides." }) : null,
              /* @__PURE__ */ u3(
                "div",
                {
                  ref: viewportRef,
                  className: ["rpv-viewport", viewportClassName].filter(Boolean).join(" "),
                  style: viewportStyle,
                  "data-testid": "pptx-viewport",
                  "data-rpv-scroll-owner": scrollElement ? "external" : "internal",
                  "aria-live": "polite"
                }
              ),
              showSlideLabels && parsed ? /* @__PURE__ */ u3("div", { className: "rpv-slide-label", children: [
                "Slide ",
                slide + 1
              ] }) : null
            ] }),
            showDiagnostics && parsed ? /* @__PURE__ */ u3("aside", { className: "rpv-diagnostics", "aria-label": "Rendering diagnostics", children: [
              /* @__PURE__ */ u3("h2", { children: "Diagnostics" }),
              /* @__PURE__ */ u3("dl", { children: [
                /* @__PURE__ */ u3("div", { children: [
                  /* @__PURE__ */ u3("dt", { children: "Format" }),
                  /* @__PURE__ */ u3("dd", { children: parsed.document.format.toUpperCase() })
                ] }),
                /* @__PURE__ */ u3("div", { children: [
                  /* @__PURE__ */ u3("dt", { children: "Slides" }),
                  /* @__PURE__ */ u3("dd", { children: parsed.document.slides.length })
                ] }),
                /* @__PURE__ */ u3("div", { children: [
                  /* @__PURE__ */ u3("dt", { children: "Warnings" }),
                  /* @__PURE__ */ u3("dd", { children: parsed.warnings.length + runtimeWarnings.length })
                ] })
              ] }),
              parsed.warnings.map((warning, index) => /* @__PURE__ */ u3("p", { "data-severity": warning.severity, children: [
                /* @__PURE__ */ u3("strong", { children: warning.code }),
                warning.message
              ] }, `${warning.code}-${index}`)),
              runtimeWarnings.map((warning, index) => /* @__PURE__ */ u3(
                "p",
                {
                  "data-severity": warning.severity,
                  children: [
                    /* @__PURE__ */ u3("strong", { children: warning.code }),
                    warning.message
                  ]
                },
                `runtime-${warning.code}-${warning.feature ?? index}`
              ))
            ] }) : null
          ] }),
          showNotes && notes.length ? /* @__PURE__ */ u3("section", { className: "rpv-notes", children: [
            /* @__PURE__ */ u3("h2", { children: "Speaker notes" }),
            notes.map((note, index) => /* @__PURE__ */ u3("p", { children: note.text }, index))
          ] }) : null
        ]
      }
    );
  }
);

// ../presentation-model/dist/index.js
function flattenPresentationBlocks(blocks) {
  return blocks.flatMap((block) => [block, ...flattenPresentationBlocks(block.children)]);
}
var PRESENTATION_FORMATS = ["pptx", "ppt", "odp", "odg"];
function isPresentationFormat(value) {
  return typeof value === "string" && PRESENTATION_FORMATS.includes(value);
}

// src/vanilla.tsx
function DomContent({ node }) {
  const hostRef = A2(null);
  _2(() => {
    const host = hostRef.current;
    if (!host) return;
    host.replaceChildren(node);
    return () => {
      if (node.parentNode === host) host.removeChild(node);
    };
  }, [node]);
  return /* @__PURE__ */ u3("span", { ref: hostRef, style: { display: "contents" } });
}
function toReactContent(content) {
  if (content === null) return /* @__PURE__ */ u3(S, {});
  return typeof content === "object" ? /* @__PURE__ */ u3(DomContent, { node: content }) : content;
}
var hasSource = (source) => source !== void 0 && source !== null;
var isParsedPresentation = (source) => typeof source === "object" && source !== null && "kind" in source && source.kind === "parsed-presentation";
var INITIAL_LOAD_STATE = { error: null, presentation: null, ready: false };
var IDLE_CONTROLLER = {
  goToSlide: async () => {
  },
  next: async () => {
  },
  previous: async () => {
  },
  setZoom: async () => {
  },
  setFitMode: async () => {
  },
  search: () => [],
  highlightSearchResult: async () => {
  },
  clearSearchHighlights: () => {
  },
  isReady: () => false,
  renderThumbnail: async () => {
    throw new Error("The PowerPoint viewer is not ready to render thumbnails.");
  },
  getDocument: () => null,
  getSlideIndex: () => 0,
  getZoom: () => "automatic",
  getResolvedZoom: () => 100
};
function bindController(controller) {
  return {
    goToSlide: (index, scrollOptions) => controller.goToSlide(index, scrollOptions),
    next: () => controller.next(),
    previous: () => controller.previous(),
    setZoom: (level) => controller.setZoom(level),
    setFitMode: (mode) => controller.setFitMode(mode),
    search: (query, options) => controller.search(query, options),
    highlightSearchResult: (result, options) => controller.highlightSearchResult(result, options),
    clearSearchHighlights: () => controller.clearSearchHighlights(),
    isReady: () => controller.isReady(),
    renderThumbnail: (index, target, options) => controller.renderThumbnail(index, target, options),
    getDocument: () => controller.getDocument(),
    getSlideIndex: () => controller.getSlideIndex(),
    getZoom: () => controller.getZoom(),
    getResolvedZoom: () => controller.getResolvedZoom()
  };
}
function VanillaViewerRoot({
  generation,
  options,
  publish
}) {
  const sourceSet = hasSource(options.source);
  const [inner, setInner] = d2(null);
  const [load, setLoad] = d2(INITIAL_LOAD_STATE);
  const [revision, bumpRevision] = y2((value) => value + 1, 0);
  const latestOptions = A2(options);
  latestOptions.current = options;
  const handlers = T2(
    () => ({
      onLoad(presentation) {
        setLoad({ error: null, presentation, ready: false });
        latestOptions.current.onLoad?.(presentation);
      },
      onReady(controller2) {
        setLoad((current) => ({ ...current, ready: true }));
        latestOptions.current.onReady?.(controller2);
      },
      onError(error) {
        setLoad((current) => ({ ...current, error, ready: false }));
        latestOptions.current.onError?.(error);
      },
      onSlideChange(index) {
        bumpRevision();
        latestOptions.current.onSlideChange?.(index);
      },
      onZoomChange(state) {
        bumpRevision();
        latestOptions.current.onZoomChange?.(state);
      }
    }),
    []
  );
  const controller = T2(
    () => ({
      ...sourceSet && inner ? bindController(inner) : IDLE_CONTROLLER,
      isLoading: sourceSet && !load.error && !load.ready,
      error: load.error,
      hasPresentation: sourceSet && load.ready && !load.error && load.presentation !== null
    }),
    [sourceSet, inner, load, revision]
  );
  _2(() => publish(controller, generation), [controller, generation, publish]);
  const {
    source,
    emptyState,
    loadingState,
    errorState,
    renderThumbnail,
    onLoad: _onLoad,
    onReady: _onReady,
    onError: _onError,
    onSlideChange: _onSlideChange,
    onZoomChange: _onZoomChange,
    ...viewerOptions
  } = options;
  if (!hasSource(source)) {
    const { className, style, width, height } = viewerOptions;
    return /* @__PURE__ */ u3(
      "div",
      {
        className: ["rpv-root", className].filter(Boolean).join(" "),
        style: {
          ...viewerShellStyle(height),
          ...width !== void 0 ? { width } : {},
          ...style
        },
        children: /* @__PURE__ */ u3("div", { className: "rpv-workspace", children: /* @__PURE__ */ u3("main", { className: "rpv-stage", children: /* @__PURE__ */ u3("div", { className: "rpv-status", children: emptyState === void 0 ? "No presentation loaded." : toReactContent(emptyState) }) }) })
      }
    );
  }
  const viewerProps = {
    ...viewerOptions,
    ...handlers,
    source,
    ...emptyState !== void 0 ? { emptyState: toReactContent(emptyState) } : {},
    ...loadingState !== void 0 ? { renderLoading: () => toReactContent(loadingState) } : {},
    ...errorState !== void 0 ? {
      renderError: (error) => toReactContent(typeof errorState === "function" ? errorState(error) : errorState)
    } : {},
    ...renderThumbnail ? {
      renderThumbnail: (context) => toReactContent(renderThumbnail(context))
    } : {}
  };
  return /* @__PURE__ */ u3(ReactPptxViewer, { ...viewerProps, ref: setInner });
}
function mergeOptions(current, next) {
  return { ...current, ...next };
}
function startsFreshViewer(current, next) {
  if (current.source !== next.source) {
    return !(isParsedPresentation(current.source) && isParsedPresentation(next.source));
  }
  return current.parseOptions !== next.parseOptions;
}
function createViewer(container, initialOptions) {
  let options = mergeOptions({}, initialOptions);
  const element = container.ownerDocument.createElement("div");
  element.style.display = "contents";
  container.appendChild(element);
  const root = createRoot(element);
  const listeners = /* @__PURE__ */ new Set();
  let controller = null;
  let destroyed = false;
  let notificationPending = false;
  let generation = 0;
  const publish = (next, publishedGeneration) => {
    if (destroyed || publishedGeneration !== generation) return;
    controller = next;
    if (notificationPending) return;
    notificationPending = true;
    queueMicrotask(() => {
      notificationPending = false;
      if (destroyed || !controller) return;
      const current = controller;
      for (const listener of listeners) listener(current);
    });
  };
  const render = () => root.render(
    /* @__PURE__ */ u3(
      VanillaViewerRoot,
      {
        generation,
        options,
        publish
      },
      generation
    )
  );
  const assertActive = () => {
    if (destroyed) throw new Error("The viewer has been destroyed.");
  };
  render();
  return {
    element,
    getController: () => controller,
    reload() {
      assertActive();
      generation += 1;
      controller = null;
      render();
    },
    setOptions(next) {
      assertActive();
      const updated = mergeOptions(options, next);
      if (startsFreshViewer(options, updated)) {
        generation += 1;
        controller = null;
      }
      options = updated;
      render();
    },
    subscribe(listener) {
      assertActive();
      listeners.add(listener);
      if (controller) listener(controller);
      return () => {
        listeners.delete(listener);
      };
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      listeners.clear();
      controller = null;
      root.unmount();
      element.remove();
    }
  };
}
var PptxViewer = class {
  element;
  viewer;
  constructor(container, options = {}) {
    this.viewer = createViewer(container, options);
    this.element = this.viewer.element;
  }
  getController() {
    return this.viewer.getController();
  }
  setOptions(options) {
    this.viewer.setOptions(options);
  }
  reload() {
    this.viewer.reload();
  }
  subscribe(listener) {
    return this.viewer.subscribe(listener);
  }
  destroy() {
    this.viewer.destroy();
  }
};
function createPptxViewer(container, options = {}) {
  return new PptxViewer(container, options);
}
function createPptxBlockHighlights(root, initialOptions = {}) {
  const host = root.ownerDocument.createElement("div");
  host.hidden = true;
  host.setAttribute("data-rpv-block-highlight", "");
  root.appendChild(host);
  const highlightRoot = createRoot(host);
  const rootRef = { current: root };
  let options = initialOptions;
  let destroyed = false;
  const render = () => {
    const props = { rootRef };
    for (const [key, value] of Object.entries(options)) {
      if (value !== void 0 && value !== null) props[key] = value;
    }
    highlightRoot.render(/* @__PURE__ */ u3(PptxBlockHighlights, { ...props }));
  };
  render();
  return {
    setOptions(next) {
      if (destroyed) throw new Error("The highlights have been destroyed.");
      options = { ...options, ...next };
      render();
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      highlightRoot.unmount();
      host.remove();
    }
  };
}

export { PRESENTATION_FORMATS, PptxViewer, createPptxBlockHighlights, createPptxViewer, flattenPresentationBlocks, isPresentationFormat, normalizedPptxBoundingBox, resolvePptxBlockGeometries, resolvePptxSourceGeometry, resolvePptxWordGeometries, revealPptxSource };
//# sourceMappingURL=vanilla.js.map
//# sourceMappingURL=vanilla.js.map