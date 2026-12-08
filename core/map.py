"""Карта объекта и аналогов на Leaflet.

Шаг 4. Библиотека карт не устанавливается: Leaflet подключается
с CDN внутри HTML-фрагмента, тайлы — OpenStreetMap.
"""

from __future__ import annotations

import json
import math
from dataclasses import dataclass
from typing import Sequence

EARTH_RADIUS = 6378137.0

LEAFLET_VERSION = "1.9.4"
LEAFLET_CSS = (
    f"https://cdn.jsdelivr.net/npm/leaflet@{LEAFLET_VERSION}/dist/leaflet.css"
)
LEAFLET_JS = (
    f"https://cdn.jsdelivr.net/npm/leaflet@{LEAFLET_VERSION}/dist/leaflet.js"
)
TILE_URL = "https://tile.openstreetmap.org/{z}/{x}/{y}.png"


@dataclass(frozen=True)
class MapMarker:
    """Точка на карте."""

    lat: float
    lon: float
    label_html: str
    popup_html: str
    kind: str = "selected"  # object | selected | unselected


def epsg3857_to_wgs84(x: float, y: float) -> tuple[float, float]:
    """Пересчитать EPSG:3857 в WGS84.

    Проверено на точке [5587781.158650178, 7023836.032346307]:
    получается точка в пределах квартала объекта.
    """
    lon = x * 180.0 / (math.pi * EARTH_RADIUS)
    lat = math.degrees(math.atan(math.sinh(y / EARTH_RADIUS)))
    return lat, lon


def build_map_html(markers: Sequence[MapMarker]) -> str:
    """Собрать HTML-фрагмент карты для st.components.v1.html."""
    payload = json.dumps(
        [
            {
                "lat": marker.lat,
                "lon": marker.lon,
                "label": marker.label_html,
                "popup": marker.popup_html,
                "kind": marker.kind,
            }
            for marker in markers
        ],
        ensure_ascii=False,
    ).replace("</", "<\\/")

    return (
        _TEMPLATE.replace("__MARKERS__", payload)
        .replace("__LEAFLET_CSS__", LEAFLET_CSS)
        .replace("__LEAFLET_JS__", LEAFLET_JS)
        .replace("__TILE_URL__", TILE_URL)
    )


_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="stylesheet" href="__LEAFLET_CSS__">
<style>
  html, body { height: 100%; margin: 0; padding: 0; }
  #map { height: 100%; width: 100%; background: #e9e9e9; }
  .price-label {
    background: rgba(255, 255, 255, 0.95);
    border: 1px solid #8a8a8a;
    border-radius: 4px;
    padding: 1px 5px;
    font: 10px/1.3 Arial, Helvetica, sans-serif;
    color: #1a1a1a;
    white-space: nowrap;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.25);
  }
  .price-label::before { display: none; }
  .object-label {
    background: #c62828;
    border-color: #8e0000;
    color: #ffffff;
    font-weight: bold;
  }
  .fallback {
    height: 100%;
    display: none;
    align-items: center;
    justify-content: center;
    text-align: center;
    font: 14px/1.5 Arial, Helvetica, sans-serif;
    color: #555555;
    background: #f5f5f5;
  }
  .popup { font: 12px/1.45 Arial, Helvetica, sans-serif; color: #222222; }
  .popup b { font-size: 13px; }
  .popup a { color: #1565c0; }
</style>
</head>
<body>
<div id="map"></div>
<div id="fallback" class="fallback">
  <div>Нет подключения к интернету.<br>Карта недоступна.</div>
</div>
<script src="__LEAFLET_JS__"></script>
<script>
(function () {
  function showFallback(text) {
    var map = document.getElementById('map');
    var fallback = document.getElementById('fallback');
    if (map) { map.style.display = 'none'; }
    if (fallback) {
      if (text) { fallback.textContent = text; }
      fallback.style.display = 'flex';
    }
  }

  if (typeof L === 'undefined') {
    showFallback('Нет подключения к интернету. Карта недоступна.');
    return;
  }

  var markers = __MARKERS__;
  if (!markers.length) {
    showFallback('Нет координат для карты.');
    return;
  }

  var map = L.map('map', { zoomControl: true, attributionControl: true });
  // Вид до добавления слоёв: без него Leaflet не успевает создать
  // SVG-рендерер и bringToFront() падает.
  map.setView([markers[0].lat, markers[0].lon], 12);
  L.tileLayer('__TILE_URL__', {
    maxZoom: 19,
    attribution: '&copy; <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a>'
  }).addTo(map);

  var bounds = markers.map(function (marker) {
    return [marker.lat, marker.lon];
  });

  if (bounds.length === 1) {
    map.setView(bounds[0], 15);
  } else {
    map.fitBounds(bounds, { padding: [60, 60] });
  }

  var points = markers.map(function (marker) {
    return map.latLngToContainerPoint([marker.lat, marker.lon]);
  });

  var mapSize = map.getSize();
  if (!mapSize.x || !mapSize.y) {
    var container = document.getElementById('map');
    mapSize = L.point(container.clientWidth, container.clientHeight);
  }

  var canvas = document.createElement('canvas');
  var ctx = canvas.getContext('2d');

  function labelSize(label, isObject) {
    ctx.font = (isObject ? 'bold ' : '') +
      '10px Arial, Helvetica, sans-serif';
    var text = label
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<[^>]+>/g, '');
    var lines = text.split('\n');
    var width = 0;
    for (var i = 0; i < lines.length; i++) {
      width = Math.max(width, ctx.measureText(lines[i]).width);
    }
    return { w: Math.ceil(width) + 16, h: lines.length * 14 + 6 };
  }

  function overlaps(a, b) {
    return !(
      a.right <= b.left ||
      a.left >= b.right ||
      a.bottom <= b.top ||
      a.top >= b.bottom
    );
  }

  var zones = points.map(function (p) {
    return { left: p.x - 8, top: p.y - 8, right: p.x + 8, bottom: p.y + 8 };
  });
  zones.push({ left: 0, top: 0, right: 60, bottom: 90 });

  function candidates(w, h) {
    var list = [];
    var steps = [8, 20, 34, 48, 64, 82, 100];
    for (var s = 0; s < steps.length; s++) {
      var r = steps[s];
      var d = r * 0.72;
      list.push([-w / 2, -h - r]);
      list.push([-w / 2, r]);
      list.push([r, -h / 2]);
      list.push([-w - r, -h / 2]);
      list.push([d, -h - d]);
      list.push([-w - d, -h - d]);
      list.push([d, d]);
      list.push([-w - d, d]);
    }
    return list;
  }

  var circles = [];

  markers.forEach(function (marker, index) {
    var isObject = marker.kind === 'object';
    var color = isObject
      ? '#c62828'
      : (marker.kind === 'selected' ? '#1565c0' : '#9e9e9e');

    var circle = L.circleMarker([marker.lat, marker.lon], {
      radius: isObject ? 13 : 7,
      color: '#ffffff',
      weight: isObject ? 3 : 2,
      fillColor: color,
      fillOpacity: 0.95
    }).addTo(map);

    circle.bindTooltip(marker.label, {
      permanent: true,
      direction: 'center',
      offset: [0, 0],
      className: 'price-label' + (isObject ? ' object-label' : ''),
      opacity: 0
    });
    circle.bindPopup(marker.popup, { maxWidth: 320, minWidth: 220 });
    if (isObject) { circle.bringToFront(); }
    circles.push(circle);
  });

  // Фактические размеры подсказок: при оценке на глаз подписи
  // всё ещё немного перекрывались.
  var sizes = circles.map(function (circle, index) {
    var element = circle.getTooltip().getElement();
    if (element && element.offsetWidth && element.offsetHeight) {
      return { w: element.offsetWidth, h: element.offsetHeight };
    }
    return labelSize(
      markers[index].label,
      markers[index].kind === 'object'
    );
  });

  var placed = [];

  markers.forEach(function (marker, index) {
    var isObject = marker.kind === 'object';
    var size = sizes[index];
    var anchor = points[index];
    var variants = candidates(size.w, size.h);
    var chosen = null;
    var best = null;
    var bestArea = Infinity;

    for (var i = 0; i < variants.length; i++) {
      var dx = variants[i][0];
      var dy = variants[i][1];
      var pad = isObject ? 6 : 4;
      var rect = {
        left: anchor.x + dx - pad,
        top: anchor.y + dy - pad,
        right: anchor.x + dx + size.w + pad,
        bottom: anchor.y + dy + size.h + pad
      };

      if (
        rect.left < 2 ||
        rect.top < 2 ||
        rect.right > mapSize.x - 2 ||
        rect.bottom > mapSize.y - 2
      ) {
        continue;
      }

      var conflict = false;
      for (var p = 0; p < placed.length; p++) {
        if (overlaps(rect, placed[p])) {
          conflict = true;
          break;
        }
      }
      if (!conflict) {
        for (var z = 0; z < zones.length; z++) {
          if (overlaps(rect, zones[z])) {
            conflict = true;
            break;
          }
        }
      }

      if (!conflict) {
        chosen = { dx: dx, dy: dy, rect: rect };
        break;
      }

      var area = 0;
      for (var q = 0; q < placed.length; q++) {
        var other = placed[q];
        var ow = Math.max(
          0,
          Math.min(rect.right, other.right) - Math.max(rect.left, other.left)
        );
        var oh = Math.max(
          0,
          Math.min(rect.bottom, other.bottom) - Math.max(rect.top, other.top)
        );
        area += ow * oh;
      }
      if (area < bestArea) {
        bestArea = area;
        best = { dx: dx, dy: dy, rect: rect };
      }
    }

    if (!chosen) {
      chosen = best || {
        dx: -size.w / 2,
        dy: -size.h - 8,
        rect: {
          left: anchor.x - size.w / 2,
          top: anchor.y - size.h - 8,
          right: anchor.x + size.w / 2,
          bottom: anchor.y - 8
        }
      };
    }
    placed.push(chosen.rect);

    var tooltip = circles[index].getTooltip();
    tooltip.options.offset = L.point(
      chosen.dx + size.w / 2,
      chosen.dy + size.h / 2
    );
    tooltip._setPosition(
      map.latLngToLayerPoint(circles[index].getLatLng())
    );
    tooltip.setOpacity(1);
  });

  setTimeout(function () { map.invalidateSize(); }, 250);
})();
</script>
</body>
</html>
"""
