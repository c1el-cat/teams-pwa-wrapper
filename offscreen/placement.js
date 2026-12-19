const corners = new Set(['bottom-right','top-right','bottom-left','top-left']);

// Use the preference read from the visible Teams window. Geometry is a fallback
// while the settings UI is still loading.
module.exports = function placement(items, viewport, work, preferred) {
  const positions = new Map();
  if (corners.has(preferred)) {
    const right = preferred.endsWith('right');
    const top = preferred.startsWith('top');
    const group = [...items].reverse();
    let offset = 12;
    for (const item of group) {
      const toast = item.anchor || item.areas[0];
      const x = right ? work.width - toast.width - 12 : 12;
      const y = top ? offset : work.height - offset - toast.height;
      positions.set(item.id, { x: work.x + x, y: work.y + y });
      offset += toast.height + 12;
    }
    return positions;
  }

  const groups = new Map();
  for (const item of items) {
    const toast = item.anchor || item.areas[0];
    const center = toast.x + toast.width / 2;
    const side = center < viewport.width / 2 ? 'left' : 'right';
    if (!groups.has(side)) groups.set(side, []);
    groups.get(side).push({ id: item.id, toast });
  }
  for (const [side, group] of groups) {
    const topDistance = Math.min(...group.map(({toast}) => toast.y));
    const bottomDistance = viewport.height - Math.max(...group.map(({toast}) => toast.y + toast.height));
    const fromTop = topDistance < bottomDistance;
    group.sort((a,b) => fromTop ? a.toast.y-b.toast.y : b.toast.y-a.toast.y);
    let offset=12;
    for (const {id,toast} of group) {
      positions.set(id,{x:work.x+(side==='left'?12:work.width-toast.width-12),
        y:work.y+(fromTop?offset:work.height-offset-toast.height)});
      offset+=toast.height+12;
    }
  }
  return positions;
};
