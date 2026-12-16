export function share(total, count, month, names = []) {
  total = Math.round(total || 0);
  const ar = Math.round(total * 0.6);
  const pool = total - ar;
  const base = Math.floor(pool / count);
  const labels = Array.from({length:count}, (_,i) =>
    names[i]?.trim().replace(/\s+/g,' ').toUpperCase() || 'FA '+(i+1));
  // Calendar rotation stays identical on isolated and combined monthly exports.
  const order = [...labels].sort();
  const ranks = labels.map((name,i) => {
    const pos = order.indexOf(name);
    order[pos] = null;
    return (pos + count - month % count) % count;
  });
  const values = ranks.map(rank => base + Number(rank < pool - base * count));
  return {ar, pool, labels, ranks, values};
}

export function recipients(parts, months) {
  return [...new Set(months.flatMap(m => parts[m].labels))].map(name => ({
    name, vals: months.map(m => parts[m].values.reduce((v,x,i) =>
      v + (parts[m].labels[i] === name ? x : 0),0))
  }));
}
