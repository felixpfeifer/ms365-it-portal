export type ChartNode = { id: string; label: string; department: string; person: string };
export type ChartEdge = { from: string; to: string; both: boolean };
export type Chart = { nodes: ChartNode[]; edges: ChartEdge[] };
export const chartStorageKey = 'asta.organisation-chart';

export function isChart(value: unknown): value is Chart {
  const chart = value as Partial<Chart> | null;
  return (
    !!chart &&
    Array.isArray(chart.nodes) &&
    Array.isArray(chart.edges) &&
    chart.nodes.every(
      (node) => node && [node.id, node.label, node.department, node.person].every((field) => typeof field === 'string'),
    ) &&
    chart.edges.every(
      (edge) => edge && typeof edge.from === 'string' && typeof edge.to === 'string' && typeof edge.both === 'boolean',
    )
  );
}
