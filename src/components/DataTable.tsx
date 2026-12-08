import { useMemo, useState, type ReactNode } from 'react';
import {
  Button,
  Input,
  Select,
  Spinner,
  Table,
  TableBody,
  TableCell,
  TableHeader,
  TableHeaderCell,
  TableRow,
  TableSelectionCell,
  Text,
} from '@fluentui/react-components';
import {
  ArrowDownload20Regular,
  Dismiss20Regular,
  Search20Regular,
  ChevronLeft20Regular,
  ChevronRight20Regular,
} from '@fluentui/react-icons';
import { downloadCsv } from '../utils/format';

export interface Column<T> {
  key: string;
  label: string;
  render?: (row: T) => ReactNode;
  value?: (row: T) => string | number | boolean | null | undefined;
  width?: number;
  /**
   * Adds a dropdown filter built from the values in the data. `true` uses the column value; a function returns
   * several values per row (e.g. one per department) and a row matches when any of them is selected.
   */
  filter?: boolean | ((row: T) => string[]);
}

const EMPTY = '\u0000empty';

interface Props<T> {
  rows: T[] | undefined;
  columns: Column<T>[];
  getId: (row: T) => string;
  loading?: boolean;
  selectable?: boolean;
  selected?: Set<string>;
  onSelectionChange?: (s: Set<string>) => void;
  onRowClick?: (row: T) => void;
  toolbar?: ReactNode;
  exportName?: string;
  pageSize?: number;
  /** Extra text the search box matches that is not shown as a column, e.g. alternate email addresses. */
  searchText?: (row: T) => string;
}

export function DataTable<T>({
  rows = [],
  columns,
  getId,
  loading,
  selectable,
  selected = new Set(),
  onSelectionChange,
  onRowClick,
  toolbar,
  exportName,
  pageSize = 50,
  searchText,
}: Props<T>) {
  const [query, setQuery] = useState('');
  const [sort, setSort] = useState<{ key: string; dir: 'ascending' | 'descending' } | null>(null);
  const [page, setPage] = useState(0);
  const [filters, setFilters] = useState<Record<string, string>>({});

  const val = (c: Column<T>, r: T) => (c.value ? c.value(r) : (r as any)[c.key]);
  const filterValues = (c: Column<T>, r: T): string[] => {
    const values = typeof c.filter === 'function' ? c.filter(r) : [String(val(c, r) ?? '').trim()];
    const present = values.filter(Boolean);
    return present.length ? present : [EMPTY];
  };
  const filterColumns = columns.filter((c) => c.filter);
  const options = useMemo(
    () =>
      Object.fromEntries(
        filterColumns.map((c) => {
          const counts = new Map<string, number>();
          for (const r of rows) for (const v of filterValues(c, r)) counts.set(v, (counts.get(v) ?? 0) + 1);
          return [
            c.key,
            [...counts.entries()].sort((a, b) => (a[0] === EMPTY ? 1 : b[0] === EMPTY ? -1 : a[0].localeCompare(b[0]))),
          ];
        }),
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [rows, columns],
  );
  const activeFilters = Object.entries(filters).filter(([, v]) => v);

  const filtered = useMemo(() => {
    // Every word must match somewhere, so "it disabled" finds disabled users in IT.
    const words = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
    let out = rows.filter((r) => {
      for (const [key, wanted] of activeFilters) {
        const c = columns.find((x) => x.key === key);
        if (c && !filterValues(c, r).includes(wanted)) return false;
      }
      if (!words.length) return true;
      const text = [...columns.map((c) => String(val(c, r) ?? '')), searchText?.(r) ?? ''].join(' ').toLowerCase();
      return words.every((w) => text.includes(w));
    });
    if (sort) {
      const col = columns.find((c) => c.key === sort.key)!;
      out.sort((a, b) => {
        const x = val(col, a) ?? '';
        const y = val(col, b) ?? '';
        const cmp = typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y));
        return sort.dir === 'ascending' ? cmp : -cmp;
      });
    }
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, query, sort, columns, filters]);

  const pages = Math.max(1, Math.ceil(filtered.length / pageSize));
  const current = Math.min(page, pages - 1);
  const visible = filtered.slice(current * pageSize, (current + 1) * pageSize);
  const allSelected = filtered.length > 0 && filtered.every((r) => selected.has(getId(r)));
  const someSelected = filtered.some((r) => selected.has(getId(r)));

  const toggle = (id: string) => {
    const s = new Set(selected);
    s.has(id) ? s.delete(id) : s.add(id);
    onSelectionChange?.(s);
  };
  const toggleAll = () => onSelectionChange?.(allSelected ? new Set() : new Set(filtered.map(getId)));

  const exportRows = () =>
    downloadCsv(
      exportName ?? 'export',
      filtered.map((r) => Object.fromEntries(columns.map((c) => [c.label, val(c, r)]))),
    );

  return (
    <div className="table-wrap">
      <div className="table-toolbar">
        <Input
          contentBefore={<Search20Regular />}
          placeholder="Search…"
          value={query}
          onChange={(_, d) => {
            setQuery(d.value);
            setPage(0);
          }}
          style={{ minWidth: 260 }}
        />
        {filterColumns.map((c) => (
          <Select
            key={c.key}
            aria-label={`Filter by ${c.label}`}
            value={filters[c.key] ?? ''}
            onChange={(_, d) => {
              setFilters({ ...filters, [c.key]: d.value });
              setPage(0);
            }}
          >
            <option value="">All {c.label.toLowerCase()}</option>
            {(options[c.key] ?? []).map(([v, n]) => (
              <option key={v} value={v}>
                {v === EMPTY ? `(no ${c.label.toLowerCase()})` : v} ({n})
              </option>
            ))}
          </Select>
        ))}
        {(activeFilters.length > 0 || query) && (
          <Button
            appearance="subtle"
            icon={<Dismiss20Regular />}
            onClick={() => {
              setFilters({});
              setQuery('');
              setPage(0);
            }}
          >
            Clear
          </Button>
        )}
        {toolbar}
        <div className="spacer" />
        {loading && <Spinner size="tiny" />}
        <Text size={200}>
          {filtered.length} item{filtered.length === 1 ? '' : 's'}
          {selectable && selected.size > 0 && ` · ${selected.size} selected`}
        </Text>
        <Button icon={<ArrowDownload20Regular />} onClick={exportRows} disabled={!filtered.length}>
          CSV
        </Button>
      </div>
      <div className="table-scroll">
        <Table size="small" sortable>
          <TableHeader>
            <TableRow>
              {selectable && (
                <TableSelectionCell checked={allSelected ? true : someSelected ? 'mixed' : false} onClick={toggleAll} />
              )}
              {columns.map((c) => (
                <TableHeaderCell
                  key={c.key}
                  style={c.width ? { width: c.width } : undefined}
                  sortDirection={sort?.key === c.key ? sort.dir : undefined}
                  onClick={() =>
                    setSort((s) =>
                      s?.key === c.key
                        ? { key: c.key, dir: s.dir === 'ascending' ? 'descending' : 'ascending' }
                        : { key: c.key, dir: 'ascending' },
                    )
                  }
                >
                  {c.label}
                </TableHeaderCell>
              ))}
            </TableRow>
          </TableHeader>
          <TableBody>
            {visible.map((r) => {
              const id = getId(r);
              return (
                <TableRow
                  key={id}
                  onClick={() => onRowClick?.(r)}
                  style={onRowClick ? { cursor: 'pointer' } : undefined}
                  aria-selected={selected.has(id)}
                >
                  {selectable && (
                    <TableSelectionCell
                      checked={selected.has(id)}
                      onClick={(e) => {
                        e.stopPropagation();
                        toggle(id);
                      }}
                    />
                  )}
                  {columns.map((c) => (
                    <TableCell key={c.key}>{c.render ? c.render(r) : String(val(c, r) ?? '')}</TableCell>
                  ))}
                </TableRow>
              );
            })}
            {!visible.length && !loading && (
              <TableRow>
                <TableCell colSpan={columns.length + (selectable ? 1 : 0)}>
                  <Text italic>No items</Text>
                </TableCell>
              </TableRow>
            )}
          </TableBody>
        </Table>
      </div>
      {pages > 1 && (
        <div className="table-pager">
          <Button
            aria-label="Previous page"
            icon={<ChevronLeft20Regular />}
            disabled={current === 0}
            onClick={() => setPage(current - 1)}
          />
          <Text>
            Page {current + 1} / {pages}
          </Text>
          <Button
            aria-label="Next page"
            icon={<ChevronRight20Regular />}
            disabled={current >= pages - 1}
            onClick={() => setPage(current + 1)}
          />
        </div>
      )}
    </div>
  );
}
