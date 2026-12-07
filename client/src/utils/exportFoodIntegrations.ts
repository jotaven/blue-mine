// Gera uma planilha (.xlsx) com o progresso das integrações dos projetos "Food":
// aba Resumo (por etapa, projeto e responsável) + aba Tarefas (lista completa).
import { redmineApi, getStoredAuth } from '../api/redmine';
import type { Issue, Project } from '../types/redmine';

const CF_DEV = 141; // DEV Desenvolvedor(a)

// Etapas do fluxo até a integração, na ordem em que aparecem no relatório
export const STAGES = [
  'A fazer',
  'Em desenvolvimento',
  'Em validação',
  'Aguardando integração',
  'Integrado',
  'Impedido',
] as const;
type Stage = (typeof STAGES)[number];

export function stageOf(issue: Issue): Stage {
  const id = issue.status.id;
  const n = issue.status.name.toLowerCase();
  if (id === 35 || n.includes('integra')) return 'Aguardando integração';
  // Atualização (36) e Fechamento (29) já passaram pela integração
  if (issue.status.is_closed || id === 36 || id === 29) return 'Integrado';
  if (n.includes('impedid')) return 'Impedido';
  if (n.includes('revis') || n.includes('teste')) return 'Em validação';
  if (n.includes('andamento') || n.includes('corre')) return 'Em desenvolvimento';
  return 'A fazer';
}

function cfStr(issue: Issue, id: number): string {
  const v = issue.custom_fields?.find((f) => f.id === id)?.value;
  if (!v) return '';
  return Array.isArray(v) ? v.join(', ') : v;
}

function toDate(s?: string | null): Date | '' {
  if (!s) return '';
  const d = new Date(s.length === 10 ? `${s}T00:00:00` : s);
  return isNaN(d.getTime()) ? '' : d;
}

export function findFoodProjects(projects: Project[]): Project[] {
  return projects.filter((p) => /food/i.test(p.name) || /food/i.test(p.identifier));
}

async function fetchFoodIssues(projects: Project[]): Promise<Issue[]> {
  const lists = await Promise.all(projects.map((p) => redmineApi.getAllProjectIssues(p.id)));
  // O Redmine inclui subprojetos no project_id: deduplica por ID
  const byId = new Map<number, Issue>();
  lists.flat().forEach((i) => byId.set(i.id, i));
  return [...byId.values()].sort((a, b) => a.id - b.id);
}

export async function exportFoodIntegrations(projects: Project[]): Promise<number> {
  const food = findFoodProjects(projects);
  if (!food.length) throw new Error('Nenhum projeto com "Food" no nome foi encontrado.');

  const [XLSX, issues] = await Promise.all([import('xlsx'), fetchFoodIssues(food)]);
  if (!issues.length) throw new Error('Nenhuma tarefa encontrada nos projetos Food.');

  const baseUrl = (getStoredAuth()?.url ?? '').replace(/\/+$/, '');
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // ---------- Aba Tarefas ----------
  const header = [
    'ID',
    'Projeto',
    'Tipo',
    'Assunto',
    'Etapa',
    'Situação (Redmine)',
    'Responsável',
    'Desenvolvedor',
    'Versão',
    '% feito',
    'Início',
    'Previsão',
    'Atrasada?',
    'Atualizada em',
  ];
  const rows = issues.map((i) => {
    const stage = stageOf(i);
    const due = toDate(i.due_date);
    const late = due && stage !== 'Integrado' && due < today ? 'Sim' : '';
    return [
      i.id,
      i.project.name,
      i.tracker.name,
      i.subject,
      stage,
      i.status.name,
      i.assigned_to?.name ?? '',
      cfStr(i, CF_DEV),
      i.fixed_version?.name ?? '',
      (stage === 'Integrado' ? 100 : (i.done_ratio ?? 0)) / 100,
      toDate(i.start_date),
      due,
      late,
      toDate(i.updated_on),
    ];
  });
  const wsTasks = XLSX.utils.aoa_to_sheet([header, ...rows], { cellDates: true });
  rows.forEach((r, idx) => {
    const ref = XLSX.utils.encode_cell({ r: idx + 1, c: 0 });
    if (baseUrl) wsTasks[ref].l = { Target: `${baseUrl}/issues/${r[0]}` };
    const pct = wsTasks[XLSX.utils.encode_cell({ r: idx + 1, c: 9 })];
    if (pct) pct.z = '0%';
    [10, 11, 13].forEach((c) => {
      const cell = wsTasks[XLSX.utils.encode_cell({ r: idx + 1, c })];
      if (cell && cell.t === 'd') cell.z = 'dd/mm/yyyy';
    });
  });
  wsTasks['!cols'] = [8, 22, 12, 60, 22, 22, 22, 22, 16, 9, 12, 12, 10, 14].map((wch) => ({ wch }));
  wsTasks['!autofilter'] = {
    ref: XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: rows.length, c: header.length - 1 },
    }),
  };

  // ---------- Aba Resumo ----------
  const countBy = (key: (i: Issue) => string) => {
    const m = new Map<string, Record<Stage, number>>();
    issues.forEach((i) => {
      const k = key(i) || '(sem responsável)';
      const rec =
        m.get(k) ?? (Object.fromEntries(STAGES.map((s) => [s, 0])) as Record<Stage, number>);
      rec[stageOf(i)]++;
      m.set(k, rec);
    });
    return [...m.entries()].sort(([a], [b]) => a.localeCompare(b));
  };

  const total = issues.length;
  const integrated = issues.filter((i) => stageOf(i) === 'Integrado').length;
  const waiting = issues.filter((i) => stageOf(i) === 'Aguardando integração').length;
  const lateCount = rows.filter((r) => r[12] === 'Sim').length;

  const aoa: (string | number | Date)[][] = [
    ['Progresso das integrações — Food'],
    ['Gerado em', new Date()],
    ['Projetos', food.map((p) => p.name).join(', ')],
    [],
    ['Indicador', 'Valor'],
    ['Total de tarefas', total],
    ['Integradas', integrated],
    ['Aguardando integração', waiting],
    ['Em andamento (antes da integração)', total - integrated - waiting],
    ['Atrasadas (prazo vencido, não integradas)', lateCount],
    ['% integrado', total ? integrated / total : 0],
    [],
    ['Por etapa', 'Qtd', '% do total'],
    ...STAGES.map((s) => {
      const n = issues.filter((i) => stageOf(i) === s).length;
      return [s, n, total ? n / total : 0];
    }),
    [],
    ['Por projeto', ...STAGES, 'Total', '% integrado'],
    ...countBy((i) => i.project.name).map(([k, rec]) => {
      const t = STAGES.reduce((a, s) => a + rec[s], 0);
      return [k, ...STAGES.map((s) => rec[s]), t, t ? rec['Integrado'] / t : 0];
    }),
    [],
    ['Por responsável', ...STAGES, 'Total'],
    ...countBy((i) => i.assigned_to?.name ?? '').map(([k, rec]) => [
      k,
      ...STAGES.map((s) => rec[s]),
      STAGES.reduce((a, s) => a + rec[s], 0),
    ]),
  ];
  const wsSummary = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
  // Formatos: data de geração e colunas de percentual
  const gen = wsSummary['B2'];
  if (gen) gen.z = 'dd/mm/yyyy hh:mm';
  aoa.forEach((row, r) => {
    const label = String(row[0] ?? '');
    if (label === '% integrado') wsSummary[XLSX.utils.encode_cell({ r, c: 1 })].z = '0%';
  });
  const pctCols = (startLabel: string, col: number, endLabel: string) => {
    const start = aoa.findIndex((row) => row[0] === startLabel);
    for (let r = start + 1; r < aoa.length && aoa[r].length && aoa[r][0] !== endLabel; r++) {
      const cell = wsSummary[XLSX.utils.encode_cell({ r, c: col })];
      if (cell) cell.z = '0%';
    }
  };
  pctCols('Por etapa', 2, 'Por projeto');
  pctCols('Por projeto', STAGES.length + 2, 'Por responsável');
  wsSummary['!cols'] = [40, ...STAGES.map(() => 14), 10, 12].map((wch) => ({ wch }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Resumo');
  XLSX.utils.book_append_sheet(wb, wsTasks, 'Tarefas');
  const stamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `integracoes-food-${stamp}.xlsx`);
  return total;
}
