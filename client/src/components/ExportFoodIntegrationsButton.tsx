import { useState } from 'react';
import { FileSpreadsheet, Loader2 } from 'lucide-react';
import { useProjects } from '../hooks/useRedmine';
import { exportFoodIntegrations, findFoodProjects } from '../utils/exportFoodIntegrations';

// Baixa a planilha de progresso das integrações dos projetos Food
export function ExportFoodIntegrationsButton() {
  const { data: projects } = useProjects();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const food = findFoodProjects(projects ?? []);

  const run = async () => {
    setBusy(true);
    setError(null);
    try {
      await exportFoodIntegrations(projects ?? []);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Falha ao gerar a planilha.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="flex flex-col items-end gap-1">
      <button
        onClick={run}
        disabled={busy || !projects}
        title={
          food.length
            ? `Projetos: ${food.map((p) => p.name).join(', ')}`
            : 'Nenhum projeto Food encontrado'
        }
        className="inline-flex items-center gap-1.5 rounded-md border border-emerald-300 bg-emerald-50 px-3 py-1.5 text-sm font-medium text-emerald-700 hover:bg-emerald-100 disabled:opacity-50 dark:border-emerald-700 dark:bg-emerald-900/30 dark:text-emerald-300"
      >
        {busy ? <Loader2 size={15} className="animate-spin" /> : <FileSpreadsheet size={15} />}
        {busy ? 'Gerando…' : 'Planilha integrações Food'}
      </button>
      {error && <span className="text-xs text-red-600">{error}</span>}
    </div>
  );
}
