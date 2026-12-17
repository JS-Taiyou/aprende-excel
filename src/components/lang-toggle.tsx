/**
 * Interruptor del idioma de Excel (español / inglés). No es el idioma de la
 * interfaz: decide cómo se escriben las fórmulas en las lecciones y en el simulador
 * (BUSCARV ⇄ VLOOKUP, «;» ⇄ «,», VERDADERO ⇄ TRUE, #N/D ⇄ #N/A).
 */
import { ToggleGroup, ToggleGroupItem } from '@/components/ui/toggle-group';
import { Tooltip, TooltipContent, TooltipTrigger } from '@/components/ui/tooltip';
import { PROFILE_LABEL, type ExcelLang } from '../engine/profile';

export function LangToggle({ value, onChange }: { value: ExcelLang; onChange: (lang: ExcelLang) => void }) {
  return (
    <Tooltip>
      <TooltipTrigger asChild>
        <ToggleGroup
          type="single"
          size="sm"
          variant="outline"
          value={value}
          aria-label="Idioma de tu Excel"
          onValueChange={next => {
            if (next === 'es' || next === 'en') onChange(next);
          }}
        >
          <ToggleGroupItem value="es" aria-label="Excel en español">
            ES
          </ToggleGroupItem>
          <ToggleGroupItem value="en" aria-label="Excel en inglés">
            EN
          </ToggleGroupItem>
        </ToggleGroup>
      </TooltipTrigger>
      <TooltipContent side="bottom">
        Idioma de tu Excel: {PROFILE_LABEL[value]}. Cambia los nombres de función (BUSCARV ⇄ VLOOKUP), el separador de argumentos y los errores.
      </TooltipContent>
    </Tooltip>
  );
}
