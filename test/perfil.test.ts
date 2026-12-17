import { describe, expect, it } from 'vitest';
import { resolveFunction } from '../src/engine/evaluator/functions';
import { getProfile, localizeText, profileFor, setExcelLang, translateFormula, uiTerm } from '../src/engine/profile';
import { cellDisplay, setInput } from '../src/engine/model/sheet';
import { AHORA, f, libro } from './ayudas';

const canon = resolveFunction;

describe('perfil de idioma de Excel', () => {
  it('traduce fórmulas al inglés y de vuelta', () => {
    const es = '=BUSCARV(A2;$E$2:$F$6;2;FALSO)&" ; texto "&SI.ERROR(A1;"#N/D")';
    const en = translateFormula(es, profileFor('en'), canon);
    expect(en).toBe('=VLOOKUP(A2,$E$2:$F$6,2,FALSE)&" ; texto "&IFERROR(A1,"#N/A")');
    expect(translateFormula(en, profileFor('es'), canon)).toBe(es);
  });

  it('traduce los términos de la interfaz solo donde corresponden', () => {
    const texto = 'Ve a la pestaña **Datos** y pulsa **Ordenar**. Marca «Mis datos tienen encabezados» y elige De A a Z: De mayor a menor. Ordenar por una columna es fácil.';
    const en = localizeText(texto, profileFor('en'), canon);
    expect(en).toContain('**Data**');
    expect(en).toContain('**Sort**');
    expect(en).toContain('«My data has headers»');
    expect(en).toContain('Ordenar por una columna es fácil');
    expect(localizeText('Usa `BUSCARV` o `=SUMA(A1:A3;1)`', profileFor('en'), canon)).toBe('Usa `VLOOKUP` o `=SUM(A1:A3,1)`');
    expect(uiTerm('Hoja1', 'en')).toBe('Sheet1');
    expect(localizeText('Datos → Ordenar → Opciones', profileFor('en'), canon)).toBe('Data → Sort → Options');
  });

  it('la hoja muestra errores y lógicos en el idioma elegido', () => {
    const b = libro([[true, '=1/0', '=FUNCIONX(1)']]);
    try {
      expect(cellDisplay(b.sheets[0].cells.get('A1'))).toBe('VERDADERO');
      expect(cellDisplay(b.sheets[0].cells.get('B1'))).toBe('#¡DIV/0!');
      setExcelLang('en');
      expect(getProfile().lang).toBe('en');
      expect(cellDisplay(b.sheets[0].cells.get('A1'))).toBe('TRUE');
      expect(cellDisplay(b.sheets[0].cells.get('B1'))).toBe('#DIV/0!');
      expect(cellDisplay(b.sheets[0].cells.get('C1'))).toBe('#NAME?');
      expect(f(b, 'D1', '=A1&""')).toBe('TRUE');
      expect(f(b, 'D2', '=SUMA(1;2)')).toBe(3);
      expect(f(b, 'D3', '=#N/A')).toMatchObject({ code: '#N/D' });
      expect(cellDisplay(b.sheets[0].cells.get('D3'))).toBe('#N/A');
    } finally {
      setExcelLang('es');
    }
    expect(AHORA).toBeInstanceOf(Date);
  });

  it('escribe lógicos con el literal del idioma y los interpreta en ambos', () => {
    const cell = { input: '', value: null, format: {} };
    setInput(cell, 'TRUE');
    expect(cell.value).toBe(true);
    setInput(cell, 'falso');
    expect(cell.value).toBe(false);
  });
});
