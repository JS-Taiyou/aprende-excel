import { useCallback } from 'react';
import { uiTerm } from '../engine/profile';
import { useProfile } from './use-data';

/** `t('Datos')` devuelve el término de la interfaz de Excel en el idioma activo. */
export function useExcelT() {
  const profile = useProfile();
  return useCallback((es: string) => uiTerm(es, profile.lang), [profile.lang]);
}
