import { defineConfig } from 'vitest/config';

// Configuración propia de las pruebas: no carga el plugin de Wails para poder probar
// el motor (hoja, fórmulas, VBA, retos) sin haber generado los bindings.
export default defineConfig({
  test: { include: ['test/**/*.test.ts'], environment: 'node' },
});
