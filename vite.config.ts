import { defineConfig } from "vite";
import { resolve } from "node:path";
import * as devCerts from "office-addin-dev-certs";

// office-addin-dev-certs gera e instala no Windows Certificate Store um CA
// confiável, resolvendo o erro "certificado de segurança não válido" do Excel.
export default defineConfig(async () => {
  const httpsOptions = await devCerts.getHttpsServerOptions();

  return {
    plugins: [],
    resolve: {
      alias: {
        "@": resolve(__dirname, "src"),
      },
    },
    server: {
      port: 3000,
      https: httpsOptions,
      strictPort: true,
    },
    build: {
      outDir: "dist",
      emptyOutDir: true,
      target: "es2022",
      rollupOptions: {
        input: {
          taskpane: resolve(__dirname, "src/taskpane/index.html"),
        },
      },
    },
  };
});
