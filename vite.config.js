import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  build: {
    outDir: 'dist',
    // Augmenter la limite d'avertissement pour xlsx (lib volumineuse)
    chunkSizeWarningLimit: 1500,
  },
})
