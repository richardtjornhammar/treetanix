import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
                            build: {
                              rolldownOptions: {
                                output: {
                                  codeSplitting: {
                                    groups: [
                                      {
                                        name: 'react',
                            test: /[\\/]node_modules[\\/](react|react-dom)[\\/]/
                                      },
                                      {
                                        name: 'xlsx',
                            test: /[\\/]node_modules[\\/]xlsx[\\/]/
                                      },
                                      {
                                        name: 'icons',
                            test: /[\\/]node_modules[\\/]lucide-react[\\/]/
                                      }
                                    ]
                                  }
                                }
                              }
                            }
});
