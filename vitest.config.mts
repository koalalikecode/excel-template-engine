import { defineConfig } from 'vitest/config';

export default defineConfig({
    test: {
        globals: true,
        include: ['src/**/*.test.ts'],
        // Needs LibreOffice: npm run test:office
        exclude: ['src/office.test.ts'],
    },
});
