import { defineConfig } from 'vitest/config';

// Far from UTC, so that a wrong use of the local time zone shows up on every machine
process.env.TZ = 'Asia/Ho_Chi_Minh';

export default defineConfig({
    test: {
        globals: true,
        include: ['src/**/*.test.ts'],
        // Needs LibreOffice: npm run test:office
        exclude: ['src/office.test.ts'],
    },
});
