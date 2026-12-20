// Coverage is a hard gate: CI (npm test) fails below 100% on every
// metric, so a green run proves full line/branch/function coverage.
export default {
  test: {
    coverage: {
      provider: 'v8',
      thresholds: {
        lines: 100,
        branches: 100,
        functions: 100,
        statements: 100,
      },
    },
  },
};
