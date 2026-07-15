module.exports = {
  preset: 'ts-jest',
  testEnvironment: 'jsdom',
  roots: ['<rootDir>/src'],
  testMatch: ['**/*.test.ts', '**/*.test.tsx'],
  moduleNameMapper: {
    '\\.(scss|css)$': '<rootDir>/src/__mocks__/scss.js',
    '^@pnp/sp$': '<rootDir>/src/__mocks__/pnp.js',
    '^@pnp/sp/.*$': '<rootDir>/src/__mocks__/pnp.js'
  },
  transform: {
    '^.+\\.(ts|tsx)$': ['ts-jest', { tsconfig: 'tsconfig.jest.json' }]
  },
  setupFilesAfterEnv: ['@testing-library/jest-dom']
};
