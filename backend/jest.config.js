module.exports = {
  moduleFileExtensions: ["js", "json", "ts"],
  rootDir: ".",
  testRegex: ".*\\.spec\\.ts$",
  transform: {
    "^.+\\.(t|j)s$": ["ts-jest", { tsconfig: "<rootDir>/tsconfig.test.json" }],
  },
  collectCoverageFrom: ["src/**/*.(t|j)s", "!src/main.ts", "!src/**/*.module.ts"],
  coverageDirectory: "./coverage",
  testEnvironment: "node",
};
