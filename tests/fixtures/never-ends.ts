// A verification script that never finishes, which tests/tools/hang-guard.integration.test.ts runs under the hang guard.
setInterval(() => {}, 1000);
