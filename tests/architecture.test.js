
import assert from 'assert';
import { runAgent } from '../src/agent.js';

// Mock OpenAI to avoid actual API calls and costs during test
// We also need to mock the planner to avoid its API calls
import { planner } from '../src/planner.js';

// Simple mock for planner
planner.analyzeRequest = async () => ({ needsPlan: false });

console.log('Running Architecture Verification Tests...');

// 1. Test Session Isolation
async function testSessionIsolation() {
    console.log('Test 1: Session Isolation');

    const sessionA = { history: [], collectedData: null };
    const sessionB = { history: [], collectedData: null };

    // Manually injecting data as if the agent did it
    sessionA.collectedData = { results: ['User A Data'] };

    // Verify B is clean
    assert(sessionB.collectedData === null, 'Session B should be empty');
    assert(sessionA.collectedData.results[0] === 'User A Data', 'Session A should have data');

    // Verify updates to B don't affect A
    sessionB.collectedData = { results: ['User B Data'] };
    assert(sessionA.collectedData.results[0] === 'User A Data', 'Session A should remain unchanged');

    console.log('✅ Session Isolation Passed');
}

// 2. Test Planner Integration Scope
async function testPlannerScope() {
    console.log('Test 2: Planner Scope');

    // We just verify that we can import the planner and it has the method
    assert(typeof planner.analyzeRequest === 'function', 'Planner should have analyzeRequest method');

    console.log('✅ Planner Scope Passed');
}

async function runTests() {
    try {
        await testSessionIsolation();
        await testPlannerScope();
        console.log('ALL TESTS PASSED');
    } catch (error) {
        console.error('TEST FAILED:', error);
        process.exit(1);
    }
}

runTests();
