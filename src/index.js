import 'dotenv/config';
import * as readline from 'readline';
import { runAgent } from './agent.js';

const rl = readline.createInterface({
  input: process.stdin,
  output: process.stdout
});

function prompt(question) {
  return new Promise(resolve => rl.question(question, resolve));
}

async function main() {
  console.log('═══════════════════════════════════════════');
  console.log('       🕷️  Web Scraper Agent');
  console.log('═══════════════════════════════════════════');
  console.log('Ask me to gather information from websites.');
  console.log('Type "exit" to quit.\n');

  while (true) {
    const query = await prompt('You: ');

    if (query.toLowerCase() === 'exit') {
      console.log('\nGoodbye!');
      break;
    }

    if (!query.trim()) {
      continue;
    }

    try {
      await runAgent(query);
    } catch (error) {
      console.error(`\n❌ Error: ${error.message}\n`);
    }
  }

  rl.close();
}

main();
