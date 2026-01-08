
import OpenAI from 'openai';

const openai = new OpenAI();

/**
 * Planner class to generate execution plans for complex tasks
 */
export class Planner {
    /**
     * analyzeRequest - Determines if a request needs a complex plan or can be executed directly
     * @param {string} userRequest 
     * @returns {Promise<{needsPlan: boolean, plan?: string[]}>}
     */
    async analyzeRequest(userRequest) {
        const prompt = `
    You are a senior task planner for a web scraping agent.
    Your job is to analyze the user's request and determine if it requires a multi-step plan.
    
    The agent has the following tools:
    - navigate_to_url
    - extract_content (from current page)
    - click_element
    - fill_form
    - scroll_page
    - scrape_paginated_results (handles multiple pages automatically)
    - save_report / save_excel_report
    - Google Drive / OneDrive tools (search, read, upload)

    Simple requests (e.g., "Go to X and tell me Y", "Search Drive for Z") do NOT need a plan.
    Complex requests (e.g., "Compare prices between Amazon and eBay", "Research 5 competitors and create a matrix") DO need a plan.

    If a plan is needed, break it down into high-level steps.
    
    Output JSON format:
    {
      "needsPlan": boolean,
      "reasoning": "string explanation",
      "plan": ["Step 1", "Step 2", ...] (optional, only if needsPlan is true)
    }

    User Request: "${userRequest}"
    `;

        try {
            const completion = await openai.chat.completions.create({
                model: "gpt-4o",
                messages: [{ role: "user", content: prompt }],
                response_format: { type: "json_object" }
            });

            const result = JSON.parse(completion.choices[0].message.content);
            return result;
        } catch (error) {
            console.error("Planner error:", error);
            // Fallback: assume no plan is needed if planner fails
            return { needsPlan: false, reasoning: "Planner failed" };
        }
    }

    /**
     * generatePlan - Explicitly generates a plan for a given request
     */
    async generatePlan(userRequest) {
        return this.analyzeRequest(userRequest);
    }
}

export const planner = new Planner();
