from .grader import _call_gemini, _build_context_preamble

ENTITY_PROMPT = """
Analyze this video and extract all important entities mentioned or shown. Categorize each entity into one of these types:

- **technology**: Software, frameworks, APIs, programming languages, AI models (e.g., "IBM watsonx.ai", "Python", "Granite")
- **organization**: Companies, institutions, teams (e.g., "IBM", "MIT")
- **person**: People mentioned or shown (e.g., presenters, referenced experts)
- **product**: Specific products or services (e.g., "watsonx Orchestrate", "Langflow")
- **concept**: Key ideas, methodologies, techniques (e.g., "RAG", "prompt engineering", "ethical AI")
- **industry**: Industries or domains targeted (e.g., "healthcare", "finance", "education")
- **dataset**: Any datasets mentioned
- **metric**: Quantitative claims or performance metrics mentioned

For each entity, provide the context (the sentence or situation where it appeared).

Respond with ONLY valid JSON in this exact format (no markdown fences):
{
    "entities": [
        {
            "type": "<entity_type>",
            "value": "<entity_name>",
            "context": "<brief context where entity was mentioned>"
        }
    ]
}
"""


def extract_entities(video_file, context=None, on_status=None):
    """Extract entities. Returns (entities_list, cost_info)."""
    prompt = _build_context_preamble(context) + ENTITY_PROMPT
    result, cost = _call_gemini(video_file, prompt, temperature=0.1, on_status=on_status)
    return result["entities"], cost
