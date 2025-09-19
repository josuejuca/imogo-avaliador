from agno.agent import Agent
from agno.models.groq import Groq
from agno.tools.duckduckgo import DuckDuckGoTools

agent = Agent(
    model=Groq(id="openai/gpt-oss-120b"),
    description="Você é um agente de IA!",
    tools=[DuckDuckGoTools()],      
    markdown=True                   
)

agent.print_response("Qual foi o ultimo jogo do liverpool?", stream=True)
