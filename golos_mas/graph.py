from typing import TypedDict, Any
from pathlib import Path
import os
import tempfile
from langgraph.graph import StateGraph, START, END
from .agents import ExcelAgent, AnalyticsAgent, EvidenceAgent, QuoteSelectionAgent, QuoteLimitAgent, CoverageAgent
from .monthly_summary import MonthlySummaryAgent
from .render import PresentationAgent
from .template_render import TemplatePresentationAgent
from .quality import QualityAgent
from .statuses import StatusAgent
from .promises import PromisesAgent
from .topic_mapping import TopicMappingAgent
from .semantic_matching import SemanticMatchingAgent
from .methodology import PrioritizationAgent
from .review_agents import ToolReviewAgent
from .source_inventory import SourceInventory
from .portable import WindowsFontPreflight, WindowsCompatibilityAgent

class ReportState(TypedDict, total=False):
    schema_json: str | None
    mau_boundaries: str
    topic_map_json: str | None
    semantic_map: dict
    semantic_model_calls: int
    topic_map: dict
    promises_json: str | None
    promise_report: dict[str, Any]
    coverage: dict[str, Any]
    statuses_json: str | None
    template: str | None
    windows_ready: bool
    windows_font_policy: str
    target_platform: str
    font_dirs: list[str]
    font_catalog: Any
    compatibility: dict[str, Any]
    workbook: str
    current_sheet: str | None
    auto_previous: bool
    previous_sheet: str | None
    detail_sheets: list[str] | None
    report_month: str | None
    infer_period: bool
    max_quotes_per_topic: int
    date_filter: dict[str, Any] | None
    skipped_rows: list[dict[str, Any]]
    incomplete_products: dict[str, list[dict[str, Any]]]
    period: str
    output: str
    staging_target: str
    topics: list[dict[str, Any]]
    previous_topics: list[dict[str, Any]]
    signals: list[dict[str, Any]]
    warnings: list[str]
    narrative: str
    narrative_sources: list[dict[str, Any]]
    monthly_summary: dict[str, Any]
    slide_count: int
    rendered_quotes: list[dict[str, Any]]
    source_inventory: dict[str, Any]
    source_columns: dict[str, dict[str, str]]
    agent_decisions: list[dict[str, Any]]
    matching_review_attempts: int
    matching_review_action: str
    evidence_review_attempts: int
    evidence_review_action: str

class SelectPresentationAgent:
    def __call__(self, state):
        if (state.get('promise_report') or state.get('statuses_json')) and not state.get('template'):
            raise ValueError('Для формирования обещаний или значков статуса укажите --template')
        target=Path(state['output']).resolve()
        sources=[Path(state[k]).resolve() for k in ('workbook','template','statuses_json','promises_json','topic_map_json','schema_json') if state.get(k)]
        if target in sources: raise ValueError('Выходная презентация совпадает с исходным файлом')
        target.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix='.golos-',suffix='.pptx',dir=target.parent,delete=False) as tmp:
            staging=Path(tmp.name)
        try:
            staged_state=dict(state,output=str(staging))
            from .typography import use_catalog
            with use_catalog(state.get('font_catalog') if state.get('windows_ready') else None):
                result=(TemplatePresentationAgent() if state.get('template') else PresentationAgent())(staged_state)
            return {**result,'staging_target':str(target)}
        except BaseException:
            staging.unlink(missing_ok=True)
            raise

class PublishAgent:
    def __call__(self,state):
        staging=Path(state['output']); target=Path(state['staging_target'])
        try: os.replace(staging,target)
        except BaseException:
            staging.unlink(missing_ok=True)
            raise
        return {'output':str(target)}

class QuoteSelectionStage:
    def __init__(self, llm, enabled, maximum):
        self.delegate = QuoteSelectionAgent(llm, enabled, maximum)

    def __call__(self, state):
        result = self.delegate(state)
        if result and state.get('evidence_review_action') == 'retry':
            for previous, current in zip(state['topics'], result['topics']):
                history = list(previous.get('quote_attempt_history', []))
                if previous.get('quote_selection_stats'):
                    history.append(previous['quote_selection_stats'])
                current['quote_attempt_history'] = history
        return result

def create_graph(llm=None, use_model_quotes=False, use_model_matching=False, max_quote_candidates=0, agentic=True):
    if agentic:
        return create_agent_team(llm, use_model_quotes, use_model_matching, max_quote_candidates)
    # Explicit programmatic review mode for callers using agentic=False.
    graph=StateGraph(ReportState)
    for name,agent in [('font_preflight',WindowsFontPreflight()),('excel',ExcelAgent()),('source_inventory',SourceInventory()),('prioritization',PrioritizationAgent()),('topic_mapping',TopicMappingAgent()),('semantic_matching',SemanticMatchingAgent(llm,use_model_matching)),('analytics',AnalyticsAgent()),('matching_review',ToolReviewAgent(llm,'matching',retry_allowed=use_model_matching)),('statuses',StatusAgent()),('promises',PromisesAgent()),('evidence',EvidenceAgent()),('quote_selection',QuoteSelectionStage(llm,use_model_quotes,max_quote_candidates)),('evidence_review',ToolReviewAgent(llm,'evidence',allow_text=use_model_quotes,retry_allowed=use_model_quotes)),('quote_limit',QuoteLimitAgent()),('coverage',CoverageAgent()),('narrative',MonthlySummaryAgent()),('presentation',SelectPresentationAgent()),('windows_compatibility',WindowsCompatibilityAgent()),('quality',QualityAgent()),('publish',PublishAgent())]:
        graph.add_node(name,agent)
    graph.add_edge(START,'font_preflight');graph.add_edge('font_preflight','excel')
    for left,right in [('excel','source_inventory'),('source_inventory','prioritization'),('prioritization','topic_mapping'),('topic_mapping','semantic_matching'),('semantic_matching','analytics'),('analytics','matching_review'),('statuses','promises'),('promises','evidence'),('evidence','quote_selection'),('quote_selection','evidence_review'),('quote_limit','coverage'),('coverage','narrative'),('narrative','presentation'),('presentation','windows_compatibility'),('windows_compatibility','quality'),('quality','publish'),('publish',END)]:
        graph.add_edge(left,right)
    graph.add_conditional_edges('matching_review',lambda state: state.get('matching_review_action','accept'),{'retry':'semantic_matching','accept':'statuses'})
    graph.add_conditional_edges('evidence_review',lambda state: state.get('evidence_review_action','accept'),{'retry':'quote_selection','accept':'quote_limit'})
    return graph.compile()

class SequentialReportAgent:
    """Run one role's fixed steps and record the actual analytical model calls."""

    def __init__(self, name, steps, count_model_calls=None):
        self.name = name
        self.steps = steps
        self.count_model_calls = count_model_calls

    def __call__(self, state):
        current = dict(state)
        updates = {}
        for _, step in self.steps:
            result = step(current)
            current.update(result)
            updates.update(result)
        calls = self.count_model_calls(current) if self.count_model_calls else 0
        updates['agent_decisions'] = [*current.get('agent_decisions', []), {
            'agent': self.name,
            'action': 'completed',
            'tools': [name for name, _ in self.steps],
            'model_calls': calls,
            'orchestration_model_calls': 0,
            'invalid_tool_replies': 0,
        }]
        return updates


def create_agent_team(llm=None, use_model_quotes=False, use_model_matching=False, max_quote_candidates=0):
    """Run the four report roles in order and call the model only for enabled analysis."""
    graph = StateGraph(ReportState)
    workers = [
        SequentialReportAgent('data', [
            ('validate_windows_fonts', WindowsFontPreflight()),
            ('read_workbook', ExcelAgent()),
            ('inventory_sources', SourceInventory()),
            ('apply_prioritization', PrioritizationAgent()),
            ('prepare_mapping', TopicMappingAgent()),
        ]),
        SequentialReportAgent('analyst', [
            ('semantic_matching', SemanticMatchingAgent(llm, use_model_matching)),
            ('analyze_topics', AnalyticsAgent()),
            ('apply_statuses', StatusAgent()),
            ('analyze_promises', PromisesAgent()),
        ], lambda state: state.get('semantic_model_calls', 0)),
        SequentialReportAgent('editor', [
            ('collect_evidence', EvidenceAgent()),
            ('select_quotes', QuoteSelectionAgent(llm, use_model_quotes, max_quote_candidates)),
            ('apply_quote_limit', QuoteLimitAgent()),
            ('calculate_coverage', CoverageAgent()),
            ('prepare_summary', MonthlySummaryAgent()),
        ], lambda state: state['coverage']['quote_model_calls_attempted']),
        SequentialReportAgent('presentation', [
            ('build_presentation', SelectPresentationAgent()),
            ('check_windows_compatibility', WindowsCompatibilityAgent()),
            ('validate_presentation', QualityAgent()),
            ('save_presentation', PublishAgent()),
        ]),
    ]
    previous = START
    for worker in workers:
        graph.add_node(worker.name, worker)
        graph.add_edge(previous, worker.name)
        previous = worker.name
    graph.add_edge(previous, END)
    return graph.compile()
