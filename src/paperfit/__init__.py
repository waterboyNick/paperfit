"""PaperFit academic Word formatting toolkit."""
__version__ = "0.1.0.dev18"

# Stable Agent-facing entry points. The lower-level CLI remains available for
# compatibility, while Harness integrations can use the task contract directly.
from .orchestration import AgentRequest, JobStatus, TemplateSupport, create_job, run_structured_job

__all__ = [
    "AgentRequest",
    "JobStatus",
    "TemplateSupport",
    "create_job",
    "run_structured_job",
]
