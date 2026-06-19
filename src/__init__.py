"""Capture frame utilities."""

__all__ = ["TaskRouter", "TaskRouterResult", "route_task"]


def __getattr__(name: str):
    if name in __all__:
        from src import task_router

        return getattr(task_router, name)
    raise AttributeError(name)
