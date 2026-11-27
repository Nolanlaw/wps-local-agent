# SPDX-License-Identifier: MIT
"""The versioned request envelope shared by single writes and batch plans."""

from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field, JsonValue, StringConstraints


OperationKey = Annotated[str, StringConstraints(pattern=r"^[A-Za-z0-9][A-Za-z0-9._:-]{0,127}$")]
OperationName = Annotated[str, StringConstraints(pattern=r"^[a-z][a-z0-9_]{0,15}\.[a-z][a-z0-9_]{0,47}$")]


class WpsOperation(BaseModel):
    model_config = ConfigDict(extra="forbid")

    op: OperationName
    params: dict[str, JsonValue]


class WpsOpPlan(BaseModel):
    model_config = ConfigDict(extra="forbid")

    version: Literal[1] = 1
    operation_key: OperationKey
    expected_revision: Annotated[int, Field(ge=0, strict=True)] | None = None
    operations: list[WpsOperation] = Field(min_length=1, max_length=64)

    def intent(self):
        return self.model_dump(mode="json", exclude={"expected_revision"})
