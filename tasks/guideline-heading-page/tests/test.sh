#!/bin/bash
# Runs the checks of the task on its outputs and writes the reward.
mkdir -p /logs/verifier
python3 -I /tests/verify.py /tests /app /logs/verifier
