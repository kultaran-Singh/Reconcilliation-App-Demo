"""Stand-ins for modules that are not part of this project."""
import logging

import streamlit as st


def get_logger(name):
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(name)s %(levelname)s %(message)s")
    return logging.getLogger(name)


def dummy_app(name):
    def run_app():
        st.info(f"{name} is a placeholder module.")
    return run_app
