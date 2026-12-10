"""Định tuyến sơ đồ luồng & Đường nối: Straight cho luồng ngang, Elbow cho cây phân cấp."""
from pptx.enum.shapes import MSO_CONNECTOR

def add_flow_connector(slide, conn_type="straight"):
    ctype = MSO_CONNECTOR.STRAIGHT if conn_type == "straight" else MSO_CONNECTOR.ELBOW
    return slide.shapes.add_connector(ctype, 0, 0, 100, 100)
