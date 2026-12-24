// ==UserScript==
// @name         范围盘小区挂牌房源导出
// @namespace    odin.ke.com
// @version      1.4.0
// @description  在奥丁看板「面访工具」(report_id=132410) 的「小区挂牌房源情况」表上，按链家范围盘小区名单核对并导出居中 Excel（本月商机降序取前 50 排名+绿白色阶）。自动读取范围盘名单（可手动刷新/编辑），导出 .xlsx。
// @author       有你真好
// @include      https://odin.ke.com/report/detail?report_id=132410&project_id=0
// @match        https://house.link.lianjia.com/search/sale/default/gdiv_mt*
// @grant        none
// @run-at       document-idle
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/范围盘小区挂牌房源导出.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/范围盘小区挂牌房源导出.user.js
// ==/UserScript==

(function () {
  'use strict';

  var ODIN_HOST = 'odin.ke.com';
  // 只在下面这个完整地址显示工具面板，其他任何页面都不显示
  var TARGET_URL = 'https://odin.ke.com/report/detail?report_id=132410&project_id=0';
  var REPORT_ID = '132410';
  var API_PATH = '/kegate/proxy/odin/ubag/common/json/api/odin_data_query';

  // 链家范围盘列表接口（在用户登录的浏览器里跨子域调用；必须带 credentials）
  var RANGE_API = 'https://house.link.lianjia.com/search/searchQueryNew';

  // 范围盘小区名单存储键（保存在浏览器 localStorage，脚本加载时优先用它）
  var LS_KEY = 'odin_range_communities_v1';
  var LS_POS_KEY = 'odin_range_panel_pos_v1';
  // 请求模板（与线上看板「小区挂牌房源情况」图表一致；creator_uc_id 已置 0）
  var REQ_TEMPLATE = {"type_id": 5, "report_id": 132410, "visualize_chart_id": 0, "resource_type": 1, "chart_data": "{\"script_text\":null,\"is_total_fixed\":true,\"is_have_unit\":true,\"total_name\":\"聚合统计\",\"related_charts\":[],\"big_model\":0,\"is_total_selected\":false,\"date_range\":null,\"chart_code\":\"chart_jve2y\",\"cross_resource_list\":[],\"page_size\":12,\"sql_size\":1000,\"timestamp\":1752829262919,\"groupBy\":false,\"column_order_sorts\":[],\"columns\":[{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"行政区\",\"is_ratio\":false,\"column_key\":7517751,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7517751,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"行政区\",\"o_column_id\":0,\"column_code\":\"行政区\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"板块\",\"is_ratio\":false,\"column_key\":7517752,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7517752,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"板块\",\"o_column_id\":0,\"column_code\":\"板块\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"楼盘\",\"is_ratio\":false,\"column_key\":7517753,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7517753,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"楼盘\",\"o_column_id\":0,\"column_code\":\"楼盘\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"房源编号\",\"is_ratio\":false,\"column_key\":7517754,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517754,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"房源编号\",\"o_column_id\":0,\"column_code\":\"房源编号\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"挂牌日期\",\"is_ratio\":false,\"column_key\":7518015,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7518015,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"挂牌日期\",\"o_column_id\":0,\"column_code\":\"挂牌日期\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"外网呈现状态\",\"is_ratio\":false,\"column_key\":7517755,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7517755,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"外网呈现状态\",\"o_column_id\":0,\"column_code\":\"外网呈现状态\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"房源等级\",\"is_ratio\":false,\"column_key\":7517757,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"column_type\":\"dimension\",\"column_id\":7517757,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"房源等级\",\"o_column_id\":0,\"column_code\":\"房源等级\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_data_format\":{\"percentDecimalCount\":0,\"dataType\":\"\",\"autoUnitFormatRule\":\"Chinese\",\"numberDecimalCount\":\"2\",\"numberCoefficient\":1,\"numberUnit\":\"\",\"activeTabKey\":\"2\",\"numberSuffix\":\"\",\"numberPrefix\":\"\",\"enableNumberThousandth\":false},\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"房源分\",\"is_ratio\":false,\"column_key\":7517756,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517756,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"double\",\"model_id\":129366,\"column_name\":\"房源分\",\"o_column_id\":0,\"column_code\":\"房源分\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"double\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"是否有效期内美化\",\"is_ratio\":false,\"column_key\":7517773,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517773,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"是否有效期内美化\",\"o_column_id\":0,\"column_code\":\"是否有效期内美化\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"挂牌价/万\",\"is_ratio\":false,\"column_key\":7517764,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517764,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"double\",\"model_id\":129366,\"column_name\":\"挂牌价/万\",\"o_column_id\":0,\"column_code\":\"挂牌价/万\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"double\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"建筑面积\",\"is_ratio\":false,\"column_key\":7517758,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517758,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"double\",\"model_id\":129366,\"column_name\":\"建筑面积\",\"o_column_id\":0,\"column_code\":\"建筑面积\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"double\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"居室数量\",\"is_ratio\":false,\"column_key\":7517772,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517772,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"居室数量\",\"o_column_id\":0,\"column_code\":\"居室数量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_data_format\":{\"percentDecimalCount\":0,\"dataType\":\"\",\"autoUnitFormatRule\":\"Chinese\",\"numberDecimalCount\":\"2\",\"numberCoefficient\":1,\"numberUnit\":\"\",\"activeTabKey\":\"2\",\"numberSuffix\":\"\",\"numberPrefix\":\"\",\"enableNumberThousandth\":true},\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"挂牌单价\",\"is_ratio\":false,\"column_key\":7517759,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517759,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"double\",\"model_id\":129366,\"column_name\":\"挂牌单价\",\"o_column_id\":0,\"column_code\":\"挂牌单价\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"double\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"近7日带看量\",\"is_ratio\":false,\"column_key\":7517760,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517760,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"近7日带看量\",\"o_column_id\":0,\"column_code\":\"近7日带看量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"近15日带看量\",\"is_ratio\":false,\"column_key\":7517761,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517761,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"近15日带看量\",\"o_column_id\":0,\"column_code\":\"近15日带看量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"近30日带看量\",\"is_ratio\":false,\"column_key\":7517762,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517762,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"近30日带看量\",\"o_column_id\":0,\"column_code\":\"近30日带看量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"小区近30日带看排名\",\"is_ratio\":false,\"column_key\":7517766,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517766,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"小区近30日带看排名\",\"o_column_id\":0,\"column_code\":\"小区近30日带看排名\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"总带看量\",\"is_ratio\":false,\"column_key\":7517763,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517763,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"总带看量\",\"o_column_id\":0,\"column_code\":\"总带看量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"近30日降价次数\",\"is_ratio\":false,\"column_key\":7517770,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517770,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"近30日降价次数\",\"o_column_id\":0,\"column_code\":\"近30日降价次数\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"is_visible\":false,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_data_format\":{\"percentDecimalCount\":\"2\",\"dataType\":\"\",\"autoUnitFormatRule\":\"Chinese\",\"numberDecimalCount\":0,\"numberCoefficient\":1,\"numberUnit\":\"\",\"activeTabKey\":\"3\",\"numberSuffix\":\"\",\"numberPrefix\":\"\",\"enableNumberThousandth\":true},\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"近30日降价幅度\",\"is_ratio\":false,\"column_key\":7517771,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7517771,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"double\",\"model_id\":129366,\"column_name\":\"近30日降价幅度\",\"o_column_id\":0,\"column_code\":\"近30日降价幅度\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"double\"},\"is_visible\":false,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"本月pv\",\"is_ratio\":false,\"column_key\":7518345,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7518345,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"本月pv\",\"o_column_id\":0,\"column_code\":\"本月pv\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"本月uv\",\"is_ratio\":false,\"column_key\":7518346,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7518346,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"本月uv\",\"o_column_id\":0,\"column_code\":\"本月uv\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"本月商机\",\"is_ratio\":false,\"column_key\":7518343,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7518343,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"本月商机\",\"o_column_id\":0,\"column_code\":\"本月商机\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_type\":\"measure\",\"column_sort\":\"NONE\",\"column_owner\":\"col\",\"column_config\":{\"chart\":\"line\",\"axis\":\"left\"},\"column_name\":\"本月关注量\",\"is_ratio\":false,\"column_key\":7518344,\"filtered\":false,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"column_type\":\"measure\",\"column_id\":7518344,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"本月关注量\",\"o_column_id\":0,\"column_code\":\"本月关注量\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"between\",\"values\":[]},\"agg_type\":\"NONE\"},{\"column_owner\":\"filter\",\"column_sort\":\"NONE\",\"filtered\":true,\"column_key\":\"filter__2296370\",\"column_info\":{\"o_connect_id\":0,\"column_type\":\"dimension\",\"column_id\":7517751,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"行政区\",\"o_column_id\":0,\"column_code\":\"行政区\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\",\"column_filter\":{\"names\":[\"黄浦区\",\"静安区\"],\"isDefalutExclude\":false,\"values\":[\"黄浦区\",\"静安区\"],\"count\":2,\"source\":\"list\",\"filter_mode\":\"include\"}},\"column_type\":\"measure\",\"column_filter\":{\"names\":[\"黄浦区\",\"静安区\"],\"isDefalutExclude\":false,\"values\":[\"黄浦区\",\"静安区\"],\"count\":2,\"source\":\"list\",\"filter_mode\":\"include\"},\"chart_type\":\"treeFilter\",\"tree_level\":0,\"agg_type\":\"NONE\"},{\"column_owner\":\"filter\",\"column_sort\":\"NONE\",\"filtered\":true,\"column_key\":\"filter__2296370\",\"column_info\":{\"o_connect_id\":0,\"column_type\":\"dimension\",\"column_id\":7517752,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"板块\",\"o_column_id\":0,\"column_code\":\"板块\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\",\"column_filter\":{\"names\":[\"人民广场\",\"南京东路\",\"南京西路\",\"江宁路\",\"曹家渡\",\"静安寺\",\"新天地\",\"老西门\"],\"isDefalutExclude\":false,\"values\":[\"人民广场\",\"南京东路\",\"南京西路\",\"江宁路\",\"曹家渡\",\"静安寺\",\"新天地\",\"老西门\"],\"count\":8,\"source\":\"list\",\"filter_mode\":\"include\"}},\"column_type\":\"measure\",\"column_filter\":{\"names\":[\"人民广场\",\"南京东路\",\"南京西路\",\"江宁路\",\"曹家渡\",\"静安寺\",\"新天地\",\"老西门\"],\"isDefalutExclude\":false,\"values\":[\"人民广场\",\"南京东路\",\"南京西路\",\"江宁路\",\"曹家渡\",\"静安寺\",\"新天地\",\"老西门\"],\"count\":8,\"source\":\"list\",\"filter_mode\":\"include\"},\"chart_type\":\"treeFilter\",\"tree_level\":1,\"agg_type\":\"NONE\"},{\"column_owner\":\"filter\",\"column_sort\":\"NONE\",\"filtered\":true,\"column_key\":\"filter__2296370\",\"column_info\":{\"o_connect_id\":0,\"column_type\":\"dimension\",\"column_id\":7517753,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"string\",\"model_id\":129366,\"column_name\":\"楼盘\",\"o_column_id\":0,\"column_code\":\"楼盘\",\"function\":\"\",\"source_format\":\"\",\"source_type\":\"string\",\"column_filter\":{\"names\":[],\"isDefalutExclude\":false,\"values\":[],\"count\":0,\"source\":\"list\",\"filter_mode\":\"all\"}},\"column_type\":\"measure\",\"column_filter\":{\"names\":[],\"isDefalutExclude\":false,\"values\":[],\"count\":0,\"source\":\"list\",\"filter_mode\":\"all\"},\"chart_type\":\"treeFilter\",\"tree_level\":2,\"agg_type\":\"NONE\"},{\"filtered\":true,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[],\"displayText\":\"全部\"},\"column_type\":\"dimension\",\"column_id\":7517772,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"居室数量\",\"o_column_id\":0,\"column_code\":\"居室数量\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[],\"displayText\":\"全部\"},\"column_type\":\"measure\",\"column_owner\":\"filter\",\"column_sort\":\"NONE\",\"column_config\":\"\",\"column_key\":\"filter__2296403\",\"agg_type\":\"NONE\",\"column_name\":\"filter\",\"chart_type\":\"list_filter\"}],\"is_default_name\":true,\"dynamic_params\":[],\"compute_xox\":false,\"filters\":[{\"filtered\":true,\"column_info\":{\"o_connect_id\":0,\"column_filter\":{\"filter_mode\":\"all\",\"values\":[],\"displayText\":\"全部\"},\"column_type\":\"dimension\",\"column_id\":7517772,\"expr_type\":0,\"model_source_format\":\"\",\"function_rely\":\"\",\"data_format\":\"\",\"table_id\":0,\"data_type\":\"int\",\"model_id\":129366,\"column_name\":\"居室数量\",\"o_column_id\":0,\"column_code\":\"居室数量\",\"selectedDimLevel\":0,\"function\":\"\",\"source_format\":\"\",\"source_type\":\"int\"},\"column_filter\":{\"filter_mode\":\"all\",\"values\":[],\"displayText\":\"全部\"},\"column_type\":\"measure\",\"column_owner\":\"filter\",\"column_sort\":\"NONE\",\"column_config\":\"\",\"column_key\":\"filter__2296403\",\"agg_type\":\"NONE\",\"column_name\":\"filter\",\"chart_type\":\"list_filter\"}],\"limit\":{\"page_no\":1,\"page_size\":50000},\"type_id\":5}", "chart_name": "小区挂牌房源情况", "visualize_chart_version": "", "resource_id": 129366, "table_id": 0, "history_version_id": 77, "ctime": "2024-10-18 09:34:13.0", "chart_desc": "", "select_field": 1, "creator_uc_id": 0, "mtime": "2026-07-12 19:16:42.0", "chart_type": "", "chart_id": 2295559, "char_stat": "1", "chart_source_type": 0, "chart_key": "orvh9", "is_debug": 0, "chart_style": "{\"width\":1152,\"_height\":320,\"left\":24,\"height\":656,\"jsonToStyle\":{},\"extensionStyle\":[],\"styleConfig\":{\"title\":{\"show\":true},\"indexDesc\":{\"show\":false,\"showAll\":true},\"tableNumber\":{\"show\":false},\"tableNumberName\":\"序号\",\"freezeRow\":{\"show\":true,\"freezeToNum\":\"4\"},\"style\":{\"dimStyle\":\"center\",\"meaStyle\":\"center\",\"thAutoWrap\":true,\"tdAutoWrap\":false,\"columnsWidth\":{},\"table\":{},\"tdHeight\":32,\"tdHeightAuto\":true},\"tableColumnsGroup\":[7517751,7517752,7517753,7517754,7518015,7517755,7517757,7517756,7517773,7517764,7517758,7517772,7517759,7517760,7517761,7517762,7517766,7517763,7517770,7517771,7518345,7518346,7518343,7518344],\"hideMenuButton\":true},\"top\":4424,\"zIndex\":35}", "type": "view", "project_id": 1434};

// ===== 工具 =====
  function norm(s) {
    return String(s == null ? '' : s).replace(/\s+/g, '').trim();
  }

  function escXml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colLetter(i) {
    var s = '';
    i = i + 1;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  var RANGE_SALE_PAGE = 'https://house.link.lianjia.com/search/sale/default/gdiv_mt';

  // ===== 范围盘小区名 =====
  // 在链家同源页面内直接翻页调用 range 接口，得到范围盘小区名（去重）。
  // 必须跑在 house.link.lianjia.com 同源环境里，否则 CORS 会拦截。
  async function fetchRangeCommunitiesSameOrigin() {
    var names = new Map();
    var page = 1, totalPage = 1;
    while (page <= totalPage) {
      var url = RANGE_API +
        '?currentPage=' + page +
        '&del_type=1&level=0' +
        '&sort=period1_desc_createtime_desc' +
        '&tabSort=default&vertical=gdiv_area';
      var r = await fetch(url, { credentials: 'include' });
      if (!r.ok) throw new Error('范围盘接口 HTTP ' + r.status);
      var j = await r.json();
      if (!j || !j.data || !j.data.list) {
        throw new Error('范围盘接口返回异常: ' + JSON.stringify(j || {}).slice(0, 160));
      }
      totalPage = j.data.totalPage || 1;
      (j.data.list || []).forEach(function (item) {
        var n = item && item.communityName;
        if (n) names.set(norm(n), n);
      });
      page++;
      if (page > 200) break;
    }
    return Array.from(names.values());
  }

  // 主窗：新开小窗（同源到链家），由小窗拉名单后把结果写进 localStorage 回传。
  // 返回 Promise<string[]>；超时/被拦截时 reject。
  function collectCommunitiesViaPopup() {
    return new Promise(function (resolve, reject) {
      var w = 520, h = 360;
      var left = (screen.width - w) / 2, top = (screen.height - h) / 2;
      var popup = window.open(RANGE_SALE_PAGE + '?__odin_range_collect=1', 'odin_range_collect',
        'width=' + w + ',height=' + h + ',left=' + left + ',top=' + top);
      if (!popup) {
        reject(new Error('弹出窗口被拦截，请允许本网站弹窗后重试'));
        return;
      }

      // 跨域窗口分享 localStorage 无效，用小窗把结果写进 URL hash 或 postMessage：
      // 小窗直接 postMessage 回 opener（跨源可用，但 opener 子域限制：目标来源是 odin.ke.com）。
      var done = false;
      function finish(ok, payload) {
        if (done) return;
        done = true;
        clearInterval(timer);
        window.removeEventListener('message', onMsg);
        try { if (!popup.closed) popup.close(); } catch (e) {}
        if (ok) resolve(payload); else reject(new Error(payload));
      }

      function onMsg(ev) {
        // 只接受来自链家小窗的消息，带 magic 标记
        if (!ev || !ev.data || ev.data.__odinRangeRelay !== true) return;
        if (ev.data.error) return finish(false, ev.data.error);
        if (Array.isArray(ev.data.names)) return finish(true, ev.data.names);
      }
      window.addEventListener('message', onMsg);

      var started = Date.now();
      var timer = setInterval(function () {
        if (done) return;
        if (Date.now() - started > 60000) {
          finish(false, '等待范围盘名单超时（60 秒）');
          return;
        }
        if (popup.closed) {
          finish(false, '小窗已关闭，未拿到名单（可能登录失效或请求被拦截）');
        }
      }, 500);
    });
  }

  function loadCommunities() {
    try {
      var raw = localStorage.getItem(LS_KEY);
      if (!raw) return null;
      var o = JSON.parse(raw);
      if (Array.isArray(o)) return o;
      if (o && Array.isArray(o.names)) return o.names;
      return null;
    } catch (e) { return null; }
  }
  function saveCommunities(names) {
    try { localStorage.setItem(LS_KEY, JSON.stringify({ names: names, ts: Date.now() })); } catch (e) {}
  }

  // ===== 奥丁取数 =====
  function mkListFilter(names) {
    return {
      names: names, isDefalutExclude: false, values: names,
      count: names.length, source: 'list',
      filter_mode: names.length ? 'include' : 'all'
    };
  }
  function applyFilter(col, names) {
    var f = mkListFilter(names);
    col.column_filter = f;
    if (col.column_info) col.column_info.column_filter = f;
  }

  // 读取「小区挂牌房源情况」表。estates 为空数组时不改楼盘筛选（全量）。
  async function fetchOdinListings(estates) {
    var body = JSON.parse(JSON.stringify(REQ_TEMPLATE));
    var cd = JSON.parse(body.chart_data);

    // treeFilter 列：tree_level 0=行政区 1=板块 2=楼盘
    var byLevel = {};
    (cd.columns || []).forEach(function (c) {
      if (c && c.chart_type === 'treeFilter' && c.tree_level != null) byLevel[c.tree_level] = c;
    });

    // 开头两个筛选器（行政区/板块）保持默认，不修改；
    // 只把“楼盘”筛选器按列表里的楼盘名注入。
    // 若用户填的楼盘可能落在默认行政区/板块之外（如德州三村在浦东），
    // 这里不再用默认行政区/板块限制，把行政区/板块改成 all 才能查到它。
    if (byLevel[2]) applyFilter(byLevel[2], estates || []);
    if (estates && estates.length) {
      [0, 1].forEach(function (lvl) {
        var c = byLevel[lvl];
        if (c) {
          var f = { names: [], isDefalutExclude: false, values: [], count: 0, source: 'list', filter_mode: 'all' };
          c.column_filter = f;
          if (c.column_info) c.column_info.column_filter = f;
        }
      });
    }

    cd.limit = { page_no: 1, page_size: 50000 };
    body.chart_data = JSON.stringify(cd);

    var r = await fetch(location.origin + API_PATH, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
      credentials: 'include'
    });
    var j = await r.json();

    // 兼容两种返回结构：
    // 1) data.result.data.list（常规）
    // 2) data.queryDetail.result.data.list（部分查询/筛选条件返回异步查询详情）
    var dataObj = (j && j.data) || {};
    var resultObj = dataObj.result;
    if (!resultObj && dataObj.queryDetail && dataObj.queryDetail.result) {
      resultObj = dataObj.queryDetail.result;
    }
    var list = resultObj && resultObj.data && resultObj.data.list;
    if (!list) {
      var msg = (j && (j.msg || j.message)) || '';
      throw new Error('奥丁接口返回异常' + (msg ? '：' + msg : '') + ' ' + JSON.stringify(j || {}).slice(0, 240));
    }
    var mapping = dataObj.mapping || (resultObj.data && resultObj.data.mapping) || {};
    return { rows: list, mapping: mapping };
  }

  // ===== 列映射 / 行解析 =====
  // mapping 的值可能是字符串列名，也可能是 {column_name} 对象
  function resolveColumnMap(mapping) {
    var out = {};
    Object.keys(mapping || {}).forEach(function (k) {
      var v = mapping[k];
      if (typeof v === 'string') out[k] = v;
      else if (v && typeof v === 'object' && v.column_name) out[k] = v.column_name;
      else if (v && typeof v === 'object' && v.name) out[k] = v.name;
    });
    return out;
  }

  // 行可能是数组或 {column_N: 值} 字典
  function rowToObject(row, colMap) {
    var obj = {};
    if (Array.isArray(row)) {
      row.forEach(function (v, i) {
        var nm = colMap['column_' + i];
        if (nm) obj[nm] = v;
      });
    } else if (row && typeof row === 'object') {
      Object.keys(row).forEach(function (k) {
        var nm = colMap[k];
        if (nm) obj[nm] = row[k];
      });
    }
    return obj;
  }

  // ===== 输出列 =====
  var EXPORT_COLUMNS = [
    '楼盘', '房源编号', '房源分', '挂牌价/万',
    '建筑面积', '居室数量', '本月商机', '总带看量',
    '本月关注量', '本月pv', '本月uv'
  ];

  // 用范围盘小区名核对并排序，只取本月商机前 N 名
  var TOP_N = 50;
  function buildExportRows(rowsObj, estates) {
    var estSet = null;
    if (estates && estates.length) {
      estSet = {};
      estates.forEach(function (n) { estSet[norm(n)] = 1; });
    }
    var filtered = estSet ? rowsObj.filter(function (r) {
      return !!estSet[norm(r['楼盘'])];
    }) : rowsObj;

    filtered.sort(function (a, b) {
      var av = a['本月商机'] == null ? -1 : Number(a['本月商机']);
      var bv = b['本月商机'] == null ? -1 : Number(b['本月商机']);
      return bv - av;
    });
    return filtered.slice(0, TOP_N);
  }

  
  // ===== 极简 xlsx 生成（STORE zip + inlineStr，全部居中，含条件色阶） =====
  function makeZip(files) {
    var enc = new TextEncoder();
    var entries = [];
    var offset = 0;
    var CRC_TABLE = null;
    function crc32(buf) {
      if (!CRC_TABLE) {
        CRC_TABLE = new Uint32Array(256);
        for (var i = 0; i < 256; i++) {
          var c = i;
          for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
          CRC_TABLE[i] = c;
        }
      }
      var crc = 0xFFFFFFFF;
      for (var j = 0; j < buf.length; j++) crc = (crc >>> 8) ^ CRC_TABLE[(crc ^ buf[j]) & 0xFF];
      return (crc ^ 0xFFFFFFFF) >>> 0;
    }
    function u16(n) { return [n & 255, (n >>> 8) & 255]; }
    function u32(n) { return [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]; }
    function bytesOf(arr) { var b = new Uint8Array(arr.length); b.set(arr, 0); return b; }

    var parts = [];
    Object.keys(files).forEach(function (name) {
      var data = enc.encode(files[name]);
      var nameBytes = enc.encode(name);
      var crc = crc32(data);
      var local = bytesOf(u32(0x04034b50).concat(u16(20), u16(0), u16(0), u16(0), u16(0),
        u32(crc), u32(data.length), u32(data.length), u16(nameBytes.length), u16(0)));
      entries.push({ name: nameBytes, crc: crc, size: data.length, offset: offset });
      parts.push(local, nameBytes, data);
      offset += local.length + nameBytes.length + data.length;
    });

    var centralOffset = offset;
    var central = [];
    entries.forEach(function (e) {
      var header = bytesOf(u32(0x02014b50).concat(u16(20), u16(20), u16(0), u16(0), u16(0), u16(0),
        u32(e.crc), u32(e.size), u32(e.size), u16(e.name.length), u16(0), u16(0), u16(0), u16(0),
        u32(0), u32(e.offset)));
      central.push(header, e.name);
    });
    var centralSize = 0;
    central.forEach(function (p) { centralSize += p.length; });
    central.push(bytesOf(u32(0x06054b50).concat(u16(0), u16(0), u16(entries.length), u16(entries.length),
      u32(centralSize), u32(centralOffset), u16(0))));

    var all = parts.concat(central);
    var total = 0;
    all.forEach(function (p) { total += p.length; });
    var out = new Uint8Array(total);
    var pos = 0;
    all.forEach(function (p) { out.set(p, pos); pos += p.length; });
    return out;
  }

  // 各导出列使用的单元格样式索引（见 styles cellXfs）
  // 注意：样式 0 在 Excel/WPS 中被视为默认样式，即使写了 alignment 也可能不生效，
  // 所以所有单元格都用 >=1 的样式；0 留空作默认。
  var STYLE_CENTER = 1;   // 普通居中
  var STYLE_HEADER = 2;   // 表头加粗居中
  var STYLE_INDEX = {
    '房源编号': 3,   // 0 位小数
    '房源分': 4,     // 3 位小数
    '挂牌价/万': 5,  // 0.00"万"
    '建筑面积': 6    // 0.00"㎡"
  };

  // 计算每列最合适的显示宽度（中文字符按 2 个宽度计，附加数字格式后缀）
  function displayWidth(name, val) {
    if (val === null || val === undefined || val === '') return 0;
    var text;
    if (name === '房源编号') {
      text = String(Math.round(Number(val)));
    } else if (name === '房源分') {
      text = Number(val).toFixed(3);
    } else if (name === '挂牌价/万') {
      text = Number(val).toFixed(2) + '万';
    } else if (name === '建筑面积') {
      text = Number(val).toFixed(2) + '㎡';
    } else {
      text = String(val);
    }
    var w = 0;
    for (var i = 0; i < text.length; i++) {
      var code = text.charCodeAt(i);
      w += (code > 127 ? 2 : 1);
    }
    return w;
  }

  function calcColumnWidths(rows) {
    return EXPORT_COLUMNS.map(function (name) {
      var maxW = 0;
      for (var i = 0; i < name.length; i++) {
        maxW += (name.charCodeAt(i) > 127 ? 2 : 1);
      }
      for (var r = 0; r < rows.length; r++) {
        var w = displayWidth(name, rows[r][name]);
        if (w > maxW) maxW = w;
      }
      // 留 2 个字符边距，最短 8 最长 28
      var width = Math.min(Math.max(maxW + 2, 8), 28);
      return width;
    });
  }

  function toXlsx(rows) {
    var totalRows = rows.length + 1;
    var rowsXml = '';

    rowsXml += '<row r="1">';
    EXPORT_COLUMNS.forEach(function (name, ci) {
      rowsXml += '<c r="' + colLetter(ci) + '1" t="inlineStr" s="' + STYLE_HEADER + '"><is><t>' + escXml(name) + '</t></is></c>';
    });
    rowsXml += '</row>';

    rows.forEach(function (r, ri) {
      var rn = ri + 2;
      rowsXml += '<row r="' + rn + '">';
      EXPORT_COLUMNS.forEach(function (name, ci) {
        var val = r[name];
        var ref = colLetter(ci) + rn;
        var style = STYLE_INDEX[name] != null ? STYLE_INDEX[name] : STYLE_CENTER;
        if (val === null || val === undefined || val === '') {
          rowsXml += '<c r="' + ref + '" s="' + style + '"/>';
        } else if (typeof val === 'number' && isFinite(val)) {
          rowsXml += '<c r="' + ref + '" s="' + style + '"><v>' + val + '</v></c>';
        } else {
          var num = Number(val);
          if (String(val).trim() !== '' && isFinite(num) && /^-?\d+(\.\d+)?$/.test(String(val).trim())) {
            rowsXml += '<c r="' + ref + '" s="' + style + '"><v>' + num + '</v></c>';
          } else {
            rowsXml += '<c r="' + ref + '" t="inlineStr" s="' + style + '"><is><t>' + escXml(val) + '</t></is></c>';
          }
        }
      });
      rowsXml += '</row>';
    });

    var bizCol = colLetter(EXPORT_COLUMNS.indexOf('本月商机'));
    var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' +
      '<cols>' + calcColumnWidths(rows).map(function (width, i) {
        return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + width + '" customWidth="1" style="0"/>';
      }).join('') + '</cols>' +
      '<sheetData>' + rowsXml + '</sheetData>' +
      '<conditionalFormatting sqref="' + bizCol + '2:' + bizCol + totalRows + '">' +
      '<cfRule type="colorScale" priority="1">' +
      '<colorScale>' +
      '<cfvo type="min"/><cfvo type="max"/>' +
      '<color rgb="FFFFFFFF"/><color rgb="FF63C384"/>' +
      '</colorScale>' +
      '</cfRule>' +
      '</conditionalFormatting>' +
      '</worksheet>';

    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="3">' +
      '<numFmt numFmtId="164" formatCode="0.00&quot;万&quot;"/>' +
      '<numFmt numFmtId="165" formatCode="0.00&quot;㎡&quot;"/>' +
      '<numFmt numFmtId="166" formatCode="0.000"/>' +
      '</numFmts>' +
      '<fonts count="2">' +
      '<font><sz val="11"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="11"/><name val="Calibri"/></font>' +
      '</fonts>' +
      '<fills count="2">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '</fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '<cellXfs count="7">' +
      // 0 保留为默认样式（Excel/WPS 对 s=0 可能忽略自定义对齐）
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      // 1 普通居中：楼盘/居室数量/本月商机等
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      // 2 表头加粗居中
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyFont="1"><alignment horizontal="center" vertical="center"/></xf>' +
      // 3 房源编号 0 位小数
      '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="center" vertical="center"/></xf>' +
      // 4 房源分 3 位小数
      '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="center" vertical="center"/></xf>' +
      // 5 挂牌价：0.00"万"
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="center" vertical="center"/></xf>' +
      // 6 建筑面积：0.00"㎡"
      '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '</cellXfs>' +
      '</styleSheet>';

    var workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="小区挂牌房源情况" sheetId="1" r:id="rId1"/></sheets>' +
      '</workbook>';

    var wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    var contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>';

    return makeZip({
      '[Content_Types].xml': contentTypes,
      '_rels/.rels': rootRels,
      'xl/workbook.xml': workbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/worksheets/sheet1.xml': sheet,
      'xl/styles.xml': styles
    });
  }

  function downloadBlob(bytes, filename) {
    var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = filename; a.rel = 'noopener';
    document.body.appendChild(a); a.click();
    setTimeout(function () { a.remove(); URL.revokeObjectURL(url); }, 8000);
  }

// ===== 小窗端摘取（在 house.link.lianjia.com 同源执行） =====
  function isCollectorMode() {
    try { return /(?:^|[?&])__odin_range_collect=1(?:&|$)/.test(location.search); } catch (e) { return false; }
  }

  function buildCollectorUi() {
    if (document.getElementById(UI_ID + '-collector')) return;
    var st = document.createElement('style');
    st.textContent = '' +
      '#' + UI_ID + '-collector{position:fixed;left:50%;top:50%;transform:translate(-50%,-50%);z-index:2147483000;' +
      'width:380px;background:#fff;border:1px solid #dcdfe6;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.16);' +
      'font:13px/1.6 -apple-system,Segoe UI,Microsoft YaHei,sans-serif;color:#303133;padding:16px;}' +
      '#' + UI_ID + '-collector h4{margin:0 0 8px;font-size:14px;color:#1f2d3d;}' +
      '#' + UI_ID + '-collector .stat{color:#909399;font-size:12px;word-break:break-all;}' +
      '#' + UI_ID + '-collector .stat.err{color:#e35d5d;}' +
      '#' + UI_ID + '-collector .stat.ok{color:#2f9e67;}';
    document.head.appendChild(st);

    var box = document.createElement('div');
    box.id = UI_ID + '-collector';
    box.innerHTML = '<h4>正在获取范围盘小区名单…</h4>' +
      '<div class="stat" id="' + UI_ID + '-collector-stat">请稍候，拉取完成后会自动关闭此窗口</div>';
    document.body.appendChild(box);
  }

  async function runCollector() {
    buildCollectorUi();
    var stat = document.getElementById(UI_ID + '-collector-stat');
    try {
      stat.textContent = '正在翻页拉取范围盘名单…';
      var names = await fetchRangeCommunitiesSameOrigin();
      try {
        if (window.opener) window.opener.postMessage({ __odinRangeRelay: true, names: names }, 'https://odin.ke.com');
      } catch (e) {}
      stat.className = 'stat ok';
      stat.textContent = '已拿到 ' + names.length + ' 个范围盘小区，已返回主页面';
      // 主窗收到消息后会关闭本窗；兜底延时自关
      setTimeout(function () { try { window.close(); } catch (e) {} }, 8000);
    } catch (e) {
      stat.className = 'stat err';
      stat.textContent = '拉取失败：' + (e && e.message ? e.message : e);
      try {
        if (window.opener) window.opener.postMessage({ __odinRangeRelay: true, error: '拉取失败：' + (e && e.message ? e.message : e) }, 'https://odin.ke.com');
      } catch (ee) {}
    }
  }

  function startCollectorMode() {
    // 延迟到页面加载完再执行
    var go = function () { setTimeout(runCollector, 1200); };
    if (document.readyState === 'complete' || document.readyState === 'interactive') go();
    else document.addEventListener('DOMContentLoaded', go);
  }
// ===== 界面 =====
  var UI_ID = 'odin-range-export-ui';

  function uiCss() {
    return '' +
      '#' + UI_ID + '{position:fixed;right:20px;bottom:120px;z-index:2147483000;width:300px;' +
      'background:#fff;border:1px solid #dcdfe6;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.16);' +
      'font:13px/1.6 -apple-system,Segoe UI,Microsoft YaHei,sans-serif;color:#303133;padding:12px 14px;}' +
      '#' + UI_ID + ' h3{margin:0 0 8px;font-size:14px;color:#1f2d3d;display:flex;justify-content:space-between;align-items:center;}' +
      '#' + UI_ID + ' .row{display:flex;gap:6px;margin-top:8px;}' +
      '#' + UI_ID + ' button{flex:1;cursor:pointer;border:1px solid #c6e2ff;background:#ecf5ff;color:#1d6fd6;' +
      'border-radius:6px;padding:6px 8px;font-size:12px;}' +
      '#' + UI_ID + ' button.primary{background:#409eff;border-color:#409eff;color:#fff;}' +
      '#' + UI_ID + ' button:disabled{opacity:.5;cursor:not-allowed;}' +
      '#' + UI_ID + ' .hint{color:#909399;font-size:12px;margin-top:6px;word-break:break-all;}' +
      '#' + UI_ID + ' textarea{width:100%;box-sizing:border-box;height:96px;margin-top:6px;border:1px solid #dcdfe6;' +
      'border-radius:6px;padding:6px;font-size:12px;resize:vertical;}' +
      '#' + UI_ID + ' .inline{display:flex;align-items:center;gap:6px;margin-top:8px;font-size:12px;color:#606266;}' +
      '#' + UI_ID + ' .inline input{flex:1;min-width:0;border:1px solid #dcdfe6;border-radius:6px;padding:4px 6px;font-size:12px;}' +
      '#' + UI_ID + ' .ok{color:#2f9e67;}' + '#' + UI_ID + ' .err{color:#e35d5d;}';
  }

  function buildUi() {
    if (document.getElementById(UI_ID)) return document.getElementById(UI_ID);
    if (!document.getElementById(UI_ID + '-style')) {
      var st = document.createElement('style');
      st.id = UI_ID + '-style';
      st.textContent = uiCss();
      (document.head || document.documentElement).appendChild(st);
    }

    var names = loadCommunities() || [];
    var box = document.createElement('div');
    box.id = UI_ID;
    box.innerHTML = '' +
      '<h3>范围盘小区挂牌导出 <span id="' + UI_ID + '-close" style="cursor:pointer;color:#909399">×</span></h3>' +
      '<div class="hint" id="' + UI_ID + '-count">楼盘名单：' + names.length + ' 个</div>' +
      '<textarea id="' + UI_ID + '-names" placeholder="楼盘名，每行一个；留空=不按楼盘筛选。可手动加任意小区，如：德州三村"></textarea>' +
      '<div class="row">' +
      '  <button id="' + UI_ID + '-refresh">刷新范围盘名单</button>' +
      '  <button id="' + UI_ID + '-save">保存名单</button>' +
      '</div>' +
      '<div class="row">' +
      '  <button id="' + UI_ID + '-txt">导出名单 TXT</button>' +
      '</div>' +
      '<div class="row">' +
      '  <button class="primary" id="' + UI_ID + '-run">导出 Excel</button>' +
      '</div>' +
      '<div class="hint" id="' + UI_ID + '-status">就绪</div>';

    document.body.appendChild(box);

    var ta = box.querySelector('#' + UI_ID + '-names');
    var status = box.querySelector('#' + UI_ID + '-status');
    var countEl = box.querySelector('#' + UI_ID + '-count');
    ta.value = names.join('\n');

    box.querySelector('#' + UI_ID + '-close').onclick = function () { box.remove(); };

    box.querySelector('#' + UI_ID + '-save').onclick = function () {
      var arr = ta.value.split(/\r?\n/).map(function (x) { return x.trim(); }).filter(Boolean);
      saveCommunities(arr);
      countEl.textContent = '楼盘名单：' + arr.length + ' 个';
      status.className = 'hint ok';
      status.textContent = '名单已保存到本机浏览器';
    };

    box.querySelector('#' + UI_ID + '-refresh').onclick = async function () {
      var btn = this;
      btn.disabled = true;
      status.className = 'hint';
      status.textContent = '正在打开范围盘小窗…';
      try {
        var arr = await collectCommunitiesViaPopup();
        if (!arr || !arr.length) throw new Error('未拿到任何小区名，请确认已登录链家后重试');
        // 清空列表框后回填本次范围盘名单（不累积、不重叠）
        ta.value = '';
        ta.value = arr.join('\n');
        saveCommunities(arr);
        countEl.textContent = '楼盘名单：' + arr.length + ' 个';
        status.className = 'hint ok';
        status.textContent = '已刷新范围盘名单（' + arr.length + ' 个）';
      } catch (e) {
        status.className = 'hint err';
        status.textContent = '刷新失败：' + (e && e.message ? e.message : e);
      } finally {
        btn.disabled = false;
      }
    };

    box.querySelector('#' + UI_ID + '-txt').onclick = function () {
      var arr = ta.value.split(/\r?\n/).map(function (x) { return x.trim(); }).filter(Boolean);
      if (!arr.length) {
        status.className = 'hint err';
        status.textContent = '名单为空，无法导出 TXT';
        return;
      }
      var txt = arr.join('\r\n');
      var blob = new Blob([txt], { type: 'text/plain;charset=utf-8' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = '范围盘小区名单.txt'; a.rel = 'noopener';
      document.body.appendChild(a); a.click();
      setTimeout(function () { a.remove(); URL.revokeObjectURL(url); }, 8000);
      status.className = 'hint ok';
      status.textContent = '已导出名单 TXT（' + arr.length + ' 个小区）';
    };

    box.querySelector('#' + UI_ID + '-run').onclick = async function () {
      var btn = this;
      btn.disabled = true;
      status.className = 'hint';
      status.textContent = '正在取数…';
      try {
        var arr = ta.value.split(/\r?\n/).map(function (x) { return x.trim(); }).filter(Boolean);
        var res = await fetchOdinListings(arr.length ? arr : []);
        var colMap = resolveColumnMap(res.mapping);
        var rowsObj = res.rows.map(function (r) { return rowToObject(r, colMap); });
        var outRows = buildExportRows(rowsObj, arr.length ? arr : null);

        var bytes = toXlsx(outRows);
        var d = new Date();
        var stamp = d.getFullYear() + ('0' + (d.getMonth() + 1)).slice(-2) + ('0' + d.getDate()).slice(-2);
        downloadBlob(bytes, '小区挂牌房源情况_' + stamp + '.xlsx');

        status.className = 'hint ok';
        status.textContent = '已导出 ' + outRows.length + ' 行' +
          (arr.length ? '（按列表 ' + arr.length + ' 个楼盘筛选，' : '（全量，') + '本月商机前 ' + TOP_N + ' 名）';
      } catch (e) {
        status.className = 'hint err';
        status.textContent = '导出失败：' + (e && e.message ? e.message : e);
      } finally {
        btn.disabled = false;
      }
    };

    return box;
  }

  // ===== 入口分发 =====
  // 判断当前地址是否就是写死的目标完整地址（忽略 #hash 和末尾斜杠）
  function isTargetPage() {
    var href = String(location.href || '').split('#')[0];
    var target = TARGET_URL;
    if (href === target) return true;
    // 容忍 pathname 末尾多一个斜杠的写法
    if (href === target.replace('/report/detail?', '/report/detail/?') ) return true;
    return false;
  }

  // 链家同源页（小窗采集器模式）：只跑 collector；
  // 奥丁看板页：仅在目标完整地址渲染主面板，其他页面不显示。
  if (isCollectorMode()) {
    startCollectorMode();
  } else if (location.host === ODIN_HOST && isTargetPage()) {
    setTimeout(buildUi, 1500);
    // 单页切换地址时同步隐藏/显示面板
    var lastMatch = true;
    setInterval(function () {
      var match = isTargetPage();
      if (match === lastMatch) return;
      lastMatch = match;
      if (match) {
        setTimeout(buildUi, 300);
      } else {
        var el = document.getElementById(UI_ID);
        if (el) el.remove();
      }
    }, 800);
  }
})();
