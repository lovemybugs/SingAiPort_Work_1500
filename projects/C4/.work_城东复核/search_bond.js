/**
 * 防抖处理
 * @param {时间} delay 
 * @returns 
 */
function debounce(delay) {
  var time = null;
  var date = delay ? delay : 250
  return function (fun) {
    if (time !== null) clearTimeout(time);
    time = window.setTimeout(function () {
      fun.call(this);
    }, date);
  };
};

/**
 * 无债券代码、债券简称时，或债券代码为0000时，展示为-；
 * @param {*} res 需要处理的结果值
 * @returns 
 */
function dealResults(res) {
  if (!isNull(res) || res == '0000' || res == '--') {
    return '-';
  } else {
    return res;
  }
}

$(".companyNum").parent().hide();
$(".bulletinNum").css({ 'margin-right': '0px' });
$(".left_sideMenu").css({ 'margin-bottom': '0px', 'padding-bottom': '40px' });
$(".toggleMenu").css({ 'margin-bottom': '0px' });
$(".announceTypeList").css({ 'max-height': '255px' });
var bookentryData = {
  optionValue: 1,
  bondType: "NATIONAL_BOND_BULLETIN",
  jsonUrl: '/disclosure/bond/bookentry/announcement/json/bond_bulletin_publish_order.json',//国债公告静态json
};
var localData = {
  optionValue: 8,
  bondType: "LOCAL_GOVERNMENT_BOND_BULLETIN",
  jsonUrl: '/disclosure/bond/local/announcement/json/bond_bulletin_publish_order.json',//地方政府债券公告静态json
};
var commonData = {
  optionValue: 2,
  bondType: "FINANCIAL_BOND_BULLETIN",
  jsonUrl: '/disclosure/bond/common/announcement/json/bond_bulletin_publish_order.json',//金融债公告静态json
};
var pubcompanyData = {
  optionValue: 7,
  bondType: "CORPORATE_BOND_BULLETIN,COMPANY_BOND_BULLETIN",
  jsonUrl: '/disclosure/bond/announcement/company/json/bond_bulletin_publish_order.json',//公开发行公司（企业）债券公告静态json
};
var exchangeableData = {
  optionValue: 3,
  bondType: "EXCHANGEABLE_COMPANY_BOND_BULLETIN",
  jsonUrl: '/disclosure/bond/exchangeable/announcement/json/bond_bulletin_publish_order.json',//可交换公司债券公告静态json
};
var convertibleData = {
  optionValue: 0,
  bondType: "CONVERTIBLE_BOND_BULLETIN",
  jsonUrl: '/js/common/detachableConvertibleBulletin/convertiblebulletin_new.js',//可转换公司债券公告静态js
};

var interfaceUrlMost = sseQueryURL + "commonSoaQuery.do?jsonCallBack=?";//除可转换公司债券
var interfaceUrlFew = sseQueryURL + "infodisplay/queryBulletinKzzTipsNew.do?jsonCallBack=?";//可转换公司债券
var interfaceParamFew = {
  //公告列表参数
  isPagination: true,
  "pageHelp.pageSize": 25,
  "pageHelp.cacheSize": 1,
  beginDate: "", //开始日期
  endDate: "", //结束日期
  companyCode: "", //证券代码
  title: "", //关键字
}
/**
* 公告-public
*/
var LatestAnnouncement = {
  publishDataPage: [
    {
      "announceTypeId": 1,
      "announceTypeName": "发行公告",
      "announceTypeCode": "1101"
    },
    {
      "announceTypeId": 2,
      "announceTypeName": "上市公告",
      "announceTypeCode": "1102"
    },
    {
      "announceTypeId": 3,
      "announceTypeName": "年度报告",
      "announceTypeCode": "1201"
    },
    {
      "announceTypeId": 4,
      "announceTypeName": "中期报告",
      "announceTypeCode": "1202"
    },
    {
      "announceTypeId": 5,
      "announceTypeName": "付息公告",
      "announceTypeCode": "1301"
    },
    {
      "announceTypeId": 6,
      "announceTypeName": "本息兑付摘牌公告",
      "announceTypeCode": "1302"
    },
    {
      "announceTypeId": 7,
      "announceTypeName": "分期偿还公告",
      "announceTypeCode": "1303"
    },
    {
      "announceTypeId": 8,
      "announceTypeName": "停牌公告",
      "announceTypeCode": "1304"
    },
    {
      "announceTypeId": 9,
      "announceTypeName": "利率调整公告",
      "announceTypeCode": "1305"
    },
    {
      "announceTypeId": 10,
      "announceTypeName": "其他公告",
      "announceTypeCode": "1306"
    },
    {
      "announceTypeId": 11,
      "announceTypeName": "回售公告",
      "announceTypeCode": "1401"
    },
    {
      "announceTypeId": 12,
      "announceTypeName": "ABS兑付公告",
      "announceTypeCode": "1501"
    },
    {
      "announceTypeId": 13,
      "announceTypeName": "ABS挂牌公告",
      "announceTypeCode": "1502"
    },
    {
      "announceTypeId": 14,
      "announceTypeName": "ABS定期报告",
      "announceTypeCode": "1503"
    },
    {
      "announceTypeId": 15,
      "announceTypeName": "ABS临时报告",
      "announceTypeCode": "1504"
    },
    {
      "announceTypeId": 16,
      "announceTypeName": "评级公告",
      "announceTypeCode": "1601"
    },
    {
      "announceTypeId": 17,
      "announceTypeName": "发行文件",
      "announceTypeCode": "1105"
    },
    {
      "announceTypeId": 18,
      "announceTypeName": "发行结果",
      "announceTypeCode": "1103"
    },
    {
      "announceTypeId": 19,
      "announceTypeName": "制度文件",
      "announceTypeCode": "1602"
    },
    {
      "announceTypeId": 20,
      "announceTypeName": "承销团管理",
      "announceTypeCode": "1603"
    },
    {
      "announceTypeId": 21,
      "announceTypeName": "发行前披露",
      "announceTypeCode": "1104"
    }
    
  ],//所有公告分类
  js_laydateSearch_state: true,//日期控件的状态 true默认查询三个月 否则按日期查询
  is_JSONSearch: true,//当前是否是json数据查询还是接口查询，true是json数据查询，false是接口查询
  defaultDate:'',//默认JSON时间范围
  toBoolean: true, //是否调用接口
  domcLass: '',//页面对应的dom节点
  pageData: {},//页面对应的数据
  todayStr: get_systemDate_global(), //当前日期
  newDateTime: get_systemDate_global().replace("-", "年").replace("-", "月") + "日 - " + get_systemDate_global().split(' ')[0].replace("-", "年").replace("-", "月") + "日",
  preTime: "", //暂存调用接口后的时间范围
  announceUrl: sseQueryURL + "commonSoaQuery.do?jsonCallBack=?", //公告列表url
  announceParam: { //公告列表参数	
    "isPagination": true,
    "pageHelp.pageSize": 25,
    "pageHelp.cacheSize": 1,
    "type": "inParams", //默认全部
    "sqlId": "BS_ZQ_GGLL",
    "sseDate": "", //开始日期
    "sseDateEnd": "", //结束日期
    "securityCode": "", //证券代码	
    "title": "", //关键字
    "orgBulletinType": "", //公告类型
    "bondType": "NATIONAL_BOND_BULLETIN",
    'order': "sseDate|desc,securityCode|asc,bulletinId|asc",
  },
  flag_param: false, //公告参数是否变化
  selectTypeNum: 0, //默认市场类型：全部
  announceFileUrl: "/xhtml/disclosure/bond/announcement/json/", //静态数据url
  announceCodeParam: {
    "sortType": 1 //静态数据代码排序
  },
  announceTypeUrl: "bond_type.json", //公告类型json文件
  init: function () {
    this.resetDom()
    LatestAnnouncement.getTypeList();
    LatestAnnouncement.loadEvents();
    LatestAnnouncement.getCodeSort();
  },

  resetDom: function () {
    $('.left_menuOption').css("height", "auto");
  },

  //默认方法及点击事件
  loadEvents: function () {
    //栏目标题
    $(".js_announceTitle").html($(".js_page-title").text());
    //加载日历插件
    laydate({
      elem: ".js_laydateSearch",
      theme: '#b50005',
      format: 'yyyy/MM/dd',
      range: true,
      trigger: 'click',
      btns: ['confirm'],
      done: function (value, date, endDate) {
        setTimeout(function () {
          LatestAnnouncement.js_laydateSearch_state = false;
          LatestAnnouncement.setAnnounceParam();
        }, 500);
        $("#layui-laydate1").on("click", '.laydate-btns-confirm', function (e) {
          LatestAnnouncement.is_JSONSearch = false;
        });
      },
    })
    //关键字输入框限制字符
    $(".js_keyWords .sse_input").attr("maxlength", "15");
    //mobile添加展开btn
    $(".search_inputCol").show();

    //点击关键字搜索
    $(".search_btn").on("click", function (e) {
      e.stopPropagation();
      LatestAnnouncement.flag_param = true;
      if ($(".js_code input").val() == "") {
        $('.filter-code').remove();
        if (!IsDayLimit(LatestAnnouncement.announceParam.sseDate,LatestAnnouncement.announceParam.sseDateEnd,0,3,0)) {
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, -3, 0); //日期范围默认截止时间往前推3个月
          if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
            var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
            $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
            $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
            $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          }
        }
        if ($(".js_keyWords input").val() == "" && $(".announceDiv .iconcirclecheckfull").length == 0) {
          $(".select_reset").trigger("click");
          return;
        }
      }
      LatestAnnouncement.setAnnounceParam();
    });

    //enter关键字
    $(".js_keyWords input").on(bind_name, function (e) {
      var keyCode = e.keyCode || e.which || e.charCode;
      if (keyCode == 13) {
        LatestAnnouncement.flag_param = true;
        LatestAnnouncement.setAnnounceParam();
      }
    });
    //证券代码拼接
    $(".js_code").append('<div class="errorMessage"></div>');
    $("#js_autocomplete").on('click', 'li', function() {
      $(".js_code input").val("");
      $(".js_code input").val($(this).text().match(/\[(\d{6})\]/)[1]);
      LatestAnnouncement.announceParam.securityCode = $(".js_code input").val();
    });
    //enter证券代码
    $(".js_code input").on(bind_name, function (e) {
      var keyCode = e.keyCode || e.which || e.charCode;
      if (keyCode == 13) {
        LatestAnnouncement.flag_param = true;
        LatestAnnouncement.setAnnounceParam();
      }
    });
    //公告类型选择
    $('.announceTypeList').on('click', '.big-type-title', function (e) {
      e.stopPropagation();
      LatestAnnouncement.flag_param = true;
      var hasDel = false;
      var hasActive = $(this).hasClass("big-active");
      if (hasActive) {
        if ($(this).parents(".announceDiv").find(".iconcirclecheckfull").hasClass("isDel")) {
          hasDel = true;
        }
        $(this).parents(".announceDiv").find(".iconcirclecheckfull").removeClass("iconcirclecheckfull").addClass("iconcircle");
        $(this).removeClass("big-active");
        $(this).next().find("li").removeClass("big-active");
      } else {
        $(this).parents(".announceDiv").find(".iconcircle").removeClass("iconcircle").addClass("iconcirclecheckfull");
        $(this).addClass("big-active");
        $(this).next().find("li").addClass("big-active");
      }
      LatestAnnouncement.flag_param = true;
      LatestAnnouncement.addTypeStr(hasDel);
      LatestAnnouncement.setAnnounceParam(1); //1代表点击之后，不符合条件不能设置选中
    });
    //公告类型第二级类型
    $('.announceTypeList').on('click', '.small-type-list li', function (e) {
      e.stopPropagation();
      LatestAnnouncement.flag_param = true;
      var hasActive = $(this).hasClass("big-active");
      if (hasActive) {
        $(this).find(".iconcirclecheckfull").removeClass("iconcirclecheckfull").addClass("iconcircle");
        var firstTitle = $(this).parents(".announceDiv").find(".big-type-title");
        firstTitle.removeClass("big-active");
        firstTitle.find(".iconcirclecheckfull").removeClass("iconcirclecheckfull").addClass("iconcircle");
        $(this).removeClass("big-active");
      } else {
        $(this).find(".iconcircle").removeClass("iconcircle").addClass("iconcirclecheckfull");
        var firstUl = $(this).parents(".small-type-list");
        if (firstUl.find("li").length == firstUl.find(".iconcirclecheckfull").length) {
          $(this).parents(".announceDiv").find(".big-type-title").addClass("big-active");
          $(this).parents(".announceDiv").find(".big-type-title .iconfont").addClass("iconcirclecheckfull").removeClass("iconcircle");
        }
        $(this).addClass("big-active");
      }
      LatestAnnouncement.flag_param = true;
      LatestAnnouncement.addTypeStr();
      LatestAnnouncement.setAnnounceParam(1);
    });
    //左侧公告类型展开收起
    $(".announceShow").click(function (e) {
      e.stopPropagation();
      var has = $(".announceTypeList").hasClass("hasShow");
      if (!has) {
        $(".announceTypeList").addClass("hasShow");
        $(".announceTypeList").css({ 'max-height': 'unset' });
        $(this).html('收起全部<span class="bi-chevron-double-down type_closeUp"></span>');
      } else {
        $(".announceTypeList").removeClass("hasShow");
        $(".announceTypeList").css({ 'max-height': '255px' });
        $(this).html('展开全部<span class="bi-chevron-double-down"></span>');
      }
    });
    //左侧筛选条件手机端展开隐藏
    $(".leftShow").on("click", function (e) {
      e.stopPropagation();
      var displayCss = $(".search_inputCol").css("display");
      if (displayCss == "block") {
        $(".search_inputCol").hide();
      } else {
        $(".search_inputCol").show();
      }
    });
    //按键keyup搜索公告类型
    $(".js_typeList input").on(bind_name, function () {
      var type_value = $(this).val(); //搜索词
      LatestAnnouncement.getAnnounceType(type_value);
    });
    //删除已筛选的条件
    $(".option_span").on('click', 'i', function (e) {
      e.stopPropagation();
      var parentSpan = $(this).parent();
      //删除最后一个等同重置
      if ($(".option_span span").length == 1) {
        $(".select_reset").trigger("click");
        return;
      }
      //公告类型  多个根据name属性找到对应选项
      if (parentSpan.hasClass("filter-type")) {
        var nameOne = parentSpan.attr("name");
        $(this).parent().remove();
        $(".announceTypeList").find("[name='" + nameOne + "']").addClass("isDel").click();
      } else { // 其他条件 单个
        if (parentSpan.hasClass("filter-title")) {
          $(".js_keyWords input").val("");
        } else if (parentSpan.hasClass("filter-code")) {
          $(".js_code input").val("");
          if (!IsDayLimit(LatestAnnouncement.announceParam.sseDate,LatestAnnouncement.announceParam.sseDateEnd,0,3,0)) {
            LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
            LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, -3, 0); //日期范围默认截止时间往前推3个月
            if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
              var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
              $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
              $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
              $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
            }
          }
        }
        LatestAnnouncement.setAnnounceParam();
        $(this).parent().remove();
      }
    });
    //重置
    $(".select_reset").on('click', function (e) {
      e.stopPropagation();
      $(".announceTypeList").css({ 'max-height': '255px' });
      LatestAnnouncement.js_laydateSearch_state = true;
      LatestAnnouncement.announceNumParam = {
        //公司，公告条数参数
        sqlId: "COMMON_PL_SSGSXX_ZXGG_NUM_L",
        START_DATE: "",
        END_DATE: "",
        SECURITY_CODE: "",
        TITLE: "",
        BULLETIN_TYPE: "22",
        MAX_DATE: 1,
        type: "inParams",
      };
      //公告参数
      LatestAnnouncement.announceParam = {
        "isPagination": true,
        "pageHelp.pageSize": 25,
        "pageHelp.cacheSize": 1,
        "type": "inParams",
        "sqlId": "BS_ZQ_GGLL",
        "sseDate": "",
        "sseDateEnd": "",
        "securityCode": "",
        "title": "",
        "orgBulletinType": "",
        "bondType": "NATIONAL_BOND_BULLETIN",
        'order': "sseDate|desc,securityCode|asc,bulletinId|asc",
      };
      //清空筛选条件--左侧输入框、类型清空
      $(".js_keyWords input").val("");
      $(".js_code input").val("");
      $(".errorMessage").text("");
      LatestAnnouncement.selectTypeNum = 0;

      $(".js_typeList input").val("");
      LatestAnnouncement.getAnnounceType("");
      $(".js_laydateSearch").text("");
      $(".iconcirclecheckfull").removeClass("iconcirclecheckfull").addClass("iconcircle");
      $(".big-active").removeClass("big-active");
      $(".see_noClick").removeClass("see_noClick");
      $(".option_span").html("");

      LatestAnnouncement.flag_param = false;
      LatestAnnouncement.is_JSONSearch = true;

      if (clientWidth < 991) {
        $(".search_inputCol").show();
      }
      $(".js_laydateSpan").html(LatestAnnouncement.newDateTime);
      LatestAnnouncement.announceCodeParam = {
        "sortType": 1
      };
      LatestAnnouncement.getCodeSort(); //获取静态公告

      $(".announce_selectCon").removeClass("flex_wrap");
    });

    //点击发布时间排序获取json数据
    $(LatestAnnouncement.domcLass).on('click', '.js_time-th', function (e) {
      e.stopPropagation();
      LatestAnnouncement.getCodeSort();
    })
  },
  //获取筛选条件
  setAnnounceParam: function (clickType) {
    /**获取参数值比较是否变化--flag_param 是判定参数*/
    LatestAnnouncement.toBoolean = true; //判定是否调用接口的参数
    //关键字
    var keyVal = keywordFiltration($(".js_keyWords input").val());
    if (LatestAnnouncement.announceParam.title != keyVal) {
      LatestAnnouncement.flag_param = true;
      LatestAnnouncement.announceParam.title = keyVal;
    }

    if (LatestAnnouncement.domcLass != ".js_convertible_page") {
      //证券代码
      var codeVal = $(".js_code input").val();
      if (LatestAnnouncement.announceParam.securityCode != codeVal) {
        LatestAnnouncement.flag_param = true;
        LatestAnnouncement.announceParam.securityCode = codeVal;
      }
    }
    //日期范围
    var rangeTime = $(".js_laydateSearch").text();
    var times = rangeTime.split("-");
    var nowTime = (LatestAnnouncement.announceParam.sseDate && LatestAnnouncement.announceParam.sseDateEnd) ? LatestAnnouncement.announceParam.sseDate.trim().replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.trim().replace(/-/g, '/') : "";
    if (nowTime.trim() != rangeTime.trim()) {
      LatestAnnouncement.flag_param = true;
      if (times.length > 1) {
        LatestAnnouncement.announceParam.sseDate = times[0].trim().replace(/\//g, '-');
        LatestAnnouncement.announceParam.sseDateEnd = times[1].trim().replace(/\//g, '-');
      } else {
        LatestAnnouncement.announceParam.sseDate = "";
        LatestAnnouncement.announceParam.sseDateEnd = "";
      }
    }
    /**获取参数值比较是否变化end*/
    if (LatestAnnouncement.flag_param) {
      LatestAnnouncement.flag_param = false;

      var isSixNum = new RegExp("^[0-9]{6}$");
      if (LatestAnnouncement.announceParam.securityCode) {
        if (!isSixNum.test(LatestAnnouncement.announceParam.securityCode)) { //验证证券代码
          $(".errorMessage").text("请输入正确的证券代码");
          LatestAnnouncement.toBoolean = false;
        } else {
          $(".errorMessage").text("");
        }
      }
      var isDefaultDate = ($(".js_laydateSearch").text() == LatestAnnouncement.defaultDate);
      // 当静态 json 查询且为默认日期时，根据条件设置日期范围
      if (LatestAnnouncement.is_JSONSearch && isDefaultDate) {
        var hasSecurityCode = isSixNum.test(LatestAnnouncement.announceParam.securityCode);
        var hasKeywords = ($('.js_keyWords input').val() != '');
        var hasAnnounceType = ($(".announceDiv .iconcirclecheckfull").length > 0);
        
        // 输入证券代码时，查询 10 年
        if (hasSecurityCode) {
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, 0, -10);
        } else if (hasKeywords || hasAnnounceType) {
          // 有关键词或公告类型筛选时，默认查询 3 个月
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, -3, 0);
        }
      }
      if (LatestAnnouncement.domcLass != ".js_convertible_page") { //非可转债
        let currentDateTimeSpanText = $('.js_laydateSpan').text();
        let currentDateArray = currentDateTimeSpanText.split("-");
        if (LatestAnnouncement.announceParam.securityCode == "" && LatestAnnouncement.is_JSONSearch == false && LatestAnnouncement.js_laydateSearch_state == false && !IsDayLimit(LatestAnnouncement.announceParam.sseDate,LatestAnnouncement.announceParam.sseDateEnd,0,3,0)) {
          bootstrapModal({ text: "您未指定证券代码，查询将只提供日期间隔不超过 3 个月的公告" });
          LatestAnnouncement.announceParam.sseDate = currentDateArray[0].replace("年", "-").replace("月", "-").replace("日", "");
          LatestAnnouncement.announceParam.sseDateEnd = currentDateArray[1].replace("年", "-").replace("月", "-").replace("日", "");
          $(".js_laydateSearch").text(currentDateTimeSpanText.replace("年", "/").replace("月", "/").replace("日", "").replace("年", "/").replace("月", "/").replace("日", ""));
          LatestAnnouncement.toBoolean = false;
        }
        if (isSixNum.test(LatestAnnouncement.announceParam.securityCode) && LatestAnnouncement.is_JSONSearch == false && !IsDayLimit(LatestAnnouncement.announceParam.sseDate,LatestAnnouncement.announceParam.sseDateEnd,0,0,10)) {
          bootstrapModal({ text: "查询只提供日期间隔不超过10年的公告" });
          LatestAnnouncement.announceParam.sseDate = currentDateArray[0].replace("年", "-").replace("月", "-").replace("日", "");
          LatestAnnouncement.announceParam.sseDateEnd = currentDateArray[1].replace("年", "-").replace("月", "-").replace("日", "");
          $(".js_laydateSearch").text(currentDateTimeSpanText.replace("年", "/").replace("月", "/").replace("日", "").replace("年", "/").replace("月", "/").replace("日", ""));
          LatestAnnouncement.toBoolean = false;
        } 
      } else {
        if (LatestAnnouncement.announceParam.sseDate == "") {
          //修改时间为最近3个月
          LatestAnnouncement.announceParam.sseDateEnd = LatestAnnouncement.todayStr;
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(LatestAnnouncement.announceParam.sseDateEnd, 0, -3, 0);
          if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
            var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
            $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
            $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
            $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          }
          bootstrapModal({
            text: "查询最多给出3个月的公告数据",
          });
        }
      }
      if (LatestAnnouncement.toBoolean && clickType != 1) {
        var debounceFun = debounce(500);
        debounceFun(function () {
          LatestAnnouncement.getAllAnnounceList(1);
          LatestAnnouncement.is_JSONSearch = false;
        })
        //给获取公司、公告数的接口参数赋值
        //搜索内容添加cookie
        if (LatestAnnouncement.domcLass != ".js_convertible_page") {
          popularize.saveCpyIntoCookie($("#inputCode").val().trim(), $("#inputCode"), 1);
        }

        //gio债券公告筛选埋点
        gdp("track", "sseBondAnnouncementClick", {
          sseSecurityCode_var: LatestAnnouncement.announceParam.securityCode,
          sseKey_var: LatestAnnouncement.announceParam.title,
          sseAnnouncementType_var: LatestAnnouncement.announceParam.orgBulletinType,
          sseStartDate_var: LatestAnnouncement.announceParam.sseDate,
          sseEndDate_var: LatestAnnouncement.announceParam.sseDateEnd,
        });
      }
      if (!LatestAnnouncement.toBoolean) {
        LatestAnnouncement.announceParam.sseDate = "";
        LatestAnnouncement.announceParam.sseDateEnd = "";
      }
    }
  },
  /*重新渲染代码简称 end */
  getCodeSort: function () {
    var emptyTr = '<tr><td colspan="5">暂无数据</tr></tbody>';
    if (LatestAnnouncement.domcLass != ".js_convertible_page") {
      $.getJSON(LatestAnnouncement.pageData.jsonUrl + '?v=' + Math.random(), function (dataObj) {
        LatestAnnouncement.is_JSONSearch = true;
        //获取公告默认结束时间
        if (dataObj && dataObj.publishData && dataObj.publishData.length > 0) {
          LatestAnnouncement.todayStr = (dataObj.publishData[0].discloseDate ? dataObj.publishData[0].discloseDate.split(" ")[0] : get_systemDate_global());
          var rangeDate = dataObj.publishData[dataObj.publishData.length - 1]['discloseDate'].split(' ')[0].replace("-", "年").replace("-", "月") + "日 - " + dataObj.publishData[0]['discloseDate'].split(' ')[0].replace("-", "年").replace("-", "月") + "日";
          $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
          LatestAnnouncement.announceParam.sseDateEnd = dataObj.publishData[0]['discloseDate']
          LatestAnnouncement.announceParam.sseDate = dataObj.publishData[dataObj.publishData.length - 1]['discloseDate']
          $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          LatestAnnouncement.defaultDate = $(".js_laydateSearch").text();
          $(".bulletinNum").text(dataObj.publishData.length + "条");
        } else {
          $(".js_laydateSpan").html(LatestAnnouncement.newDateTime);
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
          LatestAnnouncement.announceParam.sseDate = get_systemDate_global();
          $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".bulletinNum").text(0 + "条");
        }
        if (dataObj && dataObj.publishData) {
          if (LatestAnnouncement.announceCodeParam.time && LatestAnnouncement.announceCodeParam.sortType == 1) {
            dataObj.publishData.reverse();
            LatestAnnouncement.announceCodeParam.time = null;
          } else if (LatestAnnouncement.announceCodeParam.sortType == 1) {
            LatestAnnouncement.announceCodeParam.time = 1;
          }
          var announceHtml = '<thead><tr><th class="js_code-th text-nowrap" name="bond_bulletin_publish_order.json">债券代码</th><th class="text-nowrap">债券简称</th><th>公告标题</th><th class="js_time-th text-nowrap" name="bond_bulletin_publish_order.json">公告时间<span class="sort-span"><em class="caret-em caret-em-down' + ((!LatestAnnouncement.announceCodeParam.time && LatestAnnouncement.announceCodeParam.sortType == 1) ? " caret-on" : "") + '"></em><em class="caret-em caret-em-up' + ((LatestAnnouncement.announceCodeParam.time && LatestAnnouncement.announceCodeParam.sortType == 1) ? " caret-on" : "") + '"></em></span></th></tr></thead><tbody>';
          $.each(dataObj.publishData, function (k, v) {
            announceHtml += '<tr>';
            announceHtml += '<td class="text-nowrap">' + dealResults(v.securityCode) + '</td>';
            announceHtml += '<td class="text-nowrap">' + dealResults(v.securityAbbr) + '</td>';
            announceHtml += '<td><a class="table_titlewrap" href="' + (v.bulletinUrl ? staticBondUrl + v.bulletinUrl : "") + '" target="_blank"><span onclick="clickPdf($(this))">' + (v.bulletinTitle ? v.bulletinTitle : "") + '</span></a></td>';
            announceHtml += '<td class="text-nowrap">' + (v.discloseDate ? v.discloseDate : "") + '</td>';
            announceHtml += '</tr>';
          })
          if (dataObj.publishData.length == 0) {
            announceHtml += emptyTr;
            //数据为0隐藏右侧浮动
            $(".sse_toTop ul").hide();
          } else {
            //显示右侧浮动 100、200、300
            $(".sse_toTop ul").show();
            var liNum = parseInt(dataObj.publishData.length / 100) + 1;
            var oneLi = '<li><span class="bi-chevron-bar-up"></span></li>';
            for (var i = 0; i < liNum; i++) {
              oneLi += '<li><a>' + (i == 0 ? 1 : (i * 100)) + '</a></li>';
            }
            $(".sse_toTop ul").html(oneLi);
          }
        } else {
          var announceHtml =
            '<thead>' +
            '<tr>' +
            '<th class="js_code-th text-nowrap" name="bond_bulletin_publish_order.json">债券代码' +
            '</th>' +
            '<th class="text-nowrap">债券简称</th>' +
            '<th>公告标题</th>' +
            '<th class="js_time-th text-nowrap" name="bond_bulletin_publish_order.json">公告时间' +
            '<span class="sort-span">' +
            '<em class="caret-em caret-em-down></em>' +
            '<em class="caret-em caret-em-up caret-on"></em>' +
            '</span>' +
            '</th>' +
            '</tr>' +
            '</thead>' +
            '<tbody>';
          announceHtml += emptyTr;
        }
        announceHtml += '</tbody>'
        $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
      });
      $(LatestAnnouncement.domcLass + " .pagination-box").html("");
    } else {
      LatestAnnouncement.js_laydateSearch_state = false;
      if (LatestAnnouncement.announceParam.sseDate == "") {
        //修改时间为最近1周
        LatestAnnouncement.announceParam.sseDateEnd = LatestAnnouncement.todayStr;
        LatestAnnouncement.announceParam.sseDate = changeFormatDate(LatestAnnouncement.announceParam.sseDateEnd, -7, 0, 0);
        if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
          var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
          $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
          $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
        }
      }
      LatestAnnouncement.getAllAnnounceList(1);
    }
  },
  //公告类型静态展示
  getTypeList: function () {
    if (LatestAnnouncement.pageData.optionValue != 0) {
      $.getJSON(LatestAnnouncement.announceFileUrl + LatestAnnouncement.announceTypeUrl + '?v=' + Math.random(), function (res) {
        var data = res['bondOption' + LatestAnnouncement.pageData.optionValue];
        if (data && data.publishData) {
          var type_div = "";
          for (var i = 0; i < data.publishData.length; i++) {
            type_div += '<div class="announceDiv" style="width: 100% !important;">'
            type_div += '<div class="big-type-title"><span class="iconfont iconcircle" name="' + data.publishData[i].announceTypeCode + '"></span><b class="btype-id">' + data.publishData[i].announceTypeId + '</b>.<b class="btype-name">' + data.publishData[i].announceTypeName + '</b></div>';
            if (data.publishData[i].childData) {
              type_div += '<ul class="small-type-list">';
              for (var j = 0; j < data.publishData[i].childData.length; j++) {
                type_div += '<li><span class="iconfont iconcircle" name="' + data.publishData[i].childData[j].announceTypeCode + '"></span>' + data.publishData[i].childData[j].announceTypeName + '</li>';
              }
              type_div += '</ul>';
            }
            type_div += '</div>';
          }
          if (data.publishData.length <= 7) {
            $('.announceShow').hide()
            $(".announceTypeList").addClass("hasShow");
          }
          $(".announceTypeList").html(type_div);
        }
      });
    }
  },
  //搜索公告类型--不在搜索范围的 + hideDiv 隐藏
  getAnnounceType: function (typeVal) {
    $(".hideDiv").removeClass("hideDiv");
    var reg = /^[0-9]*$/;
    $(".js_typeListUl .announceDiv").each(function (index) {
      var oneId = $(this).find(".btype-id").text();
      var oneName = $(this).find(".btype-name").text();
      var liList = $(this).find("li");
      //如果输入的是数字 匹配id
      if (reg.test(typeVal)) {
        if (oneId.indexOf(typeVal) == -1) {
          $(this).addClass("hideDiv");
        }
      } else { //匹配name
        var childHas = false;
        if (oneName.indexOf(typeVal) != -1) {
          childHas = true;
        } else {
          for (var i = 0; i < liList.length - 1; i++) {
            var twoName = liList.eq(i).text();
            if (twoName.indexOf(typeVal) != -1) {
              childHas = true;
            }
          }
        }
        if (!childHas) {
          $(this).addClass("hideDiv");
        }
      }
    })
    if ($(".announceDiv").length <= 7) {
      $(".announceShow").hide();
      $(".announceTypeList").addClass("hasShow");
    } else {
      $(".announceShow").show();
      $(".announceTypeList").removeClass("hasShow");
      $(".announceShow").html('展开全部<span class="bi-chevron-double-down"></span>');
    }
  },
  //公告类型的参数拼接
  addTypeStr: function (del) {
    var announceTypeCode = ""; //拼接code
    $(".iconcirclecheckfull").each(function (index) {
      var typeName = $(this).attr("name");
      announceTypeCode += typeName + ",";
    })
    LatestAnnouncement.announceParam.orgBulletinType = announceTypeCode.substring(0, announceTypeCode.length - 1);
    if (del && (LatestAnnouncement.announceParam.orgBulletinType == "") && $(".filter-code").length == 0 && $(".filter-life").length == 0 && $(".filter-title").length == 0) {
      $(".select_reset").trigger("click");
    } else {
      LatestAnnouncement.setAnnounceParam();
    }
    $(".isDel").removeClass("isDel");
  },
  /**
   * 
   * @param {*} data 类型数组
   * @param {*} val 类型的接口值
   * @returns 
   */
  typeConversion: function (data, val,bondType) {
    for (var i = 0; i < data.length; i++) {
      if (val == data[i].announceTypeCode) {
        if((val == '1306' && bondType == "LOCAL_GOVERNMENT_BOND_BULLETIN") || (val == '1306' && bondType == "FINANCIAL_BOND_BULLETIN")) {
          return data[i].announceTypeName + "通知"; 
        }
        return data[i].announceTypeName;
      }
    }
    return '其他公告';
  },
    //调用公告接口
  getAllAnnounceList: function (pageIndex) {
    if (LatestAnnouncement.domcLass != '.js_convertible_page') { //非可转换公司债券公告
      if (!paginationChange(LatestAnnouncement.announceParam, pageIndex)) { //触发分页改变分页参数
        return;
      }
      var announceHtml = '<thead><tr><th class="text-nowrap">债券代码</th><th class="text-nowrap">债券简称</th><th>公告标题</th><th>公告分类</th><th class="text-nowrap">公告时间</th></tr></thead><tbody>';
      var emptyTr = '<tr><td colspan="5">暂无数据</tr>';
      if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
        if (LatestAnnouncement.js_laydateSearch_state && $('.js_code input').val() == '') {
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, -3, 0) + " 00:00:00";
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global() + " 00:00:00";
        } else {
          LatestAnnouncement.announceParam.sseDate += " 00:00:00";
          LatestAnnouncement.announceParam.sseDateEnd += " 00:00:00";
        }
      }
    } else {
      if (!paginationChange(interfaceParamFew, pageIndex)) { //触发分页改变分页参数
        return;
      }
      var announceHtml = '<thead><tr><th style="width:auto !important">公告标题</th><th class="text-nowrap">公告时间</th></tr></thead><tbody>';
      var emptyTr = '<tr><td colspan="2">暂无数据</tr>';
    }
    LatestAnnouncement.announceParam.bondType = LatestAnnouncement.pageData.bondType;
    var interfaceUrl = '';
    var interfaceParam = {};
    if (LatestAnnouncement.domcLass == '.js_convertible_page') { //可转换公司债券公告
      //如果结束日期比开始日期大三个月以上
      if (!IsDayLimit(LatestAnnouncement.announceParam.sseDate, LatestAnnouncement.announceParam.sseDateEnd, 0, 3, 0) || LatestAnnouncement.js_laydateSearch_state) {
        if (LatestAnnouncement.js_laydateSearch_state) {
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(get_systemDate_global(), 0, -3, 0);
          LatestAnnouncement.announceParam.sseDateEnd = get_systemDate_global();
        } else {
          //修改时间为最近三个月
          LatestAnnouncement.announceParam.sseDate = changeFormatDate(LatestAnnouncement.announceParam.sseDateEnd, 0, -3, 0);
        }
        if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
          var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
          $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
          $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
        }
        if (!LatestAnnouncement.js_laydateSearch_state) {
          bootstrapModal({
            text: "查询最多给出3个月的公告数据",
          });
        }
      }
      interfaceUrl = interfaceUrlFew;
      interfaceParam = interfaceParamFew;
      interfaceParam.beginDate = LatestAnnouncement.announceParam.sseDate;
      interfaceParam.endDate = LatestAnnouncement.announceParam.sseDateEnd;
      interfaceParam.title = LatestAnnouncement.announceParam.title;
      interfaceParam.title = interfaceParam.title.replace(/[`~!@#$%^&*()_+<>?:"{}=.\/;'[\]]/g, "");
      interfaceParam.title = interfaceParam.title.trim();
    } else {
      interfaceUrl = interfaceUrlMost;
      interfaceParam = LatestAnnouncement.announceParam;
      interfaceParam.title = interfaceParam.title.replace(/[`~!@#$%^&*()_+<>?:"{}=.\/;'[\]]/g, "");
      interfaceParam.title = interfaceParam.title.trim();
    }
    getJSON(interfaceUrl, interfaceParam, function (data) {
      if (LatestAnnouncement.domcLass != '.js_convertible_page') { //除可转换公司债券公告
        if (data && data.result && data.result.length > 0) {
          $.each(data.result, function (k, v) {
            if (v.url.length > 0) {
              var index = v.url.lastIndexOf("."),
                fileType = v.url.substr(index + 1),
                titleUrl = ((fileType !== 'shtml' && fileType !== 'html' && fileType !== 'htm') ? staticBondUrl + v.url : siteUrl + v.url)
            } else {
              var titleUrl = v.url;
            }
            announceHtml += '<tr>';
            announceHtml += '<td class="text-nowrap">' + dealResults(v.securityCode) + '</td>';
            announceHtml += '<td class="text-nowrap">' + dealResults(v.securityAbbr) + '</td>';
            announceHtml += '<td><a class="table_titlewrap" href="' + titleUrl + '" target="_blank"><span onclick="clickPdf($(this))">' + v.title + '</span></a></td>';
            announceHtml += '<td><span class="table_typewrap">' + LatestAnnouncement.typeConversion(LatestAnnouncement.publishDataPage, v.orgBulletinType, v.bondType) + '</span></td>';
            announceHtml += '<td class="text-nowrap">' + v.sseDate.split(' ')[0] + '</td>';
            announceHtml += '</tr>';
          })
          if (data.result.length == 0) {
            announceHtml += emptyTr;
          }
          announceHtml += '</tbody>';
          $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
          $(".bulletinNum").text(data.pageHelp.total + "条");
          Page.navigation(LatestAnnouncement.domcLass + " .pagination-box", data.pageHelp.pageCount, data.pageHelp.total, data.pageHelp.pageNo, data.pageHelp.pageSize, "LatestAnnouncement.getAllAnnounceList");
        } else {
          announceHtml += emptyTr;
          announceHtml += '</tbody>';
          $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
          $(LatestAnnouncement.domcLass + " .pagination-box").html("");
          $(".bulletinNum").text(0 + "条");
        }
        //跳回第一条
        $(".sse_toTop ul").hide();
        //当前时间输入框赋值
        LatestAnnouncement.announceParam.sseDate = LatestAnnouncement.announceParam.sseDate.split(' ')[0]
        LatestAnnouncement.announceParam.sseDateEnd = LatestAnnouncement.announceParam.sseDateEnd.split(' ')[0]
        $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
        $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
        /** 筛选条件赋值 */
        //关键字
        let keyword = keywordFiltration($(".js_keyWords input").val());
        var searchHtm = (isNull(keyword) ? '<span class="filter-title">' + keyword + '<i class="bi-x-circle-fill"></i></span>' : "");
        //证券代码
        searchHtm += (isNull(LatestAnnouncement.announceParam.securityCode) ? '<span class="filter-code">' + LatestAnnouncement.announceParam.securityCode + '<i class="bi-x-circle-fill"></i></span>' : "");
        //日期范围
        if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
          var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
          $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
        }
        var AllReplace = new RegExp('-', "g");
        LatestAnnouncement.preTime = LatestAnnouncement.announceParam.sseDate.replace(AllReplace, "/") + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(AllReplace, "/");

        //公告类型
        $(".iconcirclecheckfull").each(function (index) {
          var typeTxt = $(this).parent().text();
          if (isNull(typeTxt)) {
            searchHtm += (typeTxt != "" ? '<span class="filter-type" name="' + $(this).attr("name") + '">' + typeTxt + '<i class="bi-x-circle-fill"></i></span>' : "");
          }
        })
        $(".option_span").html(searchHtm);
        //筛选条件换行添加class
        if ($(".option_span").children()) {
          $(".announce_selectCon").addClass("flex_wrap");
        }
      } else {
        if (LatestAnnouncement.domcLass == '.js_convertible_page') { //可转换公司债券公告
          if (data && data.result && data.result.length > 0) {
              $.each(data.result, function (k, v) {
                if (v.URL.length > 0) {
                  var index = v.URL.lastIndexOf("."),
                    fileType = v.URL.substr(index + 1),
                    titleUrl = ((fileType !== 'shtml' && fileType !== 'html' && fileType !== 'htm') ? staticBondUrl + v.URL : siteUrl + v.URL)
                } else {
                  var titleUrl = v.URL;
                }
                announceHtml += '<tr>';
                announceHtml += '<td><a style="width:auto !important" class="table_titlewrap" href="' + titleUrl + '" target="_blank"><span onclick="clickPdf($(this))">' + v.title + '</span></a></td>';
                announceHtml += '<td class="text-nowrap">' + v.SSEDate + '</td>';
                announceHtml += '</tr>';
              })
            // }
            if (data.result.length == 0) {
              announceHtml += emptyTr;
            }
            announceHtml += '</tbody>';
            $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
            Page.navigation(LatestAnnouncement.domcLass + " .pagination-box", data.pageHelp.pageCount, data.pageHelp.total, data.pageHelp.pageNo, data.pageHelp.pageSize, "LatestAnnouncement.getAllAnnounceList");
            $(LatestAnnouncement.domcLass + " .pagination-box .change-pageSize").remove(); //移除每页显示条数
            $(LatestAnnouncement.domcLass + " .pagination-box ._count b").html(data.pageHelp.total);
            $(".bulletinNum").text((data.pageHelp.total || data.pageHelp.total == 0 ? data.pageHelp.total : "0") + "条");
          } else {
            announceHtml += emptyTr;
            announceHtml += '</tbody>';
            $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
            $(LatestAnnouncement.domcLass + " .pagination-box").html("");
            $(".bulletinNum").text("0条");
          }
          //跳回第一条
          $(".sse_toTop ul").hide();
          //当前时间输入框赋值
          LatestAnnouncement.announceParam.sseDate = LatestAnnouncement.announceParam.sseDate.split(' ')[0]
          LatestAnnouncement.announceParam.sseDateEnd = LatestAnnouncement.announceParam.sseDateEnd.split(' ')[0]
          $(".js_laydateSearch").text(LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          $(".js_laydateSearch").attr('lay-date', LatestAnnouncement.announceParam.sseDate.replace(/-/g, '/') + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(/-/g, '/'));
          /** 筛选条件赋值 */
          //关键字
          let keyword = keywordFiltration($(".js_keyWords input").val());
          var searchHtm = (isNull(keyword) ? '<span class="filter-title">' + keyword + '<i class="bi-x-circle-fill"></i></span>' : "");
          //日期范围
          if (isNull(LatestAnnouncement.announceParam.sseDate) && isNull(LatestAnnouncement.announceParam.sseDateEnd)) {
            var rangeDate = LatestAnnouncement.announceParam.sseDate.replace("-", "年").replace("-", "月") + "日 - " + LatestAnnouncement.announceParam.sseDateEnd.replace("-", "年").replace("-", "月") + "日";
            $(".js_laydateSpan").html((rangeDate != "" ? rangeDate : LatestAnnouncement.newDateTime));
          }
          var AllReplace = new RegExp('-', "g");
          LatestAnnouncement.preTime = LatestAnnouncement.announceParam.sseDate.replace(AllReplace, "/") + " - " + LatestAnnouncement.announceParam.sseDateEnd.replace(AllReplace, "/");
  
          //公告类型
          $(".iconcirclecheckfull").each(function (index) {
            var typeTxt = $(this).parent().text();
            if (isNull(typeTxt)) {
              searchHtm += (typeTxt != "" ? '<span class="filter-type" name="' + $(this).attr("name") + '">' + typeTxt + '<i class="bi-x-circle-fill"></i></span>' : "");
            }
          })
          $(".option_span").html(searchHtm);
          //筛选条件换行添加class
          if ($(".option_span").children()) {
            $(".announce_selectCon").addClass("flex_wrap");
          }
        }
      }
    }, function () {
      announceHtml += emptyTr;
      announceHtml += '</tbody>'
      $(LatestAnnouncement.domcLass + " .table").html(announceHtml);
      //隐藏右侧浮动 100、200、300
    });
    //隐藏右侧浮动 100、200、300
    $(".sse_toTop ul").hide();
    $(LatestAnnouncement.domcLass + ">img").remove();
  },
}
/***公告end */

//gio债券公告pdf点击事件埋点
function clickPdf (t) {
  gdp("track", "sseBondAnnouncementClick", {
    sseCheckPdf_var: t.text(),
  });
}

//国债公告
if ($(".js_bookentry_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_bookentry_page";
  LatestAnnouncement.pageData = bookentryData;
  LatestAnnouncement.init();
}

//地方政府债券公告
if ($(".js_local_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_local_page";
  LatestAnnouncement.pageData = localData;
  LatestAnnouncement.init();
}

//金融债公告
if ($(".js_common_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_common_page";
  LatestAnnouncement.pageData = commonData;
  LatestAnnouncement.init();
}

//公开发行公司（企业）债券公告
if ($(".js_pubcompany_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_pubcompany_page";
  LatestAnnouncement.pageData = pubcompanyData;
  LatestAnnouncement.init();
}

//可交换公司债券公告
if ($(".js_exchangeable_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_exchangeable_page";
  LatestAnnouncement.pageData = exchangeableData;
  LatestAnnouncement.init();
}

//可转换公司债券公告
if ($(".js_convertible_page").length > 0) {
  LatestAnnouncement.domcLass = ".js_convertible_page";
  LatestAnnouncement.pageData = convertibleData;
  LatestAnnouncement.init();
}