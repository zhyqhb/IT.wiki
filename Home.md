

    // 客户绑定 如果用orderFiled，请全部控件都使用，否则可能失效
    $('#F_CustomerID').htDataSourceSelect({ code: 'customer', value: 'f_id', text: 'f_fullname', orderField: 'f_fullname' });


    // 运输类型
    $('#F_Trans_Type').htDataItemSelect({ code: 'SendWay' });

    // 刷新
    $('#HT_refresh').on('click', function () {
        location.reload();
    });

    // 弹窗 修改新增等
    HuaTong.layerForm({
        id: 'moneyedit',
        title: '运费维护',
        url: top.$.rootUrl + '/HT_SaleModule/HT_WF_TaskHistory/MoneyEdit?keyValue=' + keyValue,
        width: 600,
        height: 335,
        callBack: function (id) {
            return top[id].acceptClick(refreshGirdData);
        }
    });

    // 小弹窗
    HuaTong.frameTab.open({
        F_ModuleId: 'HT_Print', F_Icon: 'fa fa-file-text-o',
        F_FullName: '打印',
        F_UrlAddress: '/HT_SaleModule/HT_WF_TaskHistory/RepPrint?keyValue=' + fid
    });                                                                            

    // customerData 绑定
   {
       label: "运输方式", name: "F_TransType", width: 70, align: "left",
       formatterAsync: function (callback, value, row, op, $cell) {
           HuaTong.clientdata.getAsync('custmerData', {
               url: '/HT_SystemModule/DataSource/GetDataTable?code=' + 'SendWay',
               key: value,
               keyId: 'f_itemvalue',
               callback: function (_data) {
                   callback(_data['f_itemname']);
               }
           });
       }
   },                   

   // dataitem 
    {
        label: "扣款方式", name: "F_RechargeBack_Type", width: 100, align: "left",
        formatterAsync: function (callback, value, row, op, $cell) {
            HuaTong.clientdata.getAsync('dataItem', {
                key: value,
                code: 'Concrete_Order_ChargeBack_Type',
                callback: function (_data) {
                    callback(_data.text);
                }
            });
        }
    },                                                                              
---------------------- timer区域 和 multi综合查询 --------------------------------
    // 带参数Search
    var multiQueryJson; // 存储多条件查询的查询条件
    var qPara = {};
       // 多条件查询
   $('#multiple_condition_query').htMultipleQuery(function (queryJson) {
       multiQueryJson = queryJson;
       page.search(queryJson);
   }, 320, 400);                                                           

    search: function (param) {
       param = param || {};
       qPara = param;
       $('#gridtable').jfGridSet('reload',{ queryJson: JSON.stringify(param) });
    }                                                                               

---------------------- httree 及动态get --------------------------------
            // 部门
   $('#department_tree').httree({
       nodeClick: function (item) {
           departmentId = item.id;
           if (!!userlist[item.id]) {
               renderUserlist(userlist[item.id]);
           }
           else {
               HuaTong.httpAsync('GET', top.$.rootUrl + '/HT_OrganizationModule/User/GetList', { companyId: companyId, departmentId: departmentId }, function(data) {
                   userlist[item.id] = data || [];
                   renderUserlist(userlist[item.id]);
               });
           }
       }
   });

---------------------- jfGrid 之 Select 绑定 --------------------------------

    {
        label: '下拉框', name: 'select', width: 120, align: 'left',
        edit: {
            type: 'select',
            init: function (data, $edit) {// 在点击单元格的时候触发，可以用来初始化输入控件，行数据和控件对象

            },
            change: function (row, num, item) {// 行数据和行号,下拉框选中数据

            },
            op: {// 下拉框设置参数 和 htselect一致
                data: [
                    { 'id': '1', 'text': '选项一' },
                    { 'id': '2', 'text': '选项二' },
                    { 'id': '3', 'text': '选项三' },
                    { 'id': '4', 'text': '选项四' }
                ]
            }
        }
    },

---------------------- 文件Excel导出  /Views/HT_Content/script/ht-excelExport.js --------------------------------
(function ($, HuaTong) {
    "use strict";
    $.extend(HuaTong, {
        // 询问框{
        exportExcelCommon: function (url,fileTitle) {
            var dateTitle = fileTitle  + (new Date()).getFullYear() + ((new Date()).getMonth() + 1) + (new Date()).getDate() + (new Date()).getHours() + (new Date()).getMinutes()
                + (new Date()).getSeconds()
            //alert(dateTitle);
            $.ajax({
                url: top.$.rootUrl + url,
                async: true,
                data: { queryJson: $('#gridtable').jfGridGet('settingInfo').param.queryJson },
                success: function (r) {
                    HuaTong.download({
                        method: "POST",
                        url: '/Utility/ExportExcel',
                        param: {
                            fileName: dateTitle, // 文件名：采购磅单年月日时分秒
                            columnJson: JSON.stringify($('#gridtable').jfGridGet('settingInfo').headData),
                            dataJson: JSON.stringify(JSON.parse(r).data)
                        }
                    });
                    top.layer.close(index); //再执行关闭 
                },
                error: function (e) { return null; }
            });
            
        }
    });
})(window.jQuery, top.HuaTong);

    // 导出
    $('#HT_export').on('click', function () {
        var fileStartName = "采购磅单";
        HuaTong.exportExcelCommon('/HT_MatePuchaseModule/HT_PurchaseInfo/GetPageListExport', fileStartName);                
    });

---------------------- htDataSourceSelect 级联变化 --------------------------------

$('#F_STRENGTH_ID').htDataSourceSelect({
                code: 'noticeConcrete', value: 'f_id', text: 'f_matname',
                select: function (item) {
                    
                    if (item != null) {
                        matFK = item.f_id;
                    }
                    else {
                        matFK = "";
                    }
                    
                    var source =[];
                    $.htSetForm(top.$.rootUrl + '/HT_SaleModule/HT_Sales_Concrete_ProductionNotice/GetFormulasByMatFK?F_Strength_Level=' + matFK, function (data) {
                        for (var i = 0, l = data.data.length; i < l; i++) {                           
                            var item = data.data[i];
                            source.push(item);
                        }     
                        if (source.length > 0) {
                            $('#F_FORMULA_ID').htselectRefresh({
                                value: 'F_ID',
                                text: 'F_Formula_No',
                                data: source
                            });
                        }
                    });
                }
            });


---------------------- htDataSourceSelect 级联变化 --------------------------------
// 工程
            $('#F_ProjFK').htDataSourceSelect({
                code: 'AllConcreteProject', value: 'f_id', text: 'f_project_name', orderField:'f_project_name',
                select: function (item) {

                    if (item != null) {
                        projFK = item.f_id;
                    }
                    else {
                        projFK = "";
                    }

                    var detailsList = null;
                    if (customerFK != "" || projFK != "") {

 //HuaTong.httpAsync('GET', top.$.rootUrl + '/HT_SystemModule/DatabaseTable/GetFieldList', { databaseLinkId: databaseLinkId, tableName: row.name }, function (data) {
                               // mapField[databaseLinkId + row.name] = data;
                          //  });

                        // 绑定 当前客户&工程采购的混凝土                        
                        var res = HuaTong.httpGet(top.$.rootUrl + '/HT_AccountModule/HT_Sales_Settle/GetSettleSourceData?customerFK=' + customerFK + "&projectFK=" + projFK);
                        if (res.code == 200) {
                            detailsList = res.data;
                        }
                    }
                    
                    $('#divSalesSettle').jfGridSet('refreshdata', detailsList);
                }
            });
----------------------  JSON Convert --------------------------------
JSON.stringify(settleData);

































-------------- 精工集团要求  --------------
1、计划数：srv_Ink.MESXSDPInterface.dbo.GW_MES_Planhq1链接长城LMS数据库的表，C_PLANID字段表示：批次，模糊查询 
2、完成数：HM_PR_CHK_CompletePlan表，Create_Time字段表示插入表的时间
3、完成率：完成数/计划数 * 100%
4、可动率：完成数/应该完成数量 * 100%    应该完成数量就是通过生产节拍计算出来的，例如 60秒/件，  一个小时就必须做出来60件
5、生产节拍：人工后台录入。

-------------- 项目编号  --------------
项目编号 
换模小车 721220112
保险杠    721220107
泰州       721210603
精工汽车 721210506

-------------- 泰州数据库连接  --------------
server=DESKTOP-MM1UBBV\SQL2019;database=TZ_DB;user=sa;pwd=tjhy123;MultipleActiveResultSets=true

类似这样返回 if(ConfigurationManager.AppSettings["ReturnPosition"].ToString()=="1" )
            {
                return "1";
            }
if(ConfigurationManager.AppSettings["ReturnPosition"].ToString()=="2" )
            {
                return "2";
            }

-------------- div水平垂直居中  --------------
 <style>
  *{
   margin:0;
    padding:0;
}
html,body{
 width:100%;
  height:100%;
}

div.wrap{
  display:flex;
  align-items:center;
  justify-content:center;
  vertical-align:center;
  width:100%;
  height:100%;
  background:green;
}
div.inner{
  display:flex;
  align-items: center;
  justify-content: center;
  margin-left:10px;
  margin-right:10px;
  width:calc(100vw - 20px);
  height:calc(50vw - 10px);
  vertical-align:center;
  background:red;
    /* transform: translateY(75%) */
}

  </style>

<div class="wrap">
    <div class="inner" style="align-content:center; text-align:center; color:crimson;font-size:40px; font-weight:bold; " valign="middle"  >
        A
    </div>
</div>

------------------ 新增开机启动 ------------------
按下win+R快捷键，打开运行窗口，输入shell:startup，点击确定
打开启动文件夹，最后把想要添加的启动项快捷方式直接拖进这个文件夹

------------------ 模拟鼠标事件 亲测成功 ------------------
        // function
        function emulateMouseClick(element) {            
            // 创建事件
            var event = document.createEvent('MouseEvents')
            // 定义事件 参数： type, bubbles, cancelable
            event.initEvent('dblclick', true, true);
            // 触发对象可以是任何元素或其他事件目标
            element.dispatchEvent(event)
        }

------------------ 全屏 1------------------

        // 启动全屏
        function launchFullscreen(element) {
            debugger;
            //W3C 
            if (element.requestFullscreen) {
                element.requestFullscreen();

            } else if (element.mozRequestFullScreen) { // 火狐
                element.mozRequestFullScreen();

            } else if (element.webkitRequestFullscreen) { // chrome
                element.webkitRequestFullscreen();

            } else if (element.msRequestFullscreen) { // IE11 
                element.msRequestFullscreen();

            }
            status = 2;
        }


        // 退出全屏
        function exitFullscreen() {
            if (document.exitFullscreen) {
                document.exitFullscreen();

            } else if (document.mozCancelFullScreen) {
                document.mozCancelFullScreen();

            } else if (document.webkitExitFullscreen) {
                document.webkitExitFullscreen();

            }
            status = 1;
        }
        
------------------ 全屏方法 2------------------

<body>
    <div>
      全屏显示案例
      <button id="full-screen-btn">进入全屏</button>
    </div>
  </body>
  <script>
    const html = document.querySelector('html');
    const fullScreenBtn = document.getElementById('full-screen-btn');
    fullScreenBtn.onclick = () => {
      html.requestFullscreen()
        .then(() => {
          console.log('进入全屏成功')；
        })
        .catch(() => {
          console.log('进入全屏失败')；
        })
    }
  </script>

------------------ 全屏方法 ------------------

全屏方法，各浏览器都禁止页面打开直接全屏，必须手动触发，切记

------------------ dataItem Bind ------------------

$('#F_ApplyStatus').htDataItemSelect({ code: 'simpleAudit', value: 'id', text: 'text' });
formatterAsync: function (callback, value, row, op, $cell) {
                            HuaTong.clientdata.getAsync('dataItem', {
                                key: value,
                                code: 'MDMType',
                                callback: function (_data) {
                                    callback(_data.text);
                                }
                            });
                        }


------------------ customerData Bind ------------------
$('#F_Department').htDataSourceSelect({ code: 'allDepartment', value: 'f_departmentid', text: 'f_fullname' });  
formatterAsync: function (callback, value, row, op, $cell) {
                            HuaTong.clientdata.getAsync('custmerData', {
                                url: '/HT_SystemModule/DataSource/GetDataTable?code=' + 'customer',
                                key: value,
                                keyId: 'f_id',
                                callback: function (_data) {
                                    callback(_data['f_fullname']);
                                }
                            });
                        }

------------------ 设置日期格式 ------------------

        <input id="Creation_Date" type="text" class="form-control ht-input-wdatepicker" onfocus="WdatePicker({ dateFmt:'yyyy-MM-dd',onpicked: function () { $('#Creation_Date').trigger('change'); } })"   />
    






