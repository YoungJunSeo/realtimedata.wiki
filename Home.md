import datetime
import sys
import ctypes
import time

import numpy as np
import talib
from PyQt5.QtWidgets import *
import win32com.client
import pandas as pd
import os
import matplotlib.pyplot as plt
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
import matplotlib.finance as matfin
import matplotlib.ticker as ticker

C_DT = 0  # 일자
C_TM = 1  # 시간
C_OP = 2  # 시가
C_HP = 3  # 고가
C_LP = 4  # 저가
C_CP = 5  # 종가
C_VL = 6  # 거래량
C_MA5 = 7  # 5일 이동평균
C_MA10 = 8  # 10일 이동평균
C_MA20 = 9  # 20일 이동평균
C_MACD = 10  # MACD
C_MACD_signal = 11  # MACD_macdsignal
C_MACD_macdhist = 12  # MACD_macdhist
C_EMA = 13  # EMA
C_BULL = 14  # Elder Ray Power
C_BEAR = 15  # Elder Ray Power
C_MOMENTUM = 16  # Momentum
C_EOM = 17  # Momentum


g_objCodeMgr = win32com.client.Dispatch('CpUtil.CpCodeMgr')
g_objCpStatus = win32com.client.Dispatch('CpUtil.CpCybos')
g_objCpTrade = win32com.client.Dispatch('CpTrade.CpTdUtil')
g_objFutureMgr = win32com.client.Dispatch("CpUtil.CpFutureCode")
instCpTd0311 = win32com.client.Dispatch("CpTrade.CpTd0311")


def InitPlusCheck():
    # 프로세스가 관리자 권한으로 실행 여부
    if ctypes.windll.shell32.IsUserAnAdmin():
        print('정상: 관리자권한으로 실행된 프로세스입니다.')
    else:
        print('오류: 일반권한으로 실행됨. 관리자 권한으로 실행해 주세요')
        return False

    # 연결 여부 체크
    if (g_objCpStatus.IsConnect == 0):
        print("PLUS가 정상적으로 연결되지 않음. ")
        return False

    # 주문 관련 초기화
    if (g_objCpTrade.TradeInit(0) != 0):
        print("주문 초기화 실패")
        return False

    return True


# 요약: MACD 지표 데이터 실시간 구하기
#     : 차트 OBJECT 를 통해 차트 데이터를 받은 후
#     : 지표 실시간 계산 OBJECT 를 통해 지표 데이터를 계산

class CpEvent:
    def set_params(self, client, objCaller):
        self.client = client
        self.caller = objCaller

    def OnReceived(self):
        code = self.client.GetHeaderValue(0)  # 초
        name = self.client.GetHeaderValue(1)  # 초
        timess = self.client.GetHeaderValue(18)  # 초
        exFlag = self.client.GetHeaderValue(19)  # 예상체결 플래그
        cprice = self.client.GetHeaderValue(13)  # 현재가
        diff = self.client.GetHeaderValue(2)  # 대비
        cVol = self.client.GetHeaderValue(17)  # 순간체결수량
        vol = self.client.GetHeaderValue(9)  # 거래량
        open = self.client.GetHeaderValue(4)  # 시가
        high = self.client.GetHeaderValue(5)  # 고가
        low = self.client.GetHeaderValue(6)  # 저가

        print("OnReceived")

        print("timess",timess)

        if (exFlag == ord('1')):  # 동시호가 시간 (예상체결)
            print("실시간(예상체결)", name, timess, "*", cprice, "대비", diff, "체결량", cVol, "거래량", vol)
            return  # 차트는 예상 체결 시간 update 없음.
        elif (exFlag == ord('2')):  # 장중(체결)
            print("실시간(장중 체결)", name, timess, cprice, "대비", diff, "체결량", cVol, "거래량", vol)

        len = self.client.GetHeaderValue(3)

        print("len", len)

        for i in range(len):
            self.caller.chartData[C_DT].insert(0, self.client.GetDataValue(0, i))
            self.caller.chartData[C_TM].insert(0, self.client.GetDataValue(1, i))
            self.caller.chartData[C_OP].insert(0, self.client.GetDataValue(2, i))
            self.caller.chartData[C_HP].insert(0, self.client.GetDataValue(3, i))
            self.caller.chartData[C_LP].insert(0, self.client.GetDataValue(4, i))
            self.caller.chartData[C_CP].insert(0, self.client.GetDataValue(5, i))
            self.caller.chartData[C_VL].insert(0, self.client.GetDataValue(6, i))

        print("drawMinChart")

        self.caller.drawMinChart()

        # MACD 지표 update 함수 호출
     #   self.caller.updateMACD(cprice, open, high, low, vol)



class CpStockCur:
    def Subscribe(self, code, objIndex):
        self.objStockCur = win32com.client.Dispatch("DsCbo1.StockCur")
        handler = win32com.client.WithEvents(self.objStockCur, CpEvent)
        self.objStockCur.SetInputValue(0, code)
        handler.set_params(self.objStockCur, objIndex)
        self.objStockCur.Subscribe()
        print("objStockCur.Subscribe()")

    def Unsubscribe(self):
        self.objStockCur.Unsubscribe()


class CpStockChart:
    def __init__(self):
        #self.objFutureChart = win32com.client.Dispatch("CpSysDib.FutOptChart")
        self.instStockChart = win32com.client.Dispatch("CpSysDib.StockChart")
        self.objCpCybos = win32com.client.Dispatch("CpUtil.CpCybos")
        self.objStockChart = win32com.client.Dispatch("CpSysDib.StockChart")



    def Request(self, code, objCaller):
        # 연결 여부 체크
        bConnect = self.objCpCybos.IsConnect
        if (bConnect == 0):
            print("PLUS가 정상적으로 연결되지 않음. ")
            return False

        print("111")
        # 현재가 객체 구하기
        self.objStockChart.SetInputValue(0, code)  # 종목 코드 - 삼성전자
        self.objStockChart.SetInputValue(1, ord('2'))  # 개수로 조회
        self.objStockChart.SetInputValue(4, 500)  # 최근 500일치
        self.objStockChart.SetInputValue(5, [0, 2, 3, 4, 5, 8])  # 날짜,시가,고가,저가,종가,거래량
        self.objStockChart.SetInputValue(6, ord('D'))  # '차트 주기 - 일간 차트 요청
        self.objStockChart.SetInputValue(9, ord('1'))  # 수정주가 사용
        self.objStockChart.BlockRequest()

        rqStatus = self.objStockChart.GetDibStatus()
        rqRet = self.objStockChart.GetDibMsg1()
        print("통신상태", rqStatus, rqRet)
        if rqStatus != 0:
            exit()



    # 차트 요청 - 분간, 틱 차트
    def RequestMT(self, code, dwm, count, caller):
        # 연결 여부 체크
        bConnect = g_objCpStatus.IsConnect
        if (bConnect == 0):
            print("PLUS가 정상적으로 연결되지 않음. ")
            return False

        self.instStockChart.SetInputValue(0, code)  # 종목코드
        self.instStockChart.SetInputValue(1, ord('2'))  # 개수로 받기
        self.instStockChart.SetInputValue(4, count)  # 조회 개수
        self.instStockChart.SetInputValue(5, [0, 1, 2, 3, 4, 5, 8])  # 요청항목 - 날짜, 시간,시가,고가,저가,종가,거래량
        self.instStockChart.SetInputValue(6, dwm)  # '차트 주기 - 분/틱
        self.instStockChart.SetInputValue(7, 10)  # 분틱차트 주기
        self.instStockChart.SetInputValue(8, ord('1'))  # 갭보정
        self.instStockChart.SetInputValue(9, ord('1'))  # 수정주가 사용
        self.instStockChart.BlockRequest()

        rqStatus = self.instStockChart.GetDibStatus()
        rqRet = self.instStockChart.GetDibMsg1()
        print("통신상태", rqStatus, rqRet)
        if rqStatus != 0:
            exit()

        len = self.instStockChart.GetHeaderValue(3)

        caller.chartData = {}
        caller.chartData[C_DT] = []
        caller.chartData[C_TM] = []
        caller.chartData[C_OP] = []
        caller.chartData[C_HP] = []
        caller.chartData[C_LP] = []
        caller.chartData[C_CP] = []
        caller.chartData[C_VL] = []
        caller.chartData[C_MA5] = []
        caller.chartData[C_MA10] = []
        caller.chartData[C_MA20] = []
        caller.chartData[C_MACD] = []
        caller.chartData[C_MACD_signal] = []
        caller.chartData[C_MACD_macdhist] = []


        for i in range(len):
            caller.chartData[C_DT].insert(0, self.instStockChart.GetDataValue(0, i))
            caller.chartData[C_TM].insert(0, self.instStockChart.GetDataValue(1, i))
            caller.chartData[C_OP].insert(0, self.instStockChart.GetDataValue(2, i))
            caller.chartData[C_HP].insert(0, self.instStockChart.GetDataValue(3, i))
            caller.chartData[C_LP].insert(0, self.instStockChart.GetDataValue(4, i))
            caller.chartData[C_CP].insert(0, self.instStockChart.GetDataValue(5, i))
            caller.chartData[C_VL].insert(0, self.instStockChart.GetDataValue(6, i))

        #print(caller.chartData)

        return


class MyWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.isSB = False
        self.objCur = []

        # plus 상태 체크
        if InitPlusCheck() == False:
            exit()

        # 기본 변수들
        self.chartData = {}
        self.code = ''
        self.isRq = False

        self.objChart = CpStockChart()

        self.sizeControl()

        # 종목 코드 추가
        self.comboStg.addItem("A233740")
        self.comboStg.addItem("A251340")




        self.StopSubscribe();

        # 요청 종목
        code = "A000660"

        # 지표 계산을 위한 시리즈 선언 - 차트 데이터 수신 받아 데이터를 넣어야 함.
        self.objSeries = win32com.client.Dispatch("CpIndexes.CpSeries")

        # 1. 차트 데이터 통신 요청
        self.objChart = CpStockChart()
        if self.objChart.Request(code, self) == False:
            exit()

        # 2. macd 지표 만들기
     #   self.makeMACD()

        # 3. 현재가 실시간 요청하기
        self.objCur.append(CpStockCur())
        self.objCur[0].Subscribe(code, self)

        print("빼기빼기================-")
        print("종목 실시간 현재가 요청 시작")
        self.isSB = True

        # obj 미리 선언

    def StopSubscribe(self):
        if self.isSB:
            cnt = len(self.objCur)
            for i in range(cnt):
                self.objCur[i].Unsubscribe()
            print(cnt, "종목 실시간 해지되었음")
        self.isSB = False

        self.objCur = []


    def sizeControl(self):
        # 윈도우 버튼 배치
        print("sizeControl(self)")
        self.setWindowTitle("PLUS API TEST")

        self.setGeometry(50, 50, 1200, 900)
        self.comboStg = QComboBox()
        # self.comboStg.move(20, nH)
        self.comboStg.currentIndexChanged.connect(self.comboChanged)
        # self.comboStg.resize(100, 30)
        self.label = QLabel('종목코드')
        # self.label.move(140, nH)

        # Figure 를 먼저 만들고 레이아웃에 들어 갈 sub axes 를 생성 한다.
        self.fig = plt.Figure()
        self.canvas = FigureCanvas(self.fig)

        # top layout
        topLayout = QHBoxLayout()
        topLayout.addWidget(self.comboStg)
        topLayout.addWidget(self.label)
        topLayout.addStretch(1)
        # topLayout.addSpacing(20)

        chartlayout = QVBoxLayout()
        chartlayout.addWidget(self.canvas)

        layout = QVBoxLayout()
        layout.addLayout(topLayout)
        layout.addLayout(chartlayout)
        layout.setStretchFactor(topLayout, 0)
        layout.setStretchFactor(chartlayout, 1)

        self.setLayout(layout)

    # 분차트 받기
    def RequestMinChart(self):
        if self.objChart.RequestMT(self.code, ord('m'), 100, self) == False:
            exit()

    def drawMinChart(self):
        # 기존 거 지운다.
        self.fig.clf()

        # 211 - 2(행) * 1(열) 배치 1번째
        self.ax1 = self.fig.add_subplot(5, 1, 1)
        # 212 - 2(행) * 1(열) 배치 2번째
        self.ax2 = self.fig.add_subplot(5, 1, 2)
        # 212 - 3(행) * 1(열) 배치 2번째
        self.ax3 = self.fig.add_subplot(5, 1, 3)
        # 212 - 3(행) * 1(열) 배치 2번째
        self.ax4 = self.fig.add_subplot(5, 1, 4)

        self.ax5 = self.fig.add_subplot(5, 1, 5)

        ###############################################
        # 봉차트 그리기
        # self.ax1.xaxis.set_major_formatter(ticker.FixedFormatter(schartData[C_TM]))
        matfin.candlestick2_ohlc(self.ax1, self.chartData[C_OP], self.chartData[C_HP], self.chartData[C_LP],
                                 self.chartData[C_CP],
                                 width=0.8, colorup='r', colordown='b')

        ###############################################
        # x 축 인덱스 만들기 - 기본 순차 배열 추가
        x_tick_raw = [i for i in range(len(self.chartData[C_DT]))]
        # x 축 인덱스 만들기 - 실제 화면에 표시될 텍스트 만들기
        x_tick_labels = []

        startDate = 0
        dateChanged = True
        for i in range(len(self.chartData[C_DT])):
            # 날짜 변경 된 경우 날짜 정보 저장
            date = self.chartData[C_DT][i]
            if (date != startDate):
                yy, mm = divmod(date, 10000)
                mm, dd = divmod(mm, 100)
                sDate = '%2d/%d ' % (mm, dd)
                print(sDate)
                startDate = date
                dateChanged = True

            # 0 분 또는 30분 단위로 시간 표시
            hhh, mmm = divmod(self.chartData[C_TM][i], 100)
            stime = '%02d:%02d' % (hhh, mmm)
            if (mmm == 0 or mmm == 30):
                if dateChanged == True:
                    sDate += stime
                    x_tick_labels.append(sDate)
                    dateChanged = False
                else:
                    x_tick_labels.append(stime)
            else:
                x_tick_labels.append('')

        ###############################################
        # 이동 평균 그리기
        #self.ax1.plot(x_tick_raw, self.chartData[C_MA5], label='ma5')
        #self.ax1.plot(x_tick_raw, self.chartData[C_MA10], label='ma10')
        #self.ax1.plot(x_tick_raw, self.chartData[C_MA20], label='ma20')
        self.ax1.plot(x_tick_raw, self.chartData[C_EMA], label='C_EMA')

        ###############################################
        # 거래량 그리기
        self.ax2.bar(x_tick_raw, self.chartData[C_VL])

        ###############################################
        # MACD 그리기
        self.ax3.plot(x_tick_raw, self.chartData[C_MACD_signal], label='C_MACD_signal')
        self.ax3.plot(x_tick_raw, self.chartData[C_MACD], label='C_MACD')


        ###############################################
        # Elder Ray Power
        self.ax4.bar(x_tick_raw, self.chartData[C_BULL])
        self.ax4.bar(x_tick_raw, self.chartData[C_BEAR])

        ###############################################
        # Momentum
        self.ax5.bar(x_tick_raw, self.chartData[C_EOM])


        ###############################################
        # x 축 가로 인덱스 지정
        self.ax1.set(xticks=x_tick_raw, xticklabels=x_tick_labels)
        self.ax2.set(xticks=x_tick_raw, xticklabels=x_tick_labels)
        self.ax3.set(xticks=x_tick_raw, xticklabels=x_tick_labels)
        self.ax4.set(xticks=x_tick_raw, xticklabels=x_tick_labels)
        self.ax5.set(xticks=x_tick_raw, xticklabels=x_tick_labels)

        self.ax1.grid()
        self.ax2.grid()
        self.ax3.grid()
        self.ax4.grid()
        self.ax5.grid()
        plt.tight_layout()
        self.ax1.legend(loc='upper left')
        self.ax3.legend(loc='upper left')
        self.ax4.legend(loc='upper left')
        self.ax5.legend(loc='upper left')
        self.canvas.draw()

    # Ease of Movement
    def EOM(self, df, n):
        EoM = (df['High'].diff(1) + df['Low'].diff(1)) * (df['High'] - df['Low']) / (2 * df['Volume'])
        Eom_ma = pd.Series(pd.rolling_mean(EoM, n), name='EoM_' + str(n))
        df = df.join(Eom_ma)
        return df

#    [공식]
 #   MP = (금일고가 + 금일저가) / 2 - (전일고가 + 전일저가) / 2
 #   BR = (거래량 / 10000) / (금일고가 - 금일저가)
#    EOM = MP / BR
    #C_HP = 3  # 고가
    #C_LP = 4  # 저가
    #C_CP = 5  # 종가
    #C_VL = 6  # 거래량



    def comboChanged(self):
        if self.isRq == True:
            return
        self.isRq = True
        self.code = self.comboStg.currentText()
        self.name = g_objCodeMgr.CodetoName(self.code)
        self.label.setText(self.name)
        self.RequestMinChart()
        self.chartData[C_MA5] = talib.MA(np.array(self.chartData[C_CP]).astype(float), timeperiod=5)
        self.chartData[C_MA10] = talib.MA(np.array(self.chartData[C_CP]).astype(float), timeperiod=10)
        self.chartData[C_MA20] = talib.MA(np.array(self.chartData[C_CP]).astype(float), timeperiod=20)
        self.chartData[C_EMA] = talib.EMA(np.array(self.chartData[C_CP]).astype(float), timeperiod=5)
        self.chartData[C_BULL] = self.chartData[C_HP] - self.chartData[C_EMA]
        self.chartData[C_BEAR] = self.chartData[C_LP] - self.chartData[C_EMA]
        self.chartData[C_MACD], self.chartData[C_MACD_signal], self.chartData[C_MACD_macdhist] \
            = talib.MACD(np.array(self.chartData[C_CP]).astype(float), fastperiod=12, slowperiod=26, signalperiod=9)
        self.chartData[C_MOMENTUM] = np.array(self.chartData[C_CP])
        #self.chartData[C_MOMENTUM] = np.array(self.chartData[C_CP]).astype(float)
        self.chartData[C_MOMENTUM] = np.diff(self.chartData[C_MOMENTUM])
        self.chartData[C_EOM] = (np.diff(np.array(self.chartData[C_HP]).astype(float)) + np.diff(np.array(self.chartData[C_LP]).astype(float)))
        self.chartData[C_EOM] = np.r_[0, self.chartData[C_EOM]]
        print("test")

        print(np.array(self.chartData[C_HP]).astype(float))
        print(np.array(self.chartData[C_EOM]).astype(float))

        self.drawMinChart()
        self.isRq = False


        # self.requestStgID(cur)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    myWindow = MyWindow()
    myWindow.show()
    app.exec_()



