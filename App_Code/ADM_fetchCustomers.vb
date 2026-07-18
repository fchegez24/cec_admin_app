'Imports Microsoft.VisualBasic
'Imports System
'Imports System.Collections.Generic
'Imports System.Linq
'Imports System.Web
'Imports System.Web.Mvc
'Imports ServerSideProcessing.Models
'Imports System.Linq.Dynamic
'Imports System.Data.Entity.Infrastructure

'Namespace ServerSideProcessing.Controllers
'    Public Class ADM_fetchCustomers
'        Inherits Controller

'        Public Function Index() As ActionResult
'            Return View()
'        End Function

'        <HttpPost>
'        Public Function GetList() As ActionResult
'            Dim start As Integer = Convert.ToInt32(Request("start"))
'            Dim length As Integer = Convert.ToInt32(Request("length"))
'            Dim searchValue As String = Request("search[value]")
'            Dim sortColumnName As String = Request("columns[" & Request("order[0][column]") & "][name]")
'            Dim sortDirection As String = Request("order[0][dir]")
'            Dim empList As List(Of Employee) = New List(Of Employee)()

'            Using db As DBModel = New DbModel()
'                empList = db.Employees.ToList(Of Employee)()
'                Dim totalrows As Integer = empList.Count

'                If Not String.IsNullOrEmpty(searchValue) Then
'                    empList = empList.Where(Function(x) x.Name.ToLower().Contains(searchValue.ToLower()) OrElse x.Position.ToLower().Contains(searchValue.ToLower()) OrElse x.Office.ToLower().Contains(searchValue.ToLower()) OrElse x.Age.ToString().Contains(searchValue.ToLower()) OrElse x.Salary.ToString().Contains(searchValue.ToLower())).ToList(Of Employee)()
'                End If

'                Dim totalrowsafterfiltering As Integer = empList.Count
'                empList = empList.OrderBy(sortColumnName & " " & sortDirection).ToList(Of Employee)()
'                empList = empList.Skip(start).Take(length).ToList(Of Employee)()
'                Return Json(New With {Key
'                    .data = empList, Key
'                    .draw = Request("draw"), Key
'                    .recordsTotal = totalrows, Key
'                    .recordsFiltered = totalrowsafterfiltering
'                }, JsonRequestBehavior.AllowGet)
'            End Using
'        End Function
'    End Class
'End Namespace